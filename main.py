"""
main.py — CCL Offshore Roster AI (FY2027 v2) FastAPI Backend.

Features:
  - Fiscal Year 2027 (Dec 1, 2026 - Nov 30, 2027; Week 1 starts Dec 1, 2026)
  - 6-member Offshore Team (Akhil, Gopi, Nagesh, Rohit, Siva, Suraj)
  - Dynamic IST <-> US Eastern (auto EST/EDT) timezone conversions
  - Deterministic Analytics Engine (9h standard shifts, PL & CompOff balances, coverage alerts)
  - Hybrid Structured Retrieval + ChromaDB RAG + Gemini Multi-Model Fallback
"""

import os
import re
import time
from datetime import datetime, timedelta
from typing import Optional

import chromadb
from chromadb.config import Settings
import google.generativeai as genai
from dotenv import load_dotenv
from fastembed import TextEmbedding
from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from google.api_core.exceptions import ResourceExhausted
from pydantic import BaseModel

from analytics import (
    build_analytics_context,
    get_coverage_alerts,
    get_holidays_with_coverage,
    get_leave_summary,
    get_live_coverage,
    get_team_config,
    get_team_names,
    get_weekly_timeline,
    get_working_hours,
    load_roster_data,
)
from holidays import build_holiday_prompt_context, get_holiday, get_holiday_date
from ingest import fetch_db_roster, format_roster_doc
from timezone_utils import (
    SHIFT_TIMES_EDT,
    SHIFT_TIMES_EST,
    SHIFT_TIMES_IST,
    detect_user_timezone,
    get_current_clocks,
    get_dst_bounds,
    get_shift_conversion_summary,
    get_us_tz_label,
)

# Load environment variables
load_dotenv()
API_KEY = os.getenv("GEMINI_API_KEY")

if not API_KEY:
    print("[WARNING] GEMINI_API_KEY not found in .env file! AI queries will use direct schedule/analytics fallback.")
else:
    genai.configure(api_key=API_KEY, transport="rest")

app = FastAPI(title="CCL Offshore Roster AI — FY2027", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Lazy-loaded global resources
model = None
chroma_client = None
collection = None


def get_embedding_model():
    """Lazily initialize ONNX 384-dim embedding model only when vector search or reindex runs."""
    global model
    if model is None:
        print("Loading fastembed ONNX 384-dim model...")
        model = TextEmbedding("sentence-transformers/all-MiniLM-L6-v2")
    return model


def get_chroma_collection():
    """Lazily connect to local ChromaDB persistent collection without loading the embedding model."""
    global chroma_client, collection
    if chroma_client is None:
        print("Connecting to ChromaDB...")
        current_dir = os.path.dirname(os.path.abspath(__file__))
        chroma_db_path = os.path.join(current_dir, "chroma_db")
        chroma_client = chromadb.PersistentClient(
            path=chroma_db_path,
            settings=Settings(anonymized_telemetry=False),
        )
        collection = chroma_client.get_or_create_collection(name="schedule")
    return collection


def get_resources():
    """Lazily initialize both embedding model and ChromaDB collection."""
    return get_embedding_model(), get_chroma_collection()


class QueryRequest(BaseModel):
    question: str
    timezone: str = "ET"  # "ET" (auto EST/EDT), "EDT", "EST", or "IST"


class QueryResponse(BaseModel):
    answer: str
    sources: list


# ------------------------------------------------------------------
# Core Status, Reindex & Executive Analytics Endpoints
# ------------------------------------------------------------------

@app.get("/api/status")
def get_status():
    try:
        data = load_roster_data()
        indexed = 0
        try:
            coll = get_chroma_collection()
            indexed = coll.count()
        except Exception:
            indexed = len(data.get("schedule", []))

        clocks = get_current_clocks()
        return {
            "status": "ready",
            "fiscal_year": data.get("fiscal_year", "FY2027"),
            "fy_start": data.get("fy_start", "2026-12-01"),
            "fy_end": data.get("fy_end", "2027-11-30"),
            "indexed_records": indexed,
            "schedule_days": len(data.get("schedule", [])),
            "team_count": len(get_team_config()),
            "standard_shift_hours": 9,
            "synced_at": data.get("synced_at"),
            "source_file": data.get("source_file"),
            "us_tz_label": clocks["us_tz_label"],
            "has_api_key": bool(API_KEY),
        }
    except Exception as e:
        return {"status": "error", "message": str(e)}


@app.post("/api/reindex")
def reindex_database():
    try:
        model_local, coll = get_resources()
        load_roster_data(force_reload=True)
        docs = fetch_db_roster()

        if docs:
            global chroma_client
            try:
                chroma_client.delete_collection(name="schedule")
            except Exception:
                pass
            coll = chroma_client.create_collection(name="schedule")
            texts = [doc["text"] for doc in docs]
            embeddings_list = [emb.tolist() for emb in model_local.embed(texts)]
            ids = [f"fy2027_{i}" for i in range(len(docs))]
            metadatas = [doc["metadata"] for doc in docs]
            coll.add(ids=ids, documents=texts, embeddings=embeddings_list, metadatas=metadatas)
            globals()["collection"] = coll
            return {
                "status": "success",
                "message": f"Successfully re-indexed {len(docs)} FY2027 schedule entries.",
                "count": coll.count(),
            }
        return {
            "status": "success",
            "message": f"Database verified with {coll.count()} active entries.",
            "count": coll.count(),
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/live-coverage")
def api_live_coverage():
    return get_live_coverage()


@app.get("/api/weekly-timeline")
def api_weekly_timeline(tz: str = Query(default="ET")):
    return get_weekly_timeline(tz_mode=tz)


@app.get("/api/team")
def api_team():
    return {"fiscal_year": "FY2027", "standard_shift_hours": 9, "team": get_team_config()}


@app.get("/api/holidays")
def api_holidays():
    return {"fiscal_year": "FY2027", "holidays": get_holidays_with_coverage()}


@app.get("/api/analytics/hours")
def api_analytics_hours(
    month: Optional[str] = Query(default=None, description="YYYY-MM filter, e.g. 2026-12 or 2027-01"),
    week: Optional[int] = Query(default=None, description="FY2027 week number (1-53)"),
    employee: Optional[str] = Query(default=None, description="Optional team member name"),
):
    return get_working_hours(month=month, week=week, employee=employee)


@app.get("/api/analytics/leaves")
def api_analytics_leaves(employee: Optional[str] = Query(default=None)):
    return get_leave_summary(employee=employee)


@app.get("/api/analytics/alerts")
def api_analytics_alerts(days: int = Query(default=30, ge=1, le=365)):
    return get_coverage_alerts(days_ahead=days)


@app.get("/api/timezone-info")
def api_timezone_info():
    edt_start_27, edt_end_27 = get_dst_bounds(2027)
    current_us_tz = get_us_tz_label()
    return {
        "current_us_tz": current_us_tz,
        "ist_shifts": SHIFT_TIMES_IST,
        "edt_shifts": SHIFT_TIMES_EDT,
        "est_shifts": SHIFT_TIMES_EST,
        "fy2027_dst": {
            "est_winter_1": "2026-12-01 to 2027-03-13 (IST +10h 30m)",
            "edt_summer": f"{edt_start_27} to {edt_end_27 - timedelta(days=1)} (IST +9h 30m)",
            "est_winter_2": f"{edt_end_27} to 2027-11-30 (IST +10h 30m)",
        },
        "note": "US Eastern automatically switches between EST (Nov-Mar) and EDT (Mar-Nov).",
    }


# ------------------------------------------------------------------
# FY2027 Query Parsing Helpers
# ------------------------------------------------------------------

MONTH_MAP = {
    "january": 1, "jan": 1,
    "february": 2, "feb": 2,
    "march": 3, "mar": 3,
    "april": 4, "apr": 4,
    "may": 5,
    "june": 6, "jun": 6,
    "july": 7, "jul": 7,
    "august": 8, "aug": 8,
    "september": 9, "sep": 9, "sept": 9,
    "october": 10, "oct": 10,
    "november": 11, "nov": 11,
    "december": 12, "dec": 12,
}


def infer_fy2027_year(month_num: int, query_lower: str) -> int:
    """Infers explicit year if mentioned, else maps Dec -> 2026 and Jan-Nov -> 2027 for FY2027."""
    m_year = re.search(r"\b(202[6-8])\b", query_lower)
    if m_year:
        return int(m_year.group(1))
    return 2026 if month_num == 12 else 2027


def find_people_in_query(query: str) -> list:
    q_low = query.lower()
    return [name for name in get_team_names() if re.search(r"\b" + re.escape(name.lower()) + r"\b", q_low)]


def build_team_profiles_block() -> str:
    team = get_team_config()
    lines = [
        f"=== FY2027 TEAM PROFILES ({len(team)} Active Offshore Members — 24/7 Schedule | Standard Shift = 9 Hours) ==="
    ]
    for i, t in enumerate(team, start=1):
        lines.append(
            f"{i}. {t['employee']} ({t['role']}):\n"
            f"   - Regular Shift: {t['regular_shift']}\n"
            f"   - Regular Week Offs: {t['regular_week_off']}\n"
            f"   - Standard Shift Hours: {t['std_shift_hours']}h | Annual PL Quota: {t['annual_pl_quota']}d"
        )
    lines.extend([
        "",
        "=== 5-PERSON 24/7 WEEKLY MASTER PATTERN (IST) ===",
        "- Monday & Tuesday: 4AM-1PM: Gopi | 1PM-10PM: Siva | 7PM-4AM: Suraj | Off: Akhil | Lead: Rohit (2PM-11PM IST)",
        "- Wednesday:        4AM-1PM: Gopi | 1PM-10PM: Akhil | 7PM-4AM: Suraj | Off: Siva | Lead: Rohit (2PM-11PM IST)",
        "- Thursday:         4AM-1PM: Rohit | 1PM-10PM: Akhil | 7PM-4AM: Suraj | Off: Gopi/Siva | Lead: Rohit (4AM-1PM IST)",
        "- Friday:           4AM-1PM: Rohit | 1PM-10PM: Siva | 7PM-4AM: Akhil/Suraj | Off: Gopi | Lead: Rohit (4AM-1PM IST)",
        "- Saturday & Sunday:4AM-1PM: Gopi | 1PM-10PM: Siva | 7PM-4AM: Akhil | Off: Suraj/Rohit | Secondary Lead: Rohit (2PM-11PM IST)",
        "- IMPORTANT LEAD NOTE: Rohit is available as secondary Offshore/Lead support from 2:00 PM - 11:00 PM IST (3:30 AM - 12:30 PM EST / 4:30 AM - 1:30 PM EDT) every day.",
        "- Note: Vasu is the client manager and is not on the offshore shift schedule.",
    ])
    return "\n".join(lines)


def extract_date_from_query(query: str) -> Optional[str]:
    """Parses explicit dates ('2027-01-15', '12/25', 'Jan 15', '15th March') into YYYY-MM-DD."""
    q = query.lower()

    # 1. Explicit ISO date (2026 or 2027 or 2028)
    m_iso = re.search(r"\b(202[6-8])-(0[1-9]|1[0-2])-([0-2][0-9]|3[0-1])\b", q)
    if m_iso:
        return f"{m_iso.group(1)}-{m_iso.group(2)}-{m_iso.group(3)}"

    # 2. MM/DD or MM-DD (optionally with /YYYY)
    m_slash = re.search(r"\b(0?[1-9]|1[0-2])[-/](0?[1-9]|[1-2][0-9]|3[0-1])(?:[-/](202[6-8]))?\b", q)
    if m_slash:
        m_num = int(m_slash.group(1))
        d_num = int(m_slash.group(2))
        yr = int(m_slash.group(3)) if m_slash.group(3) else infer_fy2027_year(m_num, q)
        return f"{yr}-{m_num:02d}-{d_num:02d}"

    # 3. Month name + day OR day + month name
    for m_name, m_num in MONTH_MAP.items():
        # Pattern: "january 15", "jan 15th", "dec 25, 2026"
        p1 = re.search(r"\b" + m_name + r"\s+(\d{1,2})(?:st|nd|rd|th)?\b", q)
        if p1:
            day = int(p1.group(1))
            if 1 <= day <= 31:
                yr = infer_fy2027_year(m_num, q)
                return f"{yr}-{m_num:02d}-{day:02d}"
        # Pattern: "15th of january", "25 dec"
        p2 = re.search(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?" + m_name + r"\b", q)
        if p2:
            day = int(p2.group(1))
            if 1 <= day <= 31:
                yr = infer_fy2027_year(m_num, q)
                return f"{yr}-{m_num:02d}-{day:02d}"

    return None


def extract_relative_dates_from_query(query: str) -> list:
    """Detects 'today', 'tomorrow', 'this weekend', or next weekday name."""
    q = query.lower()
    today = datetime.now()
    weekday = today.weekday()
    dates = []

    if "today" in q:
        dates.append(today.strftime("%Y-%m-%d"))
    if "tomorrow" in q:
        dates.append((today + timedelta(days=1)).strftime("%Y-%m-%d"))
    if "weekend" in q or "this week end" in q:
        days_until_sat = (5 - weekday) % 7
        if days_until_sat == 0 and today.hour >= 20:
            days_until_sat = 7
        sat = today + timedelta(days=days_until_sat)
        dates.append(sat.strftime("%Y-%m-%d"))
        dates.append((sat + timedelta(days=1)).strftime("%Y-%m-%d"))
    elif "saturday" in q:
        days_until = (5 - weekday) % 7 or 7
        dates.append((today + timedelta(days=days_until)).strftime("%Y-%m-%d"))
    elif "sunday" in q:
        days_until = (6 - weekday) % 7 or 7
        dates.append((today + timedelta(days=days_until)).strftime("%Y-%m-%d"))

    for day_str, day_idx in [("monday", 0), ("tuesday", 1), ("wednesday", 2), ("thursday", 3), ("friday", 4)]:
        if re.search(r"\b" + day_str + r"\b", q) and "weekend" not in q:
            days_until = (day_idx - weekday) % 7 or 7
            dates.append((today + timedelta(days=days_until)).strftime("%Y-%m-%d"))
            break

    return list(dict.fromkeys(dates))


def extract_week_from_query(query: str) -> Optional[int]:
    m = re.search(r"\bweek\s*(\d{1,2})\b", query.lower())
    if m:
        return int(m.group(1))
    return None


def extract_month_prefix_from_query(query: str) -> Optional[str]:
    """Detects month-level queries across all 12 FY2027 months (Dec 2026 - Nov 2027)."""
    q = query.lower()
    # Skip if an explicit date was already requested
    if extract_date_from_query(q):
        return None

    for m_name, m_num in MONTH_MAP.items():
        if not re.search(r"\b" + m_name + r"\b", q):
            continue
        # Guard against modal verb "may" (e.g. "who may be off", "may have")
        if m_name == "may" and re.search(r"\bmay\s+(?:be|have|take|work|need|not|want|get)\b", q):
            continue
        yr = infer_fy2027_year(m_num, q)
        return f"{yr}-{m_num:02d}"

    return None


def extract_holiday_dates_from_query(query: str) -> list:
    q = query.lower()
    holiday_keywords = {
        "christmas": "Christmas",
        "new year": "New Year",
        "martin luther king": "Martin Luther King",
        "mlk": "Martin Luther King",
        "republic day": "Republic Day",
        "presidents day": "Presidents",
        "holi": "Holi",
        "good friday": "Good Friday",
        "ambedkar": "Ambedkar",
        "ram navami": "Ram Navami",
        "memorial day": "Memorial Day",
        "juneteenth": "Juneteenth",
        "4th of july": "Independence Day (US)",
        "july 4": "Independence Day (US)",
        "independence day": "Independence Day",
        "ganesh": "Ganesh Chaturthi",
        "labor day": "Labor Day",
        "gandhi jayanti": "Gandhi Jayanti",
        "dussehra": "Dussehra",
        "columbus day": "Columbus",
        "diwali": "Diwali",
        "veterans day": "Veterans Day",
        "guru nanak": "Guru Nanak",
        "thanksgiving": "Thanksgiving",
    }
    dates = []
    for kw, term in holiday_keywords.items():
        if kw in q:
            for match in get_holiday_date(term):
                if match["date"] not in dates:
                    dates.append(match["date"])
            if dates:
                break
    return dates


def _get_active_fy2027_corpus():
    """
    Returns (all_docs, all_metas, coll_or_None).
    Uses ChromaDB if it holds FY2027 entries; otherwise seamlessly falls back to
    structured FY2027 records from analytics.load_roster_data() so stale 2026 vectors
    are never accidentally served.
    """
    coll = None
    all_docs, all_metas = [], []

    try:
        coll = get_chroma_collection()
        if coll.count() > 0:
            res = coll.get()
            c_docs = res.get("documents") or []
            c_metas = res.get("metadatas") or []
            has_fy2027 = any((m.get("date") or "") >= "2026-12-01" for m in c_metas)
            if has_fy2027:
                return c_docs, c_metas, coll
    except Exception as e:
        print(f"[QUERY NOTICE] ChromaDB read fallback: {e}")

    # Seamless structured FY2027 fallback
    data = load_roster_data()
    for row in data.get("schedule", []):
        formatted = format_roster_doc(row)
        all_docs.append(formatted["text"])
        all_metas.append(formatted["metadata"])
    return all_docs, all_metas, coll


# ------------------------------------------------------------------
# AI Query Endpoint
# ------------------------------------------------------------------

@app.post("/api/query", response_model=QueryResponse)
def query_roster(request: QueryRequest):
    question = request.question.strip()
    if not question:
        raise HTTPException(status_code=400, detail="Question cannot be empty.")

    # Resolve timezone preference (auto-detect from question or default to current US ET)
    default_us_tz = get_us_tz_label()
    req_tz = (request.timezone or "ET").upper()
    if req_tz == "ET":
        user_tz = default_us_tz
    elif req_tz in ("IST", "EDT", "EST"):
        user_tz = req_tz
    else:
        user_tz = default_us_tz

    detected_tz = detect_user_timezone(question)
    if detected_tz:
        user_tz = detected_tz

    try:
        all_docs, all_metas, coll = _get_active_fy2027_corpus()
        if not all_docs:
            return QueryResponse(
                answer="No FY2027 schedule data is loaded yet. Please generate/sync the FY2027 roster and click Refresh Database.",
                sources=[],
            )

        now = datetime.now()
        today_str = now.strftime("%Y-%m-%d")
        day_name = now.strftime("%A")
        q_low = question.lower()

        live_info = get_live_coverage()
        people_mentioned = find_people_in_query(question)
        explicit_date = extract_date_from_query(question)
        week_num = extract_week_from_query(question)
        month_prefix = extract_month_prefix_from_query(question)

        retrieved_docs = []
        retrieved_metadatas = []

        # -------------------------------------------------------------
        # STEP 1: Live "Who is working now / on shift right now"
        # -------------------------------------------------------------
        is_now_query = any(kw in q_low for kw in [
            "working now", "right now", "currently working", "on shift now",
            "working at the moment", "who is on shift", "on duty now", "who is working today",
        ])
        if is_now_query and not explicit_date:
            target_dates = {live_info["roster_date"], today_str}
            zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "") in target_dates]
            zipped.sort(key=lambda x: x[1].get("date", ""))
            if zipped:
                retrieved_docs = [z[0] for z in zipped]
                retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 2: Explicit Single Date (highest precision!)
        # -------------------------------------------------------------
        if not retrieved_docs and explicit_date:
            zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "") == explicit_date]
            if zipped:
                retrieved_docs = [z[0] for z in zipped]
                retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 3: Holiday Name Query (e.g. "Christmas", "Diwali", "Holi")
        # -------------------------------------------------------------
        if not retrieved_docs:
            holiday_dates = extract_holiday_dates_from_query(question)
            if holiday_dates:
                h_set = set(holiday_dates)
                zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "") in h_set]
                zipped.sort(key=lambda x: x[1].get("date", ""))
                if zipped:
                    retrieved_docs = [z[0] for z in zipped]
                    retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 4: Explicit FY2027 Week Number (e.g. "Week 1", "Week 12")
        # -------------------------------------------------------------
        if not retrieved_docs and week_num is not None:
            wk_target = f"week {week_num}"
            zipped = [
                (d, m) for d, m in zip(all_docs, all_metas)
                if m.get("week", "").replace("  ", " ").lower() == wk_target
            ]
            zipped.sort(key=lambda x: x[1].get("date", ""))
            if zipped:
                retrieved_docs = [z[0] for z in zipped]
                retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 5: Month Name Query (all 12 months of FY2027)
        # -------------------------------------------------------------
        if not retrieved_docs and month_prefix:
            zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "").startswith(month_prefix)]
            zipped.sort(key=lambda x: x[1].get("date", ""))
            if zipped:
                retrieved_docs = [z[0] for z in zipped]
                retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 6: Relative Dates ("today", "tomorrow", "this weekend", weekday)
        # -------------------------------------------------------------
        if not retrieved_docs:
            rel_dates = extract_relative_dates_from_query(question)
            if rel_dates:
                rel_set = set(rel_dates)
                zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "") in rel_set]
                zipped.sort(key=lambda x: x[1].get("date", ""))
                if zipped:
                    retrieved_docs = [z[0] for z in zipped]
                    retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 7: Person / Rolling Window Queries ("when is Suraj off?", "this week")
        # -------------------------------------------------------------
        range_keywords = [
            "upcoming", "future", "couple of weeks", "next 2 weeks", "couple of days",
            "this week", "current week", "next week", "leave", "off", "week off",
            "days off", "schedule", "shifts", "pl", "compoff", "comp off", "hours",
        ]
        if not retrieved_docs and (people_mentioned or any(kw in q_low for kw in range_keywords)):
            if any(kw in q_low for kw in ["current week", "this week"]):
                start_dt = now - timedelta(days=now.weekday())
                n_days = 7
            elif "next week" in q_low and "couple" not in q_low:
                start_dt = now + timedelta(days=(7 - now.weekday()))
                n_days = 7
            elif any(kw in q_low for kw in ["couple of weeks", "next 2 weeks", "next two weeks", "2 weeks"]):
                start_dt = now
                n_days = 14
            elif any(kw in q_low for kw in ["couple of days", "few days", "coming days"]):
                start_dt = now
                n_days = 5
            elif people_mentioned:
                start_dt = now
                n_days = 14
            else:
                start_dt = now
                n_days = 7

            target_dates = {(start_dt + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(n_days)}
            zipped = [(d, m) for d, m in zip(all_docs, all_metas) if m.get("date", "") in target_dates]
            zipped.sort(key=lambda x: x[1].get("date", ""))
            if zipped:
                retrieved_docs = [z[0] for z in zipped]
                retrieved_metadatas = [z[1] for z in zipped]

        # -------------------------------------------------------------
        # STEP 8: Vector Similarity Search Fallback
        # -------------------------------------------------------------
        if not retrieved_docs and coll is not None and coll.count() > 0:
            try:
                model_local = get_embedding_model()
                query_vector = list(model_local.embed([question]))[0].tolist()
                results = coll.query(query_embeddings=[query_vector], n_results=7)
                retrieved_docs = results["documents"][0] if results["documents"] else []
                retrieved_metadatas = results["metadatas"][0] if results["metadatas"] else []
            except Exception as e:
                print(f"[VECTOR FALLBACK NOTICE] {e}")

        # Build verified Python analytics context (hours, PL/CompOff, coverage alerts)
        analytics_block = build_analytics_context(
            question,
            month_prefix=month_prefix,
            week_num=week_num,
            people=people_mentioned,
        )

        if not retrieved_docs and not analytics_block:
            return QueryResponse(
                answer="I could not find matching FY2027 schedule data for that query (FY2027 covers Dec 1, 2026 – Nov 30, 2027).",
                sources=[],
            )

        # Keep prompt context compact for full-month queries (up to 31 entries)
        context = "\n\n=== Roster Entry ===\n".join(retrieved_docs[:35])
        first_date = retrieved_metadatas[0].get("date", today_str) if retrieved_metadatas else today_str
        us_tz_for_date = get_us_tz_label(first_date)
        tz_summary = get_shift_conversion_summary(first_date)
        all_retrieved_dates = [m.get("date", "") for m in retrieved_metadatas if m.get("date")]
        holiday_context = build_holiday_prompt_context(all_retrieved_dates)

        live_block = (
            f"=== LIVE CLOCK & ACTIVE SHIFT ===\n"
            f"- Current IST time: {live_info['ist_display']}\n"
            f"- Current US Eastern time: {live_info['us_display']}\n"
            f"- Active Shift Right Now: {live_info['active_shift_name']} ({live_info['active_shift_us']} / {live_info['active_shift_ist']})\n"
            f"- Currently On Duty (roster date {live_info['roster_date']}): {live_info['on_duty_now']}\n"
            f"- Overlap On Duty (if 7PM-10PM IST window): {live_info['overlap_on_duty'] or 'None'}\n"
            f"- Offshore Lead / Secondary Today: {live_info.get('offshore_lead_today', 'Rohit (2PM-11PM IST)')}\n"
            f"- Next Shift Handover: {live_info['next_shift_name']} -> {live_info['next_shift_people']}"
        )

        prompt = f"""
You are the executive Schedule & Workforce Analytics Assistant for the CCL Offshore Team (FY2027: Dec 1, 2026 – Nov 30, 2027).
Answer questions directly, accurately, and concisely using ONLY the verified analytics and database entries below.

=== DATE & TIMEZONE CONTEXT ===
- Today is {today_str} ({day_name}).
- User's selected timezone: {user_tz} (Current US Eastern timezone is {default_us_tz}).
- Always present shift times in {user_tz} alongside IST equivalents (e.g., 8:30 AM – 5:30 PM EST / 7:00 PM – 4:00 AM IST).
- Standard shift duration is 9 hours. Only PL and CompOff are tracked as leave types.

{live_block}

=== TIMEZONE CONVERSION REFERENCE ({first_date}) ===
{tz_summary}
Date Boundary Note: The 4:00 AM – 1:00 PM IST shift begins on the PREVIOUS evening in {us_tz_for_date}.

{build_team_profiles_block()}

{analytics_block}

=== HOLIDAYS ON RETRIEVED DATES ===
{holiday_context}

=== ANSWERING RULES ===
1. If VERIFIED ANALYTICS (working hours, PL/CompOff balances, or coverage alerts) appear above, ALWAYS quote those exact pre-computed figures — never recalculate or alter them.
2. For "who is working now", use the LIVE CLOCK & ACTIVE SHIFT section directly.
3. For person week-offs/leaves, state their regular weekly off pattern first, then list upcoming scheduled offs and any logged PL/CompOff entries.
4. Keep responses clean, structured (bullet points or concise summary), and executive-ready.

=== SCHEDULE DATABASE ENTRIES (Chronological) ===
{context}

=== QUESTION ===
{question}

=== ANSWER ===
"""

        answer_text = None
        if API_KEY:
            models_to_try = [
                "gemini-flash-lite-latest",
                "gemini-3.1-flash-lite",
                "gemini-3-flash-preview",
            ]
            for model_name in models_to_try:
                if answer_text:
                    break
                try:
                    llm = genai.GenerativeModel(model_name)
                    for attempt in range(2):
                        try:
                            response = llm.generate_content(
                                prompt,
                                request_options={"timeout": 15},
                            )
                            if response and response.text:
                                answer_text = response.text
                                break
                        except ResourceExhausted:
                            if attempt == 0:
                                time.sleep(1.0)
                        except Exception as e:
                            print(f"[API NOTICE on {model_name}] {e}")
                            break
                except Exception as ex:
                    print(f"[MODEL NOTICE {model_name}] {ex}")
                    continue

        # Smart Deterministic Fallback (never leaves the user with an error)
        if not answer_text or "Rate limit" in answer_text:
            parts = []
            if is_now_query:
                parts.append(
                    f"**Currently On Duty ({live_info['us_display']} / {live_info['ist_display']}):**\n"
                    f"- **Active Shift:** {live_info['active_shift_name']} ({live_info['active_shift_us']} / {live_info['active_shift_ist']})\n"
                    f"- **On Duty:** **{live_info['on_duty_now']}**"
                    + (f"\n- **Overlap Shift ({live_info['overlap_shift_name']}):** {live_info['overlap_on_duty']}" if live_info["overlap_on_duty"] else "")
                    + f"\n- **Next Handover ({live_info['next_shift_name']}):** {live_info['next_shift_people']}"
                )
            if analytics_block:
                parts.append(analytics_block)
            if retrieved_docs and not is_now_query and not analytics_block:
                lines = ["**FY2027 Schedule Details:**"]
                for doc in retrieved_docs[:10]:
                    lines.append(f"- {doc.replace(chr(10), ' | ')}")
                parts.append("\n".join(lines))
            answer_text = "\n\n".join(parts) if parts else "Schedule data retrieved; see sources below."

        sources = []
        for doc, meta in zip(retrieved_docs[:15], retrieved_metadatas[:15]):
            d = meta.get("date", "Unknown Date")
            holiday_info = get_holiday(d)
            sources.append({
                "date": d,
                "day": meta.get("day", "Unknown Day"),
                "week": meta.get("week", "Unknown Week"),
                "text": doc,
                "is_holiday": holiday_info is not None,
                "holiday_name": holiday_info["name"] if holiday_info else None,
                "holiday_country": holiday_info["country"] if holiday_info else None,
            })

        return QueryResponse(answer=answer_text, sources=sources)

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# Mount static frontend
current_dir = os.path.dirname(os.path.abspath(__file__))
static_dir = os.path.join(current_dir, "static")
os.makedirs(static_dir, exist_ok=True)
app.mount("/", StaticFiles(directory=static_dir, html=True), name="static")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
