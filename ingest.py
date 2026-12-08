"""
ingest.py — FY2027 Roster Ingestion & ChromaDB Vector Indexer.

Primary source: Local SQL Server table [Roster_FY2027] in OffshoreShiftRosterDB.
Graceful fallbacks (e.g., Render/Docker cloud deployments):
  1. roster_snapshot.json (exported by offshore roaster/sync_roster.py)
  2. offshore roaster/CCL_Offshore_Roster_FY2027.xlsx (direct Excel parse)

FY2027 Week 1 starts on December 1, 2026.
"""

import datetime
import json
import os
import subprocess
import chromadb
from chromadb.config import Settings
from fastembed import TextEmbedding

FY_START = datetime.date(2026, 12, 1)


def clean_val(val) -> str:
    if val is None:
        return "None"
    val_str = str(val).strip()
    if not val_str or val_str.lower() in ("null", "none"):
        return "None"
    return val_str


def calculate_week(date_str: str) -> str:
    """Calculates FY2027 Week number starting from Dec 1, 2026 (Week 1)."""
    try:
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
        days_diff = (dt - FY_START).days
        if days_diff < 0:
            return "Pre-FY2027"
        week_num = (days_diff // 7) + 1
        return f"Week {week_num}"
    except Exception:
        return "Unknown"


def format_roster_doc(row: dict) -> dict:
    date_val = clean_val(row.get("date"))
    day_val = clean_val(row.get("day"))
    week_val = clean_val(row.get("fy_week"))
    if week_val == "None":
        week_val = calculate_week(date_val)
    shift_4am = clean_val(row.get("shift_4am_1pm"))
    shift_1pm = clean_val(row.get("shift_1pm_10pm"))
    shift_7pm = clean_val(row.get("shift_7pm_4am"))
    week_off = clean_val(row.get("week_off"))
    offshore_lead = clean_val(row.get("offshore_lead"))
    on_leave = clean_val(row.get("on_leave"))
    holiday = clean_val(row.get("holiday"))
    comments = clean_val(row.get("comments"))

    metadata = {
        "date": date_val,
        "day": day_val,
        "week": week_val,
        "shift_4am_1pm": shift_4am,
        "shift_1pm_10pm": shift_1pm,
        "shift_7pm_4am": shift_7pm,
        "week_off": week_off,
        "offshore_lead": offshore_lead,
        "on_leave": on_leave,
        "holiday": holiday,
        "daily_comment": comments,
    }

    doc_text = (
        f"Date: {date_val}\n"
        f"Day: {day_val}\n"
        f"FY Week: {week_val}\n"
        f"4AM - 1PM IST (After Business Hours): {shift_4am}\n"
        f"1PM - 10PM IST (Production): {shift_1pm}\n"
        f"7PM - 4AM IST (Business Hours): {shift_7pm}\n"
        f"Week Off: {week_off}\n"
        f"Offshore Lead / Secondary: {offshore_lead}\n"
        f"On Leave: {on_leave}\n"
        f"Holiday: {holiday}\n"
        f"Comments: {comments}"
    )

    return {"metadata": metadata, "text": doc_text}


def fetch_from_sql_server() -> list:
    """Attempts to read [Roster_FY2027] from local SQL Server Express."""
    query = """
    SET NOCOUNT ON;
    SELECT CONCAT(
        CONVERT(VARCHAR(10), [Date], 23), '||',
        ISNULL([Day], 'None'), '||',
        ISNULL([FY_Week], 'None'), '||',
        ISNULL([Shift_4AM_1PM], 'None'), '||',
        ISNULL([Shift_1PM_10PM], 'None'), '||',
        ISNULL([Shift_7PM_4AM], 'None'), '||',
        ISNULL([Week_Off], 'None'), '||',
        ISNULL([Offshore_Lead], 'None'), '||',
        ISNULL([On_Leave], 'None'), '||',
        ISNULL([Holiday], 'None'), '||',
        ISNULL([Comments], 'None')
    )
    FROM [Roster_FY2027]
    ORDER BY [Date];
    """
    try:
        result = subprocess.run(
            ["sqlcmd", "-S", ".\\SQLEXPRESS", "-E", "-C", "-d", "OffshoreShiftRosterDB", "-W", "-Q", query],
            capture_output=True,
            text=True,
            check=True,
        )
    except Exception as e:
        print(f"[INGEST NOTICE] SQL Server [Roster_FY2027] unavailable ({e}). Checking snapshot/Excel fallback...")
        return []

    data_lines = [line for line in result.stdout.strip().splitlines() if "||" in line]
    rows = []
    for line in data_lines:
        parts = line.split("||")
        if len(parts) < 11:
            continue
        rows.append({
            "date": parts[0].strip(),
            "day": parts[1].strip(),
            "fy_week": parts[2].strip(),
            "shift_4am_1pm": parts[3].strip(),
            "shift_1pm_10pm": parts[4].strip(),
            "shift_7pm_4am": parts[5].strip(),
            "week_off": parts[6].strip(),
            "offshore_lead": parts[7].strip(),
            "on_leave": parts[8].strip(),
            "holiday": parts[9].strip(),
            "comments": parts[10].strip(),
        })
    if rows:
        print(f"Fetched {len(rows)} FY2027 roster rows from SQL Server.")
    return rows


def fetch_from_snapshot() -> list:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    snapshot_path = os.path.join(base_dir, "roster_snapshot.json")
    if not os.path.exists(snapshot_path):
        return []
    try:
        with open(snapshot_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        rows = data.get("schedule", [])
        if rows:
            print(f"Loaded {len(rows)} FY2027 roster rows from roster_snapshot.json.")
        return rows
    except Exception as e:
        print(f"[INGEST NOTICE] Failed to read roster_snapshot.json: {e}")
        return []


def fetch_from_excel() -> list:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base_dir, "offshore roaster", "CCL_Offshore_Roster_FY2027.xlsx"),
        os.path.join(base_dir, "CCL_Offshore_Roster_FY2027.xlsx"),
    ]
    excel_path = next((p for p in candidates if os.path.exists(p)), None)
    if not excel_path:
        return []
    try:
        import importlib.util
        sync_script = os.path.join(base_dir, "offshore roaster", "sync_roster.py")
        spec = importlib.util.spec_from_file_location("sync_roster", sync_script)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        data = mod.parse_workbook(excel_path)
        rows = data.get("schedule", [])
        if rows:
            print(f"Parsed {len(rows)} FY2027 roster rows directly from {os.path.basename(excel_path)}.")
        return rows
    except Exception as e:
        print(f"[INGEST NOTICE] Failed to parse Excel directly: {e}")
        return []


def fetch_db_roster() -> list:
    """Returns formatted RAG documents from SQL Server, snapshot JSON, Excel, or baseline FY2027."""
    rows = fetch_from_sql_server()
    if not rows:
        rows = fetch_from_snapshot()
    if not rows:
        rows = fetch_from_excel()
    if not rows:
        try:
            from generate_fy2027_template import build_baseline_data
            rows = build_baseline_data().get("schedule", [])
            print(f"[INGEST NOTICE] Loaded {len(rows)} baseline FY2027 schedule rows.")
        except Exception:
            rows = []
    return [format_roster_doc(r) for r in rows]


def main():
    docs = fetch_db_roster()
    if not docs:
        print("[ERROR] No FY2027 schedule records found in SQL Server, snapshot, or Excel.")
        return

    print("Loading fastembed ONNX model ('sentence-transformers/all-MiniLM-L6-v2')...")
    model = TextEmbedding("sentence-transformers/all-MiniLM-L6-v2")

    print(f"Generating embeddings for {len(docs)} FY2027 schedule chunks...")
    texts = [doc["text"] for doc in docs]
    embeddings_list = [emb.tolist() for emb in model.embed(texts)]

    base_dir = os.path.dirname(os.path.abspath(__file__))
    chroma_path = os.path.join(base_dir, "chroma_db")
    print(f"Initializing ChromaDB at '{chroma_path}'...")
    chroma_client = chromadb.PersistentClient(
        path=chroma_path,
        settings=Settings(anonymized_telemetry=False),
    )

    collection_name = "schedule"
    try:
        chroma_client.delete_collection(name=collection_name)
        print(f"Cleared existing '{collection_name}' collection.")
    except Exception:
        pass

    collection = chroma_client.create_collection(name=collection_name)
    ids = [f"fy2027_{i}" for i in range(len(docs))]
    metadatas = [doc["metadata"] for doc in docs]

    collection.add(ids=ids, documents=texts, embeddings=embeddings_list, metadatas=metadatas)
    print(f"[SUCCESS] FY2027 ingestion complete! Total indexed entries: {collection.count()}")


if __name__ == "__main__":
    main()
