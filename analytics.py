"""
analytics.py — Deterministic Analytics Engine for CCL Offshore Roster AI (FY2027).

Computes exact, verified metrics directly in Python (never guessed by the LLM):
  - Weekly & Monthly working hours per team member (9h standard shift + custom time parsing)
  - PL & CompOff leave balances per team member
  - Real-time active shift coverage & next handover
  - Upcoming coverage gap & conflict alerts

Data loading priority:
  1. roster_snapshot.json (updated by offshore roaster/sync_roster.py)
  2. offshore roaster/CCL_Offshore_Roster_FY2027.xlsx (direct parse)
  3. Baseline FY2027 schedule via generate_fy2027_template.py (in-memory fallback)
"""

from collections import defaultdict
from datetime import datetime, date, timedelta
import json
import os
import re

from timezone_utils import get_current_clocks, get_us_tz_label, SHIFT_TIMES_IST
from holidays import get_all_holidays, get_holiday

DEFAULT_TEAM = [
    {"employee": "Akhil", "role": "Offshore Engineer", "regular_shift": "Wed-Thu 1PM-10PM IST; Fri-Sun 7PM-4AM IST (Fri overlap w/ Suraj)", "regular_week_off": "Mon & Tue", "std_shift_hours": 9.0, "annual_pl_quota": 18.0, "compoff_opening_bal": 0.0, "active": True},
    {"employee": "Gopi",  "role": "Offshore Engineer", "regular_shift": "Sat-Wed 4:00 AM - 1:00 PM IST (After Business Hours)",              "regular_week_off": "Thu & Fri", "std_shift_hours": 9.0, "annual_pl_quota": 18.0, "compoff_opening_bal": 0.0, "active": True},
    {"employee": "Rohit", "role": "Offshore Lead",     "regular_shift": "Mon-Wed 2PM-11PM IST (Lead); Thu-Fri 4AM-1PM IST (Secondary 2PM-11PM IST daily)", "regular_week_off": "Sat & Sun", "std_shift_hours": 9.0, "annual_pl_quota": 18.0, "compoff_opening_bal": 0.0, "active": True},
    {"employee": "Siva",  "role": "Offshore Engineer", "regular_shift": "Fri-Tue 1:00 PM - 10:00 PM IST (Production)",                       "regular_week_off": "Wed & Thu", "std_shift_hours": 9.0, "annual_pl_quota": 18.0, "compoff_opening_bal": 0.0, "active": True},
    {"employee": "Suraj", "role": "Offshore Engineer", "regular_shift": "Mon-Fri 7:00 PM - 4:00 AM IST (Business Hours; Fri overlap w/ Akhil)", "regular_week_off": "Sat & Sun", "std_shift_hours": 9.0, "annual_pl_quota": 18.0, "compoff_opening_bal": 0.0, "active": True},
]

_CACHE = {"mtime": None, "data": None}


def _snapshot_path() -> str:
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "roster_snapshot.json")


def load_roster_data(force_reload: bool = False) -> dict:
    """Loads FY2027 structured roster data with mtime caching."""
    snap_path = _snapshot_path()
    if os.path.exists(snap_path):
        mtime = os.path.getmtime(snap_path)
        if not force_reload and _CACHE["data"] is not None and _CACHE["mtime"] == mtime:
            return _CACHE["data"]
        try:
            with open(snap_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if data.get("schedule"):
                _CACHE["mtime"] = mtime
                _CACHE["data"] = data
                return data
        except Exception as e:
            print(f"[ANALYTICS WARNING] Failed reading snapshot: {e}")

    # Fallback: try parsing Excel directly
    base_dir = os.path.dirname(os.path.abspath(__file__))
    excel_candidates = [
        os.path.join(base_dir, "offshore roaster", "CCL_Offshore_Roster_FY2027.xlsx"),
        os.path.join(base_dir, "offshore roaster", "CCL_Offshore_Roster_FY2027_Template.xlsx"),
        os.path.join(base_dir, "CCL_Offshore_Roster_FY2027.xlsx"),
    ]
    for ex in excel_candidates:
        if os.path.exists(ex):
            try:
                import importlib.util
                sync_script = os.path.join(base_dir, "offshore roaster", "sync_roster.py")
                spec = importlib.util.spec_from_file_location("sync_roster", sync_script)
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                data = mod.parse_workbook(ex)
                if data.get("schedule"):
                    _CACHE["mtime"] = os.path.getmtime(ex)
                    _CACHE["data"] = data
                    return data
            except Exception as e:
                print(f"[ANALYTICS WARNING] Failed parsing Excel: {e}")

    # Final fallback: generate FY2027 baseline in memory so analytics never crash before first sync
    try:
        from generate_fy2027_template import build_baseline_data
        data = build_baseline_data()
        _CACHE["mtime"] = -1
        _CACHE["data"] = data
        return data
    except Exception:
        return {
            "fiscal_year": "FY2027",
            "fy_start": "2026-12-01",
            "fy_end": "2027-11-30",
            "standard_shift_hours": 9,
            "synced_at": None,
            "schedule": [],
            "leave_tracker": [],
            "team_config": DEFAULT_TEAM,
            "holidays": get_all_holidays(),
        }


def get_team_config() -> list:
    data = load_roster_data()
    team = data.get("team_config") or DEFAULT_TEAM
    return [t for t in team if t.get("active", True)]


def get_team_names() -> list:
    return [t["employee"] for t in get_team_config()]


def _parse_hour_token(hour_str: str, ampm: str = None) -> float:
    """Converts '7', '7:30', '12' + optional 'AM'/'PM' into 24-hour float."""
    if ":" in hour_str:
        h, m = hour_str.split(":", 1)
        val = int(h) + int(m) / 60.0
    else:
        val = float(int(hour_str))
    if ampm:
        ap = ampm.upper()
        if ap == "AM":
            if val >= 12.0:
                val -= 12.0
        elif ap == "PM":
            if val < 12.0:
                val += 12.0
    return val


def parse_custom_shift_hours(segment: str, default_hours: float = 9.0) -> float:
    """
    Extracts custom hours from shift entries like:
      - 'Rohit (7AM-1PM)'     -> 6.0
      - 'Gopi (3PM-12AM)'     -> 9.0
      - 'Nagesh (10PM-7AM)'   -> 9.0
      - 'Siva (1-10 PM)'      -> 9.0
      - 'Suraj (4h)'          -> 4.0
    Falls back to `default_hours` (9.0) if no override time range is given.
    """
    # Explicit hours shorthand e.g. (4h) or (6 hrs)
    m_hrs = re.search(r"\((\d+(?:\.\d+)?)\s*(?:h|hr|hrs|hours)\)", segment, re.IGNORECASE)
    if m_hrs:
        return float(m_hrs.group(1))

    # Time range e.g. 7AM - 1PM, 3PM to 12AM, 1 - 10 PM
    m_range = re.search(
        r"(\d{1,2}(?::\d{2})?)\s*(AM|PM)?\s*(?:-|to)\s*(\d{1,2}(?::\d{2})?)\s*(AM|PM)?",
        segment,
        re.IGNORECASE,
    )
    if not m_range:
        return default_hours

    s_str, s_ap, e_str, e_ap = m_range.groups()
    if not s_ap and not e_ap:
        return default_hours

    # If only end has AM/PM (e.g. '1 - 10 PM'), infer start AM/PM intelligently
    if not s_ap and e_ap:
        s_num = int(s_str.split(":")[0])
        e_num = int(e_str.split(":")[0])
        s_ap = e_ap if s_num <= e_num else ("AM" if e_ap.upper() == "PM" else "PM")
    if s_ap and not e_ap:
        e_ap = "AM" if s_ap.upper() == "PM" else "PM"

    start_h = _parse_hour_token(s_str, s_ap)
    end_h = _parse_hour_token(e_str, e_ap)
    diff = (end_h - start_h) % 24.0
    if diff <= 0 or diff > 16:
        return default_hours
    return round(diff, 2)


def _extract_assignments_from_cell(cell_text: str, team_hours_map: dict) -> dict:
    """
    Parses a single shift cell (e.g. 'Siva / Gopi (3PM-12AM)') into {employee: hours}.
    """
    if not cell_text or cell_text.lower() == "none":
        return {}
    result = {}
    # Split on '/', ';', ',', or '&'
    segments = [seg.strip() for seg in re.split(r"[/;,&]+", cell_text) if seg.strip()]
    for seg in segments:
        seg_low = seg.lower()
        for emp, std_hrs in team_hours_map.items():
            if re.search(r"\b" + re.escape(emp.lower()) + r"\b", seg_low):
                hrs = parse_custom_shift_hours(seg, default_hours=std_hrs)
                result[emp] = max(result.get(emp, 0.0), hrs)
    return result


def get_working_hours(month: str = None, week: int = None, employee: str = None) -> dict:
    """
    Computes exact working hours & shift counts per team member.
    Optional filters:
      - month: 'YYYY-MM' (e.g. '2026-12', '2027-01')
      - week:  int FY week number (1..53)
      - employee: filter for a specific team member
    """
    data = load_roster_data()
    team = get_team_config()
    team_hours_map = {t["employee"]: float(t.get("std_shift_hours", 9.0)) for t in team}
    schedule = data.get("schedule", [])

    # Filter rows
    filtered = []
    week_label = f"Week {week}" if week is not None else None
    for row in schedule:
        d = row.get("date", "")
        if month and not d.startswith(month):
            continue
        if week_label and row.get("fy_week", "").replace("  ", " ").lower() != week_label.lower():
            continue
        filtered.append(row)

    emp_stats = {
        emp: {
            "employee": emp,
            "role": next((t["role"] for t in team if t["employee"] == emp), "Offshore Engineer"),
            "std_shift_hours": team_hours_map[emp],
            "total_shifts": 0,
            "total_hours": 0.0,
            "weekend_shifts": 0,
            "holiday_shifts": 0,
            "shift_breakdown": {"4AM_1PM": 0, "1PM_10PM": 0, "7PM_4AM": 0, "LEAD": 0},
            "weekly_hours": defaultdict(float),
            "monthly_hours": defaultdict(float),
        }
        for emp in team_hours_map
    }

    for row in filtered:
        d = row.get("date", "")
        day = row.get("day", "")
        fy_week = row.get("fy_week", "Unknown")
        month_key = d[:7]
        is_wknd = day in ("Saturday", "Sunday")
        is_hol = bool(row.get("holiday")) or (get_holiday(d) is not None)
        on_leave_low = (row.get("on_leave") or "").lower()
        week_off_low = (row.get("week_off") or "").lower()

        day_seen = {}  # emp -> (shift_key, hrs)
        for col_key, shift_key in [
            ("shift_4am_1pm", "4AM_1PM"),
            ("shift_1pm_10pm", "1PM_10PM"),
            ("shift_7pm_4am", "7PM_4AM"),
        ]:
            assigned = _extract_assignments_from_cell(row.get(col_key, ""), team_hours_map)
            for emp, hrs in assigned.items():
                if re.search(r"\b" + re.escape(emp.lower()) + r"\b", on_leave_low):
                    continue
                if emp not in day_seen or hrs > day_seen[emp][1]:
                    day_seen[emp] = (shift_key, hrs)

        # Also count primary Offshore/Lead shifts (e.g. Rohit Mon-Wed 2PM-11PM), skipping Secondary & Week_Off days
        lead_text = (row.get("offshore_lead") or "").strip()
        if lead_text and "secondary" not in lead_text.lower():
            lead_assigned = _extract_assignments_from_cell(lead_text, team_hours_map)
            for emp, hrs in lead_assigned.items():
                if emp in day_seen:
                    continue
                if re.search(r"\b" + re.escape(emp.lower()) + r"\b", on_leave_low):
                    continue
                if re.search(r"\b" + re.escape(emp.lower()) + r"\b", week_off_low):
                    continue
                day_seen[emp] = ("LEAD", hrs)

        for emp, (shift_key, hrs) in day_seen.items():
            st = emp_stats[emp]
            st["total_shifts"] += 1
            st["total_hours"] = round(st["total_hours"] + hrs, 2)
            st["shift_breakdown"][shift_key] += 1
            if is_wknd:
                st["weekend_shifts"] += 1
            if is_hol:
                st["holiday_shifts"] += 1
            st["weekly_hours"][fy_week] = round(st["weekly_hours"][fy_week] + hrs, 2)
            st["monthly_hours"][month_key] = round(st["monthly_hours"][month_key] + hrs, 2)

    # Convert defaultdicts to sorted dicts
    employees_out = []
    for emp, st in emp_stats.items():
        if employee and emp.lower() != employee.lower():
            continue
        sorted_weeks = dict(
            sorted(
                st["weekly_hours"].items(),
                key=lambda kv: int(re.search(r"\d+", kv[0]).group()) if re.search(r"\d+", kv[0]) else 999,
            )
        )
        sorted_months = dict(sorted(st["monthly_hours"].items()))
        num_weeks = max(len(sorted_weeks), 1)
        employees_out.append({
            **st,
            "avg_weekly_hours": round(st["total_hours"] / num_weeks, 1) if st["total_hours"] else 0.0,
            "weekly_hours": sorted_weeks,
            "monthly_hours": sorted_months,
        })

    available_months = sorted({r["date"][:7] for r in schedule if r.get("date")})
    return {
        "fiscal_year": "FY2027",
        "filter_month": month,
        "filter_week": week,
        "days_evaluated": len(filtered),
        "standard_shift_hours": 9,
        "available_months": available_months,
        "employees": employees_out,
    }


def get_leave_summary(employee: str = None) -> dict:
    """
    Computes exact PL & CompOff balances per team member from Leave_Tracker + Team_Config.
    """
    data = load_roster_data()
    team = get_team_config()
    entries = data.get("leave_tracker", [])
    today_str = date.today().strftime("%Y-%m-%d")

    balances = {}
    for t in team:
        emp = t["employee"]
        balances[emp] = {
            "employee": emp,
            "role": t.get("role", "Offshore Engineer"),
            "pl_quota": float(t.get("annual_pl_quota", 18.0)),
            "pl_used": 0.0,
            "pl_planned": 0.0,
            "pl_remaining": float(t.get("annual_pl_quota", 18.0)),
            "compoff_opening": float(t.get("compoff_opening_bal", 0.0)),
            "compoff_earned": 0.0,
            "compoff_used": 0.0,
            "compoff_balance": float(t.get("compoff_opening_bal", 0.0)),
        }

    active_entries = []
    for entry in entries:
        status = (entry.get("status") or "Approved").strip()
        if status.lower() == "cancelled":
            continue
        emp = entry.get("employee", "")
        if emp not in balances:
            continue
        ltype = (entry.get("type") or "").strip().lower()
        days = float(entry.get("days", 1.0))
        d_str = entry.get("date", "")

        b = balances[emp]
        if ltype == "pl":
            if status.lower() == "planned" and d_str > today_str:
                b["pl_planned"] = round(b["pl_planned"] + days, 1)
            else:
                b["pl_used"] = round(b["pl_used"] + days, 1)
        elif "earned" in ltype:
            b["compoff_earned"] = round(b["compoff_earned"] + days, 1)
        elif "compoff" in ltype or "used" in ltype:
            b["compoff_used"] = round(b["compoff_used"] + days, 1)

        active_entries.append(entry)

    for b in balances.values():
        b["pl_remaining"] = round(b["pl_quota"] - b["pl_used"] - b["pl_planned"], 1)
        b["compoff_balance"] = round(b["compoff_opening"] + b["compoff_earned"] - b["compoff_used"], 1)

    emp_list = list(balances.values())
    if employee:
        emp_list = [b for b in emp_list if b["employee"].lower() == employee.lower()]
        active_entries = [e for e in active_entries if e.get("employee", "").lower() == employee.lower()]

    upcoming = sorted(
        [e for e in active_entries if e.get("date", "") >= today_str],
        key=lambda x: x.get("date", ""),
    )

    return {
        "fiscal_year": "FY2027",
        "leave_types": ["PL", "CompOff"],
        "employees": emp_list,
        "upcoming_entries": upcoming,
        "all_entries": sorted(active_entries, key=lambda x: x.get("date", ""), reverse=True),
    }


def get_live_coverage() -> dict:
    """Returns live IST + US Eastern clocks, active shift, who is on duty right now, and next shift."""
    clocks = get_current_clocks()
    data = load_roster_data()
    schedule = data.get("schedule", [])
    roster_date = clocks["roster_date"]

    today_row = next((r for r in schedule if r.get("date") == roster_date), None)

    key_to_col = {
        "4AM_1PM": "shift_4am_1pm",
        "1PM_10PM": "shift_1pm_10pm",
        "7PM_4AM": "shift_7pm_4am",
    }

    active_people = "Not scheduled"
    overlap_people = None
    next_people = "Not scheduled"
    week_off = "None"
    offshore_lead = "Rohit (Secondary 2PM-11PM IST)"
    on_leave = "None"
    holiday_info = get_holiday(roster_date)

    if today_row:
        active_people = today_row.get(key_to_col[clocks["active_shift_key"]]) or "Unassigned"
        if clocks["overlap_shift_key"]:
            overlap_people = today_row.get(key_to_col[clocks["overlap_shift_key"]]) or None
        week_off = today_row.get("week_off") or "None"
        offshore_lead = today_row.get("offshore_lead") or offshore_lead
        on_leave = today_row.get("on_leave") or "None"

        # Next shift could be on tomorrow's row if active shift is 7PM-4AM
        next_key = clocks["next_shift_key"]
        if clocks["active_shift_key"] == "7PM_4AM":
            next_date = (datetime.strptime(roster_date, "%Y-%m-%d").date() + timedelta(days=1)).strftime("%Y-%m-%d")
            next_row = next((r for r in schedule if r.get("date") == next_date), today_row)
            next_people = (next_row.get(key_to_col[next_key]) if next_row else None) or "Unassigned"
        else:
            next_people = today_row.get(key_to_col[next_key]) or "Unassigned"

    return {
        **clocks,
        "on_duty_now": active_people,
        "overlap_on_duty": overlap_people,
        "next_shift_people": next_people,
        "week_off_today": week_off,
        "offshore_lead_today": offshore_lead,
        "on_leave_today": on_leave,
        "holiday_today": holiday_info,
        "has_schedule_for_today": today_row is not None,
    }


def get_weekly_timeline(tz_mode: str = "ET") -> dict:
    """
    Returns the 5-person 24/7 weekly coverage timeline (Monday-Sunday) and master table
    for the executive visual timeline view, supporting EST/EDT and IST modes.
    """
    us_label = get_us_tz_label()
    mode = (tz_mode or "ET").upper()
    if mode == "ET":
        mode = us_label

    # Master 5-person weekly pattern (IST day-based)
    master_days = [
        {"day": "Monday",    "s_4am": "Gopi",  "s_1pm": "Siva",  "s_7pm": "Suraj",         "week_off": "Akhil",         "lead_ist": "Rohit (2PM - 11PM IST)",          "lead_est": "Rohit (3:30 AM - 12:30 PM EST)", "lead_edt": "Rohit (4:30 AM - 1:30 PM EDT)"},
        {"day": "Tuesday",   "s_4am": "Gopi",  "s_1pm": "Siva",  "s_7pm": "Suraj",         "week_off": "Akhil",         "lead_ist": "Rohit (2PM - 11PM IST)",          "lead_est": "Rohit (3:30 AM - 12:30 PM EST)", "lead_edt": "Rohit (4:30 AM - 1:30 PM EDT)"},
        {"day": "Wednesday", "s_4am": "Gopi",  "s_1pm": "Akhil", "s_7pm": "Suraj",         "week_off": "Siva",          "lead_ist": "Rohit (2PM - 11PM IST)",          "lead_est": "Rohit (3:30 AM - 12:30 PM EST)", "lead_edt": "Rohit (4:30 AM - 1:30 PM EDT)"},
        {"day": "Thursday",  "s_4am": "Rohit", "s_1pm": "Akhil", "s_7pm": "Suraj",         "week_off": "Gopi / Siva",   "lead_ist": "Rohit (4AM - 1PM IST Primary)",   "lead_est": "Rohit (5:30 PM - 2:30 AM EST)",  "lead_edt": "Rohit (6:30 PM - 3:30 AM EDT)"},
        {"day": "Friday",    "s_4am": "Rohit", "s_1pm": "Siva",  "s_7pm": "Akhil / Suraj", "week_off": "Gopi",          "lead_ist": "Rohit (4AM - 1PM IST Primary)",   "lead_est": "Rohit (5:30 PM - 2:30 AM EST)",  "lead_edt": "Rohit (6:30 PM - 3:30 AM EDT)"},
        {"day": "Saturday",  "s_4am": "Gopi",  "s_1pm": "Siva",  "s_7pm": "Akhil",         "week_off": "Suraj / Rohit", "lead_ist": "Rohit (Secondary 2PM - 11PM IST)","lead_est": "Rohit (Secondary 3:30 AM - 12:30 PM EST)", "lead_edt": "Rohit (Secondary 4:30 AM - 1:30 PM EDT)"},
        {"day": "Sunday",    "s_4am": "Gopi",  "s_1pm": "Siva",  "s_7pm": "Akhil",         "week_off": "Suraj / Rohit", "lead_ist": "Rohit (Secondary 2PM - 11PM IST)","lead_est": "Rohit (Secondary 3:30 AM - 12:30 PM EST)", "lead_edt": "Rohit (Secondary 4:30 AM - 1:30 PM EDT)"},
    ]

    # Build 24-hour visual segments (0.0 .. 24.0) matching the approved timeline graphic
    timeline_days = []
    if mode in ("EST", "EDT"):
        is_edt_mode = (mode == "EDT")
        # EST boundaries: 0..2.5 (prev eve after-hrs), 2.5..11.5 (prod), 8.5..17.5 (biz hrs), 17.5..24 (eve after-hrs)
        # EDT boundaries: +1h -> 0..3.5, 3.5..12.5, 9.5..18.5, 18.5..24
        b_early_end = 3.5 if is_edt_mode else 2.5
        b_prod_start, b_prod_end = b_early_end, (12.5 if is_edt_mode else 11.5)
        b_biz_start, b_biz_end = (9.5 if is_edt_mode else 8.5), (18.5 if is_edt_mode else 17.5)
        b_eve_start = b_biz_end

        # In US Eastern: Thu/Fri evening After Business Hours is Rohit; early morning Fri/Sat is Rohit
        est_early_after = ["Gopi", "Gopi", "Gopi", "Gopi", "Rohit", "Rohit", "Gopi"]
        est_eve_after   = ["Gopi", "Gopi", "Gopi", "Rohit", "Rohit", "Gopi", "Gopi"]

        for i, row in enumerate(master_days):
            timeline_days.append({
                "day": row["day"],
                "week_off": row["week_off"],
                "lead": row["lead_edt"] if is_edt_mode else row["lead_est"],
                "track_primary": [
                    {"label": est_early_after[i], "start": 0.0, "end": b_early_end, "shift": "After Business Hours"},
                    {"label": row["s_1pm"],       "start": b_prod_start, "end": b_prod_end, "shift": "Production"},
                    {"label": est_eve_after[i],   "start": b_eve_start, "end": 24.0, "shift": "After Business Hours"},
                ],
                "track_overlap": [
                    {"label": row["s_7pm"], "start": b_biz_start, "end": b_biz_end, "shift": "Business Hours"},
                ],
            })
        note = (
            f"Rohit is available in secondary Offshore/Lead capacity from "
            f"{'4:30 AM to 1:30 PM EDT' if is_edt_mode else '3:30 AM to 12:30 PM EST'} (2:00 PM – 11:00 PM IST) every day."
        )
    else:
        # IST boundaries: 0..4 (prev biz hrs cont.), 4..13 (After Biz), 13..22 (Prod), 19..24 (Biz Hrs overlap)
        prev_biz = ["Akhil", "Suraj", "Suraj", "Suraj", "Suraj", "Akhil / Suraj", "Akhil"]
        for i, row in enumerate(master_days):
            timeline_days.append({
                "day": row["day"],
                "week_off": row["week_off"],
                "lead": row["lead_ist"],
                "track_primary": [
                    {"label": prev_biz[i],  "start": 0.0,  "end": 4.0,  "shift": "Business Hours (cont.)"},
                    {"label": row["s_4am"], "start": 4.0,  "end": 13.0, "shift": "After Business Hours"},
                    {"label": row["s_1pm"], "start": 13.0, "end": 22.0, "shift": "Production"},
                ],
                "track_overlap": [
                    {"label": row["s_7pm"], "start": 19.0, "end": 24.0, "shift": "Business Hours"},
                ],
            })
        note = "Rohit is available in secondary Offshore/Lead capacity from 2:00 PM to 11:00 PM IST every day."

    return {
        "timezone": mode,
        "team_count": 5,
        "team_key": ["Gopi", "Siva", "Suraj", "Akhil", "Rohit", "Akhil / Suraj"],
        "secondary_note": note,
        "timeline": timeline_days,
        "master_table": master_days,
    }


def get_coverage_alerts(days_ahead: int = 30) -> dict:
    """Scans the next `days_ahead` days for uncovered shifts, leave conflicts, and upcoming holidays."""
    data = load_roster_data()
    schedule = data.get("schedule", [])
    team_names = get_team_names()

    today = date.today()
    end_dt = today + timedelta(days=days_ahead)
    today_str = today.strftime("%Y-%m-%d")
    end_str = end_dt.strftime("%Y-%m-%d")

    alerts = []
    holiday_coverage = []

    for row in schedule:
        d = row.get("date", "")
        if not (today_str <= d <= end_str):
            continue

        # 1. Uncovered shifts
        for col, label in [
            ("shift_4am_1pm", "4AM-1PM IST (After Business Hours)"),
            ("shift_1pm_10pm", "1PM-10PM IST (Production)"),
            ("shift_7pm_4am", "7PM-4AM IST (Business Hours)"),
        ]:
            if not (row.get(col) or "").strip():
                alerts.append({
                    "severity": "high",
                    "type": "uncovered_shift",
                    "date": d,
                    "day": row.get("day", ""),
                    "message": f"No one assigned to {label}",
                })

        # 2. Conflict: scheduled + on leave
        on_leave = (row.get("on_leave") or "").strip()
        if on_leave:
            shifts_text = f"{row.get('shift_4am_1pm', '')} {row.get('shift_1pm_10pm', '')} {row.get('shift_7pm_4am', '')}"
            for emp in team_names:
                if re.search(r"\b" + re.escape(emp) + r"\b", on_leave, re.IGNORECASE) and re.search(
                    r"\b" + re.escape(emp) + r"\b", shifts_text, re.IGNORECASE
                ):
                    alerts.append({
                        "severity": "medium",
                        "type": "leave_conflict",
                        "date": d,
                        "day": row.get("day", ""),
                        "message": f"{emp} is listed in both a shift and On_Leave ({on_leave})",
                    })

        # 3. Holiday coverage preview
        hol = get_holiday(d)
        if hol:
            holiday_coverage.append({
                "date": d,
                "day": row.get("day", ""),
                "holiday": hol["name"],
                "country": hol["country"],
                "shift_4am_1pm": row.get("shift_4am_1pm", ""),
                "shift_1pm_10pm": row.get("shift_1pm_10pm", ""),
                "shift_7pm_4am": row.get("shift_7pm_4am", ""),
                "on_leave": on_leave or "None",
            })

    return {
        "window_days": days_ahead,
        "alert_count": len(alerts),
        "alerts": alerts,
        "upcoming_holiday_coverage": holiday_coverage,
    }


def get_holidays_with_coverage() -> list:
    """Returns all FY2027 holidays enriched with scheduled shift coverage from Schedule."""
    data = load_roster_data()
    sched_map = {r["date"]: r for r in data.get("schedule", [])}
    out = []
    for h in get_all_holidays():
        row = sched_map.get(h["date"], {})
        out.append({
            **h,
            "day": row.get("day", ""),
            "fy_week": row.get("fy_week", ""),
            "shift_4am_1pm": row.get("shift_4am_1pm", "—"),
            "shift_1pm_10pm": row.get("shift_1pm_10pm", "—"),
            "shift_7pm_4am": row.get("shift_7pm_4am", "—"),
            "on_leave": row.get("on_leave", ""),
        })
    return out


def build_analytics_context(question: str, month_prefix: str = None, week_num: int = None, people: list = None) -> str:
    """
    If the user's question asks about working hours, PL/CompOff balances, or coverage alerts,
    returns pre-computed verified numbers to inject into the Gemini prompt.
    """
    q = question.lower()
    blocks = []

    asks_hours = any(kw in q for kw in [
        "working hours", "work hours", "hours", "how many shifts", "shift count",
        "overtime", "workload", "weekly hours", "monthly hours"
    ])
    asks_leaves = any(kw in q for kw in [
        "pl ", " pl", "paid leave", "compoff", "comp off", "comp-off",
        "leave balance", "remaining leave", "leaves taken", "how many leaves", "leave tracker"
    ])
    asks_alerts = any(kw in q for kw in ["coverage gap", "uncovered", "alert", "conflict", "understaffed"])

    if asks_hours:
        target_emp = people[0] if people and len(people) == 1 else None
        # Default to current month if neither month nor week specified and query says "this month"
        eff_month = month_prefix
        if not eff_month and not week_num and "this month" in q:
            eff_month = date.today().strftime("%Y-%m")
        hrs_data = get_working_hours(month=eff_month, week=week_num, employee=target_emp)
        scope = (
            f"Month {eff_month}" if eff_month
            else (f"FY2027 Week {week_num}" if week_num else "Full FY2027 (Dec 2026 - Nov 2027)")
        )
        lines = [f"=== VERIFIED WORKING HOURS ANALYTICS ({scope} | Standard Shift = 9 hrs) ==="]
        for e in hrs_data["employees"]:
            lines.append(
                f"  - {e['employee']}: {e['total_hours']} hrs ({e['total_shifts']} shifts; "
                f"avg {e['avg_weekly_hours']} hrs/wk; weekend shifts: {e['weekend_shifts']}; "
                f"holiday shifts: {e['holiday_shifts']})"
            )
            if eff_month and e["weekly_hours"]:
                wk_str = ", ".join(f"{k}: {v}h" for k, v in e["weekly_hours"].items())
                lines.append(f"      Weekly breakdown: {wk_str}")
        blocks.append("\n".join(lines))

    if asks_leaves:
        target_emp = people[0] if people and len(people) == 1 else None
        lv = get_leave_summary(employee=target_emp)
        lines = ["=== VERIFIED PL & COMPOFF BALANCES (FY2027) ==="]
        for e in lv["employees"]:
            lines.append(
                f"  - {e['employee']}: PL Quota={e['pl_quota']}, Used={e['pl_used']}, "
                f"Planned={e['pl_planned']}, Remaining={e['pl_remaining']} | "
                f"CompOff Opening={e['compoff_opening']}, Earned={e['compoff_earned']}, "
                f"Used={e['compoff_used']}, Balance={e['compoff_balance']}"
            )
        if lv["upcoming_entries"]:
            lines.append("  Upcoming PL/CompOff Entries:")
            for u in lv["upcoming_entries"][:10]:
                lines.append(f"    * {u['date']} - {u['employee']} ({u['type']}, {u['days']}d, {u['status']}) {u.get('notes', '')}")
        else:
            lines.append("  Upcoming PL/CompOff Entries: None currently logged in Leave_Tracker.")
        blocks.append("\n".join(lines))

    if asks_alerts:
        al = get_coverage_alerts(days_ahead=30)
        lines = [f"=== VERIFIED COVERAGE ALERTS (Next 30 Days: {al['alert_count']} issue(s)) ==="]
        if al["alerts"]:
            for a in al["alerts"][:15]:
                lines.append(f"  - [{a['severity'].upper()}] {a['date']} ({a['day']}): {a['message']}")
        else:
            lines.append("  No uncovered shifts or leave conflicts detected in the next 30 days.")
        blocks.append("\n".join(lines))

    return "\n\n".join(blocks)
