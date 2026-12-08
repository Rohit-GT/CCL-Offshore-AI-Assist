"""
timezone_utils.py — Dynamic IST <-> US Eastern (EST/EDT) utilities for CCL Offshore Roster AI.

Automatically computes US Daylight Saving Time boundaries for ANY year:
  - EDT (UTC-4) starts: 2nd Sunday of March  (IST is 9h 30min ahead)
  - EST (UTC-5) starts: 1st Sunday of November (IST is 10h 30min ahead)

FY2027 DST Schedule:
  - Dec 1, 2026 -> Mar 13, 2027 : EST (UTC-5)
  - Mar 14, 2027 -> Nov 6, 2027 : EDT (UTC-4)
  - Nov 7, 2027 -> Nov 30, 2027 : EST (UTC-5)
"""

from datetime import datetime, date, timedelta, timezone


IST_TZ = timezone(timedelta(hours=5, minutes=30))
EDT_TZ = timezone(timedelta(hours=-4))
EST_TZ = timezone(timedelta(hours=-5))


def _nth_sunday(year: int, month: int, n: int) -> date:
    """Returns the date of the nth Sunday (1-indexed) in a given year and month."""
    first = date(year, month, 1)
    # weekday(): Monday=0 .. Sunday=6
    days_to_sunday = (6 - first.weekday()) % 7
    first_sunday = first + timedelta(days=days_to_sunday)
    return first_sunday + timedelta(weeks=n - 1)


def get_dst_bounds(year: int) -> tuple:
    """Returns (edt_start_date, edt_end_date) for US Eastern Time in `year`."""
    edt_start = _nth_sunday(year, 3, 2)   # 2nd Sunday of March
    edt_end = _nth_sunday(year, 11, 1)    # 1st Sunday of November
    return edt_start, edt_end


def _parse_date(date_input) -> date:
    if date_input is None:
        return datetime.now(IST_TZ).date()
    if isinstance(date_input, datetime):
        return date_input.date()
    if isinstance(date_input, date):
        return date_input
    if isinstance(date_input, str) and date_input:
        try:
            return datetime.strptime(date_input[:10], "%Y-%m-%d").date()
        except Exception:
            pass
    return datetime.now(IST_TZ).date()


def is_edt(date_input=None) -> bool:
    """Returns True if `date_input` falls within US Eastern Daylight Time (EDT)."""
    d = _parse_date(date_input)
    edt_start, edt_end = get_dst_bounds(d.year)
    return edt_start <= d < edt_end


def get_us_tz_label(date_input=None) -> str:
    """Returns 'EDT' or 'EST' dynamically for the given date (defaults to today)."""
    return "EDT" if is_edt(date_input) else "EST"


def get_us_tz_obj(date_input=None) -> timezone:
    return EDT_TZ if is_edt(date_input) else EST_TZ


# ------------------------------------------------------------------
# Pre-computed Shift Conversion Tables (9-hour standard shifts)
# ------------------------------------------------------------------

SHIFT_TIMES_IST = {
    "4AM_1PM": {
        "start": "04:00",
        "end": "13:00",
        "hours": 9,
        "label": "4:00 AM - 1:00 PM IST",
        "short": "4AM-1PM IST",
        "description": "After Business Hours",
    },
    "1PM_10PM": {
        "start": "13:00",
        "end": "22:00",
        "hours": 9,
        "label": "1:00 PM - 10:00 PM IST",
        "short": "1PM-10PM IST",
        "description": "Production",
    },
    "7PM_4AM": {
        "start": "19:00",
        "end": "04:00",
        "hours": 9,
        "label": "7:00 PM - 4:00 AM IST",
        "short": "7PM-4AM IST",
        "description": "Business Hours",
    },
}

SHIFT_TIMES_EDT = {
    "4AM_1PM": {
        "start": "18:30",
        "end": "03:30",
        "hours": 9,
        "label": "6:30 PM - 3:30 AM EDT",
        "short": "6:30PM-3:30AM EDT",
        "date_offset": -1,
        "description": "After Business Hours (starts prev. evening EDT)",
    },
    "1PM_10PM": {
        "start": "03:30",
        "end": "12:30",
        "hours": 9,
        "label": "3:30 AM - 12:30 PM EDT",
        "short": "3:30AM-12:30PM EDT",
        "date_offset": 0,
        "description": "Production (early morning/midday EDT)",
    },
    "7PM_4AM": {
        "start": "09:30",
        "end": "18:30",
        "hours": 9,
        "label": "9:30 AM - 6:30 PM EDT",
        "short": "9:30AM-6:30PM EDT",
        "date_offset": 0,
        "description": "US Business Hours Overlap",
    },
}

SHIFT_TIMES_EST = {
    "4AM_1PM": {
        "start": "17:30",
        "end": "02:30",
        "hours": 9,
        "label": "5:30 PM - 2:30 AM EST",
        "short": "5:30PM-2:30AM EST",
        "date_offset": -1,
        "description": "After Business Hours (starts prev. evening EST)",
    },
    "1PM_10PM": {
        "start": "02:30",
        "end": "11:30",
        "hours": 9,
        "label": "2:30 AM - 11:30 AM EST",
        "short": "2:30AM-11:30AM EST",
        "date_offset": 0,
        "description": "Production (early morning EST)",
    },
    "7PM_4AM": {
        "start": "08:30",
        "end": "17:30",
        "hours": 9,
        "label": "8:30 AM - 5:30 PM EST",
        "short": "8:30AM-5:30PM EST",
        "date_offset": 0,
        "description": "US Business Hours Overlap",
    },
}


def get_shift_table(date_input=None) -> dict:
    """Returns SHIFT_TIMES_EDT or SHIFT_TIMES_EST based on the date."""
    return SHIFT_TIMES_EDT if is_edt(date_input) else SHIFT_TIMES_EST


def get_shift_conversion_summary(date_input=None) -> str:
    """Returns a formatted shift conversion table for the Gemini prompt."""
    us_label = get_us_tz_label(date_input)
    table = SHIFT_TIMES_EDT if us_label == "EDT" else SHIFT_TIMES_EST
    offset = "9h 30min" if us_label == "EDT" else "10h 30min"

    return "\n".join([
        f"IST is {offset} AHEAD of {us_label}. Standard shifts are 9 hours:",
        f"  [Shift A - After Business Hours] 4:00 AM - 1:00 PM IST  =  {table['4AM_1PM']['label']}  (starts PREVIOUS evening in {us_label})",
        f"  [Shift B - Production]           1:00 PM - 10:00 PM IST =  {table['1PM_10PM']['label']}",
        f"  [Shift C - Business Hours]       7:00 PM - 4:00 AM IST  =  {table['7PM_4AM']['label']}  (Primary US business-hours overlap)",
    ])


def detect_user_timezone(query: str) -> str:
    """Detects explicit timezone preference in query text; returns 'IST', 'EDT', 'EST', 'ET', or None."""
    q = query.lower()
    if any(kw in q for kw in ["ist", "india time", "indian time", "india standard"]):
        return "IST"
    if "edt" in q or "eastern daylight" in q:
        return "EDT"
    if "est" in q or "eastern standard" in q:
        return "EST"
    if any(kw in q for kw in ["eastern time", "us time", "american time", "et zone"]):
        return get_us_tz_label()
    return None


def get_current_clocks() -> dict:
    """Returns live IST & US Eastern clock strings plus the currently active shift metadata."""
    now_utc = datetime.now(timezone.utc)
    now_ist = now_utc.astimezone(IST_TZ)
    us_label = get_us_tz_label(now_ist.date())
    now_us = now_utc.astimezone(EDT_TZ if us_label == "EDT" else EST_TZ)
    us_table = SHIFT_TIMES_EDT if us_label == "EDT" else SHIFT_TIMES_EST

    minutes = now_ist.hour * 60 + now_ist.minute

    # Note: 19:00 - 22:00 IST has both Production (1PM-10PM) and Business Hours (7PM-4AM) active.
    # Primary active shift follows standard shift blocks, while also listing overlap if present.
    if 240 <= minutes < 780:  # 04:00 - 13:00 IST
        active_key = "4AM_1PM"
        next_key = "1PM_10PM"
        overlap_key = None
        roster_date = now_ist.date()
    elif 780 <= minutes < 1140:  # 13:00 - 19:00 IST
        active_key = "1PM_10PM"
        next_key = "7PM_4AM"
        overlap_key = None
        roster_date = now_ist.date()
    elif 1140 <= minutes < 1320:  # 19:00 - 22:00 IST (Overlap: Business Hours + Production)
        active_key = "7PM_4AM"
        next_key = "4AM_1PM"
        overlap_key = "1PM_10PM"
        roster_date = now_ist.date()
    elif minutes >= 1320:  # 22:00 - 23:59 IST
        active_key = "7PM_4AM"
        next_key = "4AM_1PM"
        overlap_key = None
        roster_date = now_ist.date()
    else:  # 00:00 - 03:59 IST (Continuation of yesterday's 7PM-4AM IST shift)
        active_key = "7PM_4AM"
        next_key = "4AM_1PM"
        overlap_key = None
        roster_date = now_ist.date() - timedelta(days=1)

    return {
        "ist_time": now_ist.strftime("%I:%M %p IST"),
        "ist_date": now_ist.strftime("%Y-%m-%d"),
        "ist_display": now_ist.strftime("%I:%M %p IST (%a, %b %d, %Y)"),
        "us_tz_label": us_label,
        "us_time": now_us.strftime(f"%I:%M %p {us_label}"),
        "us_date": now_us.strftime("%Y-%m-%d"),
        "us_display": now_us.strftime(f"%I:%M %p {us_label} (%a, %b %d, %Y)"),
        "roster_date": roster_date.strftime("%Y-%m-%d"),
        "active_shift_key": active_key,
        "active_shift_name": SHIFT_TIMES_IST[active_key]["description"],
        "active_shift_ist": SHIFT_TIMES_IST[active_key]["label"],
        "active_shift_us": us_table[active_key]["label"],
        "overlap_shift_key": overlap_key,
        "overlap_shift_name": SHIFT_TIMES_IST[overlap_key]["description"] if overlap_key else None,
        "next_shift_key": next_key,
        "next_shift_name": SHIFT_TIMES_IST[next_key]["description"],
        "next_shift_ist": SHIFT_TIMES_IST[next_key]["label"],
        "next_shift_us": us_table[next_key]["label"],
    }
