"""
holidays.py — FY2027 US Federal and Indian Public Holidays (Dec 1, 2026 - Nov 30, 2027).

Dynamically loads from roster_snapshot.json (synced from the Holidays_FY2027 Excel tab)
when available, falling back to the built-in FY2027 holiday calendar.
"""

import json
import os

# Built-in FY2027 fallback calendar (Dec 2026 - Nov 2027)
DEFAULT_FY2027_HOLIDAYS = [
    {"date": "2026-12-25", "name": "Christmas Day",                         "country": "Both",  "type": "Mandatory"},
    {"date": "2027-01-01", "name": "New Year's Day",                        "country": "US",    "type": "Mandatory"},
    {"date": "2027-01-18", "name": "Martin Luther King Jr. Day",            "country": "US",    "type": "Mandatory"},
    {"date": "2027-01-26", "name": "Republic Day",                          "country": "India", "type": "Mandatory"},
    {"date": "2027-02-15", "name": "Presidents' Day",                       "country": "US",    "type": "Mandatory"},
    {"date": "2027-03-22", "name": "Holi",                                  "country": "India", "type": "Mandatory"},
    {"date": "2027-03-26", "name": "Good Friday",                           "country": "India", "type": "Optional"},
    {"date": "2027-04-14", "name": "Dr. B.R. Ambedkar Jayanti",             "country": "India", "type": "Optional"},
    {"date": "2027-04-15", "name": "Ram Navami",                            "country": "India", "type": "Optional"},
    {"date": "2027-05-31", "name": "Memorial Day",                          "country": "US",    "type": "Mandatory"},
    {"date": "2027-06-19", "name": "Juneteenth National Independence Day",  "country": "US",    "type": "Mandatory"},
    {"date": "2027-07-04", "name": "Independence Day (US)",                 "country": "US",    "type": "Mandatory"},
    {"date": "2027-07-05", "name": "Independence Day (US Observed)",        "country": "US",    "type": "Mandatory"},
    {"date": "2027-08-15", "name": "Independence Day (India)",              "country": "India", "type": "Mandatory"},
    {"date": "2027-09-04", "name": "Ganesh Chaturthi",                      "country": "India", "type": "Optional"},
    {"date": "2027-09-06", "name": "Labor Day",                             "country": "US",    "type": "Mandatory"},
    {"date": "2027-10-02", "name": "Gandhi Jayanti",                        "country": "India", "type": "Mandatory"},
    {"date": "2027-10-10", "name": "Dussehra",                              "country": "India", "type": "Mandatory"},
    {"date": "2027-10-11", "name": "Columbus Day",                          "country": "US",    "type": "Mandatory"},
    {"date": "2027-10-29", "name": "Diwali",                                "country": "India", "type": "Mandatory"},
    {"date": "2027-11-11", "name": "Veterans Day",                          "country": "US",    "type": "Mandatory"},
    {"date": "2027-11-14", "name": "Guru Nanak Jayanti",                    "country": "India", "type": "Optional"},
    {"date": "2027-11-25", "name": "Thanksgiving Day",                      "country": "US",    "type": "Mandatory"},
]


def _load_holidays_list() -> list:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    snapshot_path = os.path.join(base_dir, "roster_snapshot.json")
    if os.path.exists(snapshot_path):
        try:
            with open(snapshot_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            hols = data.get("holidays", [])
            if hols:
                return sorted(hols, key=lambda x: x.get("date", ""))
        except Exception:
            pass
    return sorted(DEFAULT_FY2027_HOLIDAYS, key=lambda x: x["date"])


def get_all_holidays() -> list:
    """Returns all FY2027 holidays sorted chronologically."""
    return _load_holidays_list()


def get_holiday(date_str: str):
    """Returns holiday info dict for a YYYY-MM-DD date, or None."""
    matches = [h for h in _load_holidays_list() if h["date"] == date_str]
    if not matches:
        return None
    if len(matches) == 1:
        h = matches[0]
        country = "US & India" if h["country"] in ("Both", "US & India") else h["country"]
        return {
            "date": h["date"],
            "name": h["name"],
            "country": country,
            "type": h.get("type", "Mandatory"),
        }
    names = " / ".join(f"{m['name']} ({m['country']})" for m in matches)
    return {
        "date": date_str,
        "name": names,
        "country": "US & India",
        "type": "Mandatory",
    }


def is_holiday(date_str: str) -> bool:
    return get_holiday(date_str) is not None


def get_holidays_in_month(month_prefix: str) -> list:
    """Returns holidays whose date starts with YYYY-MM (e.g. '2027-08')."""
    return [h for h in _load_holidays_list() if h["date"].startswith(month_prefix)]


def get_holiday_date(name: str) -> list:
    """Looks up holidays by partial name (case-insensitive)."""
    name_low = name.lower()
    return [h for h in _load_holidays_list() if name_low in h["name"].lower()]


def build_holiday_prompt_context(dates: list) -> str:
    """Builds a formatted holiday block for the Gemini prompt."""
    lines = []
    for d in sorted(set(dates)):
        h = get_holiday(d)
        if h:
            lines.append(f"  - {d}: {h['name']} ({h['country']} - {h.get('type', 'Mandatory')})")
    if not lines:
        return "  None of the retrieved dates fall on a public holiday."
    return "\n".join(lines)
