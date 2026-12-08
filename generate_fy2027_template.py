"""
generate_fy2027_template.py — Generates the FY2027 CCL Offshore Roster Excel Workbook.

Fiscal Year 2027: December 1, 2026 -> November 30, 2027 (Week 1 starts Dec 1, 2026)
Team (6 members): Akhil, Gopi, Nagesh, Rohit, Siva, Suraj
Standard Shift: 9 hours
Leave Types: PL, CompOff (CompOff Earned / CompOff Used)

Tabs created:
  1. Schedule         - Daily shift roster (365 days, Dec 1 2026 - Nov 30 2027)
  2. Leave_Tracker    - Structured PL & CompOff ledger with dropdowns
  3. Team_Config      - Single source of truth for team, shifts, and quotas
  4. Holidays_FY2027  - US Federal & Indian Public Holidays for FY2027
  5. Summary          - Live Excel formula dashboard for PL & CompOff balances
"""

import os
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

FY_START = date(2026, 12, 1)
FY_END = date(2027, 11, 30)

# FY2027 US Federal & Indian Public Holidays (Dec 2026 - Nov 2027)
FY2027_HOLIDAYS = [
    (date(2026, 12, 25), "Christmas Day", "Both", "Mandatory"),
    (date(2027, 1, 1),   "New Year's Day", "US", "Mandatory"),
    (date(2027, 1, 18),  "Martin Luther King Jr. Day", "US", "Mandatory"),
    (date(2027, 1, 26),  "Republic Day", "India", "Mandatory"),
    (date(2027, 2, 15),  "Presidents' Day", "US", "Mandatory"),
    (date(2027, 3, 22),  "Holi", "India", "Mandatory"),
    (date(2027, 3, 26),  "Good Friday", "India", "Optional"),
    (date(2027, 4, 14),  "Dr. B.R. Ambedkar Jayanti", "India", "Optional"),
    (date(2027, 4, 15),  "Ram Navami", "India", "Optional"),
    (date(2027, 5, 31),  "Memorial Day", "US", "Mandatory"),
    (date(2027, 6, 19),  "Juneteenth National Independence Day", "US", "Mandatory"),
    (date(2027, 7, 4),   "Independence Day (US)", "US", "Mandatory"),
    (date(2027, 7, 5),   "Independence Day (US Observed)", "US", "Mandatory"),
    (date(2027, 8, 15),  "Independence Day (India)", "India", "Mandatory"),
    (date(2027, 9, 4),   "Ganesh Chaturthi", "India", "Optional"),
    (date(2027, 9, 6),   "Labor Day", "US", "Mandatory"),
    (date(2027, 10, 2),  "Gandhi Jayanti", "India", "Mandatory"),
    (date(2027, 10, 10), "Dussehra", "India", "Mandatory"),
    (date(2027, 10, 11), "Columbus Day", "US", "Mandatory"),
    (date(2027, 10, 29), "Diwali", "India", "Mandatory"),
    (date(2027, 11, 11), "Veterans Day", "US", "Mandatory"),
    (date(2027, 11, 14), "Guru Nanak Jayanti", "India", "Optional"),
    (date(2027, 11, 25), "Thanksgiving Day", "US", "Mandatory"),
]

TEAM_CONFIG = [
    # Employee, Role, Regular_Shift, Regular_Week_Off, Std_Shift_Hours, Annual_PL_Quota, CompOff_Opening_Bal, Active
    ("Akhil",  "Offshore Engineer", "Rotating (4AM-1PM / 1PM-10PM / 7PM-4AM IST)", "Mon & Tue / Wed & Thu (Quarterly)", 9, 18, 0, "Yes"),
    ("Gopi",   "Offshore Engineer", "4:00 AM - 1:00 PM IST (Wed 3PM-12AM IST)",    "Thu & Fri",                         9, 18, 0, "Yes"),
    ("Nagesh", "Offshore Engineer", "Rotating (4AM-1PM / 1PM-10PM / 7PM-4AM IST)", "Wed & Thu / Mon & Tue (Quarterly)", 9, 18, 0, "Yes"),
    ("Rohit",  "Offshore Lead",     "7:00 PM - 4:00 AM IST",                       "Sat & Sun",                         9, 18, 0, "Yes"),
    ("Siva",   "Offshore Engineer", "1:00 PM - 10:00 PM IST",                      "Sat & Sun",                         9, 18, 0, "Yes"),
    ("Suraj",  "Offshore Engineer", "7:00 PM - 4:00 AM IST",                       "Sat & Sun",                         9, 18, 0, "Yes"),
]


def get_baseline_shifts(current_date: date):
    """
    Generates the team's baseline daily shift assignments following the established
    FY2026 pattern (quarterly swap between Akhil & Nagesh).
    Users can edit any cell directly in Excel after generation.
    """
    dow = current_date.weekday()  # 0=Mon .. 6=Sun
    # Quarter index within FY2027 (Q1: Dec-Feb, Q2: Mar-May, Q3: Jun-Aug, Q4: Sep-Nov)
    months_since_start = (current_date.year - FY_START.year) * 12 + (current_date.month - FY_START.month)
    quarter_idx = months_since_start // 3
    swap_rotators = (quarter_idx % 2 == 1)

    rot_a = "Nagesh" if swap_rotators else "Akhil"  # Off Mon/Tue, Wed-Fri 4AM, Sat/Sun 1PM
    rot_b = "Akhil" if swap_rotators else "Nagesh"  # Off Wed/Thu, Mon/Tue/Fri/Sat/Sun 7PM

    if dow in (0, 1):  # Monday, Tuesday
        s_4am = "Gopi"
        s_1pm = "Siva"
        s_7pm = f"Suraj / Rohit / {rot_b}"
        week_off = rot_a
    elif dow == 2:  # Wednesday
        s_4am = rot_a
        s_1pm = "Siva / Gopi (3PM-12AM)"
        s_7pm = "Suraj / Rohit"
        week_off = rot_b
    elif dow == 3:  # Thursday
        s_4am = rot_a
        s_1pm = "Siva"
        s_7pm = "Suraj / Rohit"
        week_off = f"{rot_b} / Gopi"
    elif dow == 4:  # Friday
        s_4am = rot_a
        s_1pm = "Siva"
        s_7pm = f"Suraj / Rohit / {rot_b}"
        week_off = "Gopi"
    else:  # Saturday, Sunday
        s_4am = "Gopi"
        s_1pm = rot_a
        s_7pm = rot_b
        week_off = "Rohit / Suraj / Siva"

    return s_4am, s_1pm, s_7pm, week_off


def build_baseline_data() -> dict:
    """Builds the full FY2027 structured roster dict in memory (Dec 1, 2026 - Nov 30, 2027)."""
    holiday_map = {h_date: f"{h_name} ({h_region})" for h_date, h_name, h_region, _ in FY2027_HOLIDAYS}
    schedule_rows = []
    curr = FY_START
    while curr <= FY_END:
        days_diff = (curr - FY_START).days
        fy_week = f"Week {(days_diff // 7) + 1}"
        s_4am, s_1pm, s_7pm, week_off = get_baseline_shifts(curr)
        schedule_rows.append({
            "date": curr.strftime("%Y-%m-%d"),
            "day": curr.strftime("%A"),
            "fy_week": fy_week,
            "shift_4am_1pm": s_4am,
            "shift_1pm_10pm": s_1pm,
            "shift_7pm_4am": s_7pm,
            "week_off": week_off,
            "on_leave": "",
            "holiday": holiday_map.get(curr, ""),
            "comments": "",
        })
        curr += timedelta(days=1)

    team_rows = [
        {
            "employee": emp,
            "role": role,
            "regular_shift": reg_shift,
            "regular_week_off": reg_off,
            "std_shift_hours": float(hrs),
            "annual_pl_quota": float(pl),
            "compoff_opening_bal": float(co),
            "active": active.lower() != "no",
        }
        for emp, role, reg_shift, reg_off, hrs, pl, co, active in TEAM_CONFIG
    ]

    holiday_rows = [
        {
            "date": h_date.strftime("%Y-%m-%d"),
            "name": h_name,
            "country": h_region,
            "type": h_type,
        }
        for h_date, h_name, h_region, h_type in FY2027_HOLIDAYS
    ]

    return {
        "fiscal_year": "FY2027",
        "fy_start": FY_START.strftime("%Y-%m-%d"),
        "fy_end": FY_END.strftime("%Y-%m-%d"),
        "standard_shift_hours": 9,
        "synced_at": None,
        "source_file": "baseline_fy2027_template",
        "schedule": schedule_rows,
        "leave_tracker": [],
        "team_config": team_rows,
        "holidays": holiday_rows,
        "validation_warnings": [],
    }


def style_sheet_header(ws, headers, fill_hex="1E293B"):
    header_fill = PatternFill("solid", fgColor=fill_hex)
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="medium", color="0F172A"),
    )
    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.freeze_panes = "A2"


def generate_workbook(output_path: str):
    wb = openpyxl.Workbook()

    # Common styles
    body_font = Font(name="Calibri", size=10, color="0F172A")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    weekend_fill = PatternFill("solid", fgColor="FEF9C3")   # Soft yellow
    holiday_fill = PatternFill("solid", fgColor="FCE7F3")   # Soft rose
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")     # Soft slate
    thin_border = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )

    holiday_map = {}
    for h_date, h_name, h_region, _ in FY2027_HOLIDAYS:
        holiday_map[h_date] = f"{h_name} ({h_region})"

    # ==========================================================
    # TAB 1: Schedule
    # ==========================================================
    ws_sched = wb.active
    ws_sched.title = "Schedule"
    sched_headers = [
        "Date",
        "Day",
        "FY_Week",
        "Shift_4AM_1PM",
        "Shift_1PM_10PM",
        "Shift_7PM_4AM",
        "Week_Off",
        "On_Leave",
        "Holiday",
        "Comments",
    ]
    style_sheet_header(ws_sched, sched_headers, fill_hex="1E3A8A")

    curr = FY_START
    row_num = 2
    while curr <= FY_END:
        days_diff = (curr - FY_START).days
        fy_week = f"Week {(days_diff // 7) + 1}"
        day_name = curr.strftime("%A")
        s_4am, s_1pm, s_7pm, week_off = get_baseline_shifts(curr)
        holiday_str = holiday_map.get(curr, "")

        ws_sched.append([
            curr,
            day_name,
            fy_week,
            s_4am,
            s_1pm,
            s_7pm,
            week_off,
            "",
            holiday_str,
            "",
        ])

        is_weekend = curr.weekday() in (5, 6)
        is_holiday = bool(holiday_str)

        for c in range(1, len(sched_headers) + 1):
            cell = ws_sched.cell(row=row_num, column=c)
            cell.font = bold_font if c in (1, 3) else body_font
            cell.border = thin_border
            if c == 1:
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c in (2, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            if is_holiday:
                cell.fill = holiday_fill
            elif is_weekend:
                cell.fill = weekend_fill
            elif row_num % 2 == 1:
                cell.fill = zebra_fill

        ws_sched.row_dimensions[row_num].height = 20
        curr += timedelta(days=1)
        row_num += 1

    sched_widths = [13, 12, 11, 22, 26, 26, 22, 22, 30, 34]
    for idx, width in enumerate(sched_widths, 1):
        ws_sched.column_dimensions[get_column_letter(idx)].width = width
    ws_sched.auto_filter.ref = f"A1:J{row_num - 1}"

    # ==========================================================
    # TAB 2: Leave_Tracker
    # ==========================================================
    ws_leave = wb.create_sheet(title="Leave_Tracker")
    leave_headers = ["Date", "Employee", "Type", "Days", "Status", "Notes"]
    style_sheet_header(ws_leave, leave_headers, fill_hex="0F766E")

    # Add 200 styled blank data-entry rows with dropdown validations
    for r in range(2, 202):
        ws_leave.row_dimensions[r].height = 20
        for c in range(1, 7):
            cell = ws_leave.cell(row=r, column=c)
            cell.font = body_font
            cell.border = thin_border
            if c == 1:
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c in (3, 4, 5):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    dv_emp = DataValidation(type="list", formula1="=Team_Config!$A$2:$A$7", allow_blank=True)
    dv_type = DataValidation(type="list", formula1='"PL,CompOff Earned,CompOff Used"', allow_blank=True)
    dv_days = DataValidation(type="list", formula1='"1,0.5"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"Approved,Planned,Cancelled"', allow_blank=True)

    ws_leave.add_data_validation(dv_emp)
    ws_leave.add_data_validation(dv_type)
    ws_leave.add_data_validation(dv_days)
    ws_leave.add_data_validation(dv_status)

    dv_emp.add("B2:B201")
    dv_type.add("C2:C201")
    dv_days.add("D2:D201")
    dv_status.add("E2:E201")

    leave_widths = [14, 16, 18, 10, 14, 40]
    for idx, width in enumerate(leave_widths, 1):
        ws_leave.column_dimensions[get_column_letter(idx)].width = width
    ws_leave.auto_filter.ref = "A1:F201"

    # ==========================================================
    # TAB 3: Team_Config
    # ==========================================================
    ws_team = wb.create_sheet(title="Team_Config")
    team_headers = [
        "Employee",
        "Role",
        "Regular_Shift",
        "Regular_Week_Off",
        "Std_Shift_Hours",
        "Annual_PL_Quota",
        "CompOff_Opening_Bal",
        "Active",
    ]
    style_sheet_header(ws_team, team_headers, fill_hex="312E81")

    for r_idx, member in enumerate(TEAM_CONFIG, start=2):
        ws_team.append(list(member))
        ws_team.row_dimensions[r_idx].height = 22
        for c in range(1, len(team_headers) + 1):
            cell = ws_team.cell(row=r_idx, column=c)
            cell.font = bold_font if c == 1 else body_font
            cell.border = thin_border
            if c in (5, 6, 7, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if r_idx % 2 == 1:
                cell.fill = zebra_fill

    team_widths = [15, 20, 44, 34, 16, 17, 21, 10]
    for idx, width in enumerate(team_widths, 1):
        ws_team.column_dimensions[get_column_letter(idx)].width = width

    # ==========================================================
    # TAB 4: Holidays_FY2027
    # ==========================================================
    ws_hol = wb.create_sheet(title="Holidays_FY2027")
    hol_headers = ["Date", "Holiday_Name", "Region", "Type"]
    style_sheet_header(ws_hol, hol_headers, fill_hex="9D174D")

    for r_idx, (h_date, h_name, h_region, h_type) in enumerate(FY2027_HOLIDAYS, start=2):
        ws_hol.append([h_date, h_name, h_region, h_type])
        ws_hol.row_dimensions[r_idx].height = 20
        for c in range(1, 5):
            cell = ws_hol.cell(row=r_idx, column=c)
            cell.font = bold_font if c == 1 else body_font
            cell.border = thin_border
            if c == 1:
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c in (3, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if r_idx % 2 == 1:
                cell.fill = zebra_fill

    dv_region = DataValidation(type="list", formula1='"US,India,Both"', allow_blank=True)
    dv_htype = DataValidation(type="list", formula1='"Mandatory,Optional"', allow_blank=True)
    ws_hol.add_data_validation(dv_region)
    ws_hol.add_data_validation(dv_htype)
    dv_region.add("C2:C100")
    dv_htype.add("D2:D100")

    hol_widths = [14, 38, 12, 14]
    for idx, width in enumerate(hol_widths, 1):
        ws_hol.column_dimensions[get_column_letter(idx)].width = width

    # ==========================================================
    # TAB 5: Summary (Live Excel Formula Dashboard)
    # ==========================================================
    ws_sum = wb.create_sheet(title="Summary")
    sum_headers = [
        "Employee",
        "Std_Hours/Shift",
        "PL_Quota",
        "PL_Used",
        "PL_Remaining",
        "CompOff_Opening",
        "CompOff_Earned",
        "CompOff_Used",
        "CompOff_Balance",
    ]
    style_sheet_header(ws_sum, sum_headers, fill_hex="0F172A")

    for idx in range(len(TEAM_CONFIG)):
        r = idx + 2
        ws_sum.append([
            f"=Team_Config!A{r}",
            f"=Team_Config!E{r}",
            f"=Team_Config!F{r}",
            f'=SUMIFS(Leave_Tracker!$D$2:$D$201, Leave_Tracker!$B$2:$B$201, A{r}, Leave_Tracker!$C$2:$C$201, "PL", Leave_Tracker!$E$2:$E$201, "<>Cancelled")',
            f"=C{r}-D{r}",
            f"=Team_Config!G{r}",
            f'=SUMIFS(Leave_Tracker!$D$2:$D$201, Leave_Tracker!$B$2:$B$201, A{r}, Leave_Tracker!$C$2:$C$201, "CompOff Earned", Leave_Tracker!$E$2:$E$201, "<>Cancelled")',
            f'=SUMIFS(Leave_Tracker!$D$2:$D$201, Leave_Tracker!$B$2:$B$201, A{r}, Leave_Tracker!$C$2:$C$201, "CompOff Used", Leave_Tracker!$E$2:$E$201, "<>Cancelled")',
            f"=F{r}+G{r}-H{r}",
        ])
        ws_sum.row_dimensions[r].height = 22
        for c in range(1, len(sum_headers) + 1):
            cell = ws_sum.cell(row=r, column=c)
            cell.font = bold_font if c in (1, 5, 9) else body_font
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
            if r % 2 == 1:
                cell.fill = zebra_fill

    sum_widths = [15, 16, 12, 12, 14, 17, 16, 15, 17]
    for idx, width in enumerate(sum_widths, 1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = width

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"[SUCCESS] Generated FY2027 Excel workbook: {output_path}")
    print(f"          Date range: {FY_START} to {FY_END} ({row_num - 2} daily rows)")
    print(f"          Team members: {len(TEAM_CONFIG)} | Holidays: {len(FY2027_HOLIDAYS)}")


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    out_file = os.path.join(base_dir, "offshore roaster", "CCL_Offshore_Roster_FY2027.xlsx")
    try:
        generate_workbook(out_file)
    except PermissionError:
        alt_file = os.path.join(base_dir, "offshore roaster", "CCL_Offshore_Roster_FY2027_Template.xlsx")
        print(f"[NOTICE] '{out_file}' is open in Excel or locked. Saving template to '{alt_file}' instead...")
        generate_workbook(alt_file)
