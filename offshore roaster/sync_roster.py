"""
sync_roster.py — FY2027 Excel -> SQL Server + JSON Snapshot Synchronizer.

Reads all 4 structured tabs from CCL_Offshore_Roster_FY2027.xlsx:
  1. Schedule         -> [Roster_FY2027]
  2. Leave_Tracker    -> [Leave_Tracker_FY2027]
  3. Team_Config      -> [Team_Config_FY2027]
  4. Holidays_FY2027  -> [Holidays_FY2027]

Also:
  - Safely archives legacy [CCL Offshore Team Shift Roaster] -> [Roster_Archive_FY2026] once.
  - Validates roster rows (duplicates, uncovered shifts, leave/shift conflicts).
  - Exports roster_snapshot.json in the project root for fast analytics & cloud deployments.
"""

import datetime
import json
import os
import re
import subprocess
import sys
import openpyxl


FY_START = datetime.date(2026, 12, 1)


def sql_escape(val):
    if val is None:
        return "NULL"
    if isinstance(val, (datetime.datetime, datetime.date)):
        return f"'{val.strftime('%Y-%m-%d')}'"
    if isinstance(val, (int, float)):
        return str(val)
    s = str(val).strip()
    if not s or s.lower() == "none":
        return "NULL"
    return f"N'{s.replace(chr(39), chr(39) * 2)}'"


def clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() == "none" else s


def to_date_str(val) -> str:
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        s = val.strip()
        if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
            return s
    return ""


def compute_fy_week(date_str: str) -> str:
    try:
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
        days_diff = (dt - FY_START).days
        if days_diff < 0:
            return "Pre-FY2027"
        return f"Week {(days_diff // 7) + 1}"
    except Exception:
        return "Unknown"


def find_excel_file(base_dir: str, explicit_path: str = None) -> str:
    if explicit_path and os.path.exists(explicit_path):
        return explicit_path

    preferred_name = "CCL_Offshore_Roster_FY2027.xlsx"
    candidates = [
        os.path.join(base_dir, preferred_name),
        os.path.join(os.path.dirname(base_dir), preferred_name),
    ]
    for path in candidates:
        if os.path.exists(path):
            return path

    # Fallback to any non-temp .xlsx in base_dir
    for fname in sorted(os.listdir(base_dir)):
        if fname.endswith(".xlsx") and not fname.startswith("~$"):
            return os.path.join(base_dir, fname)

    raise FileNotFoundError(
        f"Could not locate {preferred_name} in '{base_dir}' or parent directory. "
        "Run 'python generate_fy2027_template.py' first."
    )


def parse_workbook(excel_path: str) -> dict:
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    warnings = []

    # ----------------------------------------------------------
    # 1. Schedule tab
    # ----------------------------------------------------------
    ws_sched = wb["Schedule"] if "Schedule" in wb.sheetnames else wb.active
    schedule_rows = []
    dates_seen = set()

    for r_idx in range(2, ws_sched.max_row + 1):
        row = [cell.value for cell in ws_sched[r_idx]]
        if not row or row[0] is None:
            continue
        date_str = to_date_str(row[0])
        if not date_str:
            continue
        if date_str in dates_seen:
            warnings.append(f"[Schedule row {r_idx}] Duplicate date skipped: {date_str}")
            continue
        dates_seen.add(date_str)

        # Detect 11-column (with Offshore_Lead) vs legacy 10-column Schedule layout
        headers_row1 = [clean_str(c.value).lower() for c in ws_sched[1]]
        has_lead_col = any("lead" in h for h in headers_row1)

        if has_lead_col:
            row = row + [None] * max(0, 11 - len(row))
            dt_obj = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
            day_name = clean_str(row[1]) or dt_obj.strftime("%A")
            fy_week = clean_str(row[2]) or compute_fy_week(date_str)
            shift_4am = clean_str(row[3])
            shift_1pm = clean_str(row[4])
            shift_7pm = clean_str(row[5])
            week_off = clean_str(row[6])
            offshore_lead = clean_str(row[7])
            on_leave = clean_str(row[8])
            holiday = clean_str(row[9])
            comments = clean_str(row[10])
        else:
            row = row + [None] * max(0, 10 - len(row))
            dt_obj = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
            day_name = clean_str(row[1]) or dt_obj.strftime("%A")
            fy_week = clean_str(row[2]) or compute_fy_week(date_str)
            shift_4am = clean_str(row[3])
            shift_1pm = clean_str(row[4])
            shift_7pm = clean_str(row[5])
            week_off = clean_str(row[6])
            offshore_lead = ""
            on_leave = clean_str(row[7])
            holiday = clean_str(row[8])
            comments = clean_str(row[9])

        # Validation checks
        if not shift_4am:
            warnings.append(f"[{date_str}] Uncovered shift: 4AM-1PM IST has no assignee")
        if not shift_1pm:
            warnings.append(f"[{date_str}] Uncovered shift: 1PM-10PM IST has no assignee")
        if not shift_7pm:
            warnings.append(f"[{date_str}] Uncovered shift: 7PM-4AM IST has no assignee")

        schedule_rows.append({
            "date": date_str,
            "day": day_name,
            "fy_week": fy_week,
            "shift_4am_1pm": shift_4am,
            "shift_1pm_10pm": shift_1pm,
            "shift_7pm_4am": shift_7pm,
            "week_off": week_off,
            "offshore_lead": offshore_lead,
            "on_leave": on_leave,
            "holiday": holiday,
            "comments": comments,
        })

    # ----------------------------------------------------------
    # 2. Leave_Tracker tab
    # ----------------------------------------------------------
    leave_rows = []
    if "Leave_Tracker" in wb.sheetnames:
        ws_leave = wb["Leave_Tracker"]
        for r_idx in range(2, ws_leave.max_row + 1):
            row = [cell.value for cell in ws_leave[r_idx]]
            if not row or (row[0] is None and row[1] is None):
                continue
            date_str = to_date_str(row[0])
            emp = clean_str(row[1])
            if not date_str or not emp:
                continue
            row = row + [None] * max(0, 6 - len(row))
            leave_type = clean_str(row[2]) or "PL"
            try:
                days = float(row[3]) if row[3] is not None else 1.0
            except (TypeError, ValueError):
                days = 1.0
            status = clean_str(row[4]) or "Approved"
            notes = clean_str(row[5])
            leave_rows.append({
                "date": date_str,
                "employee": emp,
                "type": leave_type,
                "days": days,
                "status": status,
                "notes": notes,
            })

    # ----------------------------------------------------------
    # 3. Team_Config tab
    # ----------------------------------------------------------
    team_rows = []
    if "Team_Config" in wb.sheetnames:
        ws_team = wb["Team_Config"]
        for r_idx in range(2, ws_team.max_row + 1):
            row = [cell.value for cell in ws_team[r_idx]]
            if not row or not row[0]:
                continue
            row = row + [None] * max(0, 8 - len(row))
            emp = clean_str(row[0])
            if not emp:
                continue
            team_rows.append({
                "employee": emp,
                "role": clean_str(row[1]) or "Offshore Engineer",
                "regular_shift": clean_str(row[2]),
                "regular_week_off": clean_str(row[3]),
                "std_shift_hours": float(row[4]) if row[4] is not None else 9.0,
                "annual_pl_quota": float(row[5]) if row[5] is not None else 18.0,
                "compoff_opening_bal": float(row[6]) if row[6] is not None else 0.0,
                "active": clean_str(row[7]).lower() != "no",
            })

    # ----------------------------------------------------------
    # 4. Holidays_FY2027 tab
    # ----------------------------------------------------------
    holiday_rows = []
    if "Holidays_FY2027" in wb.sheetnames:
        ws_hol = wb["Holidays_FY2027"]
        for r_idx in range(2, ws_hol.max_row + 1):
            row = [cell.value for cell in ws_hol[r_idx]]
            if not row or not row[0]:
                continue
            date_str = to_date_str(row[0])
            if not date_str:
                continue
            row = row + [None] * max(0, 4 - len(row))
            holiday_rows.append({
                "date": date_str,
                "name": clean_str(row[1]),
                "country": clean_str(row[2]) or "US",
                "type": clean_str(row[3]) or "Mandatory",
            })

    # Cross-check: employee scheduled on shift while marked On_Leave
    emp_names = [t["employee"] for t in team_rows]
    for s in schedule_rows:
        if not s["on_leave"]:
            continue
        shifts_combined = f"{s['shift_4am_1pm']} {s['shift_1pm_10pm']} {s['shift_7pm_4am']}".lower()
        leave_low = s["on_leave"].lower()
        for emp in emp_names:
            if re.search(r"\b" + re.escape(emp.lower()) + r"\b", leave_low) and re.search(
                r"\b" + re.escape(emp.lower()) + r"\b", shifts_combined
            ):
                warnings.append(f"[{s['date']}] Conflict: {emp} appears in both a shift column and On_Leave")

    return {
        "fiscal_year": "FY2027",
        "fy_start": "2026-12-01",
        "fy_end": "2027-11-30",
        "standard_shift_hours": 9,
        "synced_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source_file": os.path.basename(excel_path),
        "schedule": schedule_rows,
        "leave_tracker": leave_rows,
        "team_config": team_rows,
        "holidays": holiday_rows,
        "validation_warnings": warnings,
    }


def build_sql_script(data: dict) -> str:
    lines = [
        "USE OffshoreShiftRosterDB;",
        "GO\n",
        "-- Archive legacy FY2026 table once if present and not yet archived",
        "IF OBJECT_ID('CCL Offshore Team Shift Roaster', 'U') IS NOT NULL AND OBJECT_ID('Roster_Archive_FY2026', 'U') IS NULL",
        "BEGIN",
        "    SELECT * INTO [Roster_Archive_FY2026] FROM [CCL Offshore Team Shift Roaster];",
        "END",
        "GO\n",
        "-- 1. Roster_FY2027",
        "IF OBJECT_ID('Roster_FY2027', 'U') IS NOT NULL DROP TABLE [Roster_FY2027];",
        "GO",
        "CREATE TABLE [Roster_FY2027] (",
        "    [Date] DATE PRIMARY KEY,",
        "    [Day] VARCHAR(20) NOT NULL,",
        "    [FY_Week] VARCHAR(20) NOT NULL,",
        "    [Shift_4AM_1PM] NVARCHAR(300) NULL,",
        "    [Shift_1PM_10PM] NVARCHAR(300) NULL,",
        "    [Shift_7PM_4AM] NVARCHAR(300) NULL,",
        "    [Week_Off] NVARCHAR(300) NULL,",
        "    [Offshore_Lead] NVARCHAR(300) NULL,",
        "    [On_Leave] NVARCHAR(300) NULL,",
        "    [Holiday] NVARCHAR(200) NULL,",
        "    [Comments] NVARCHAR(1000) NULL",
        ");",
        "GO\n",
    ]

    for row in data["schedule"]:
        lines.append(
            "INSERT INTO [Roster_FY2027] "
            "([Date], [Day], [FY_Week], [Shift_4AM_1PM], [Shift_1PM_10PM], [Shift_7PM_4AM], [Week_Off], [Offshore_Lead], [On_Leave], [Holiday], [Comments]) VALUES ("
            f"{sql_escape(row['date'])}, {sql_escape(row['day'])}, {sql_escape(row['fy_week'])}, "
            f"{sql_escape(row['shift_4am_1pm'])}, {sql_escape(row['shift_1pm_10pm'])}, {sql_escape(row['shift_7pm_4am'])}, "
            f"{sql_escape(row['week_off'])}, {sql_escape(row.get('offshore_lead', ''))}, {sql_escape(row['on_leave'])}, {sql_escape(row['holiday'])}, {sql_escape(row['comments'])});"
        )

    lines.extend([
        "GO\n",
        "-- 2. Leave_Tracker_FY2027",
        "IF OBJECT_ID('Leave_Tracker_FY2027', 'U') IS NOT NULL DROP TABLE [Leave_Tracker_FY2027];",
        "GO",
        "CREATE TABLE [Leave_Tracker_FY2027] (",
        "    [Id] INT IDENTITY(1,1) PRIMARY KEY,",
        "    [Date] DATE NOT NULL,",
        "    [Employee] NVARCHAR(100) NOT NULL,",
        "    [Type] NVARCHAR(50) NOT NULL,",
        "    [Days] DECIMAL(4,1) NOT NULL,",
        "    [Status] NVARCHAR(30) NOT NULL,",
        "    [Notes] NVARCHAR(500) NULL",
        ");",
        "GO\n",
    ])

    for row in data["leave_tracker"]:
        lines.append(
            "INSERT INTO [Leave_Tracker_FY2027] ([Date], [Employee], [Type], [Days], [Status], [Notes]) VALUES ("
            f"{sql_escape(row['date'])}, {sql_escape(row['employee'])}, {sql_escape(row['type'])}, "
            f"{row['days']}, {sql_escape(row['status'])}, {sql_escape(row['notes'])});"
        )

    lines.extend([
        "GO\n",
        "-- 3. Team_Config_FY2027",
        "IF OBJECT_ID('Team_Config_FY2027', 'U') IS NOT NULL DROP TABLE [Team_Config_FY2027];",
        "GO",
        "CREATE TABLE [Team_Config_FY2027] (",
        "    [Employee] NVARCHAR(100) PRIMARY KEY,",
        "    [Role] NVARCHAR(100) NULL,",
        "    [Regular_Shift] NVARCHAR(200) NULL,",
        "    [Regular_Week_Off] NVARCHAR(200) NULL,",
        "    [Std_Shift_Hours] DECIMAL(4,1) NOT NULL,",
        "    [Annual_PL_Quota] DECIMAL(5,1) NOT NULL,",
        "    [CompOff_Opening_Bal] DECIMAL(5,1) NOT NULL,",
        "    [Active] BIT NOT NULL",
        ");",
        "GO\n",
    ])

    for row in data["team_config"]:
        active_bit = 1 if row["active"] else 0
        lines.append(
            "INSERT INTO [Team_Config_FY2027] "
            "([Employee], [Role], [Regular_Shift], [Regular_Week_Off], [Std_Shift_Hours], [Annual_PL_Quota], [CompOff_Opening_Bal], [Active]) VALUES ("
            f"{sql_escape(row['employee'])}, {sql_escape(row['role'])}, {sql_escape(row['regular_shift'])}, "
            f"{sql_escape(row['regular_week_off'])}, {row['std_shift_hours']}, {row['annual_pl_quota']}, "
            f"{row['compoff_opening_bal']}, {active_bit});"
        )

    lines.extend([
        "GO\n",
        "-- 4. Holidays_FY2027",
        "IF OBJECT_ID('Holidays_FY2027', 'U') IS NOT NULL DROP TABLE [Holidays_FY2027];",
        "GO",
        "CREATE TABLE [Holidays_FY2027] (",
        "    [Date] DATE NOT NULL,",
        "    [Holiday_Name] NVARCHAR(200) NOT NULL,",
        "    [Region] NVARCHAR(20) NOT NULL,",
        "    [Type] NVARCHAR(30) NOT NULL",
        ");",
        "GO\n",
    ])

    for row in data["holidays"]:
        lines.append(
            "INSERT INTO [Holidays_FY2027] ([Date], [Holiday_Name], [Region], [Type]) VALUES ("
            f"{sql_escape(row['date'])}, {sql_escape(row['name'])}, {sql_escape(row['country'])}, {sql_escape(row['type'])});"
        )

    lines.append("GO")
    return "\n".join(lines)


def main(run_sqlcmd: bool = True, explicit_excel: str = None):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    project_root = os.path.dirname(script_dir) if os.path.basename(script_dir).lower() == "offshore roaster" else script_dir

    excel_path = find_excel_file(script_dir, explicit_excel)
    print(f"Loading FY2027 Excel workbook: {excel_path}")

    data = parse_workbook(excel_path)
    print(
        f"Parsed {len(data['schedule'])} schedule days, "
        f"{len(data['leave_tracker'])} leave entries, "
        f"{len(data['team_config'])} team members, "
        f"{len(data['holidays'])} holidays."
    )

    if not data["schedule"]:
        print(
            "[ABORT] Parsed 0 schedule rows from Excel! "
            "Skipping SQL Server & snapshot overwrite to protect existing data."
        )
        return

    if data["validation_warnings"]:
        print(f"[VALIDATION] {len(data['validation_warnings'])} warning(s) found:")
        for w in data["validation_warnings"][:15]:
            print(f"  - {w}")

    # 1. Write JSON snapshot to project root (used by analytics.py & cloud deployments)
    snapshot_path = os.path.join(project_root, "roster_snapshot.json")
    with open(snapshot_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    print(f"Snapshot written to: {snapshot_path}")

    # 2. Write SQL script
    sql_path = os.path.join(script_dir, "insert_roster_fy2027.sql")
    sql_content = build_sql_script(data)
    with open(sql_path, "w", encoding="utf-8") as f:
        f.write(sql_content)
    print(f"SQL script written to: {sql_path}")

    # 3. Execute against local SQL Server Express
    if run_sqlcmd:
        print("Executing sqlcmd against .\\SQLEXPRESS (OffshoreShiftRosterDB)...")
        try:
            result = subprocess.run(
                ["sqlcmd", "-S", ".\\SQLEXPRESS", "-E", "-C", "-i", sql_path],
                capture_output=True,
                text=True,
                check=True,
            )
            print("SQL Server synchronization completed successfully!")
            if result.stderr.strip():
                print(result.stderr.strip())
        except FileNotFoundError:
            print("[WARNING] sqlcmd not found on PATH. JSON snapshot and SQL file were still updated.")
        except subprocess.CalledProcessError as e:
            print("[ERROR] SQL Server sync failed:")
            print(e.stderr or e.stdout)


if __name__ == "__main__":
    arg_excel = sys.argv[1] if len(sys.argv) > 1 else None
    main(run_sqlcmd=True, explicit_excel=arg_excel)
