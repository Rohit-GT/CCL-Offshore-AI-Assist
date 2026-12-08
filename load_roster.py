"""
load_roster.py — Convenience wrapper to parse CCL_Offshore_Roster_FY2027.xlsx
and generate insert_roster_fy2027.sql + roster_snapshot.json without requiring sqlcmd.
"""

import importlib.util
import os
import sys


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    sync_path = os.path.join(base_dir, "offshore roaster", "sync_roster.py")
    spec = importlib.util.spec_from_file_location("sync_roster", sync_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    arg_excel = sys.argv[1] if len(sys.argv) > 1 else None
    mod.main(run_sqlcmd=False, explicit_excel=arg_excel)


if __name__ == "__main__":
    main()
