"""
Timesheet Reporting Automation - entry point.

Run:  python main.py

Reads the four Excel files in data/, fills the 5 lookup columns for every
timesheet row, and writes output/Timesheet_Report.xlsx (5 sheets).
"""

import os

from src import config
from src.report import build_report
from src.writer import write_report


def main():
    print("Reading files and building report...")

    # Use data/previous_report.xlsx as a reference if it is there.
    ref = os.path.join(config.DATA_DIR, config.REFERENCE_FILE)
    reference_path = ref if os.path.exists(ref) else None
    if reference_path:
        print(f"Using reference: {config.REFERENCE_FILE}")

    data = build_report(reference_path=reference_path)

    out = write_report(data)

    total = data.total or 1
    print("\n================ SUMMARY ================")
    for b in config.BUCKET_ORDER:
        c = data.summary.get(b, 0)
        if c:
            print(f"  {b:<18} {c:>6}   {round(c / total * 100, 1)}%")
    print(f"  {'TOTAL':<18} {data.total:>6}")
    if data.skipped_unknown_project:
        print(f"\n  Dropped (project code 0 / not in master): {data.skipped_unknown_project}")
    if config.PIVOT_ACTIVE_ONLY:
        print(f"  Pivots (Active only): {data.pivot_total}"
              f"   |  Excluded (not Active): {data.excluded_inactive}")
    if data.resolved:
        print(f"  Filled from previous report: {len(data.resolved)}")
    if reference_path and data.reference_note:
        print(f"  (reference not used: {data.reference_note})")
    print(f"  Rows with lookup issues: {len(data.issues)}")
    print(f"\nDone -> {out}\n")


if __name__ == "__main__":
    main()
