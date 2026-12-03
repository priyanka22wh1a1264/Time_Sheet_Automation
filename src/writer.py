"""
Write a ReportData to a formatted .xlsx workbook.

Layout (as requested):
  Sheet 1  "Report"  -> Submission summary, then By OL table, then By SPOC table
                        (each pivot has a Grand Total row).
  Sheet 2  "Issues"  -> the data-gap follow-up list.
  Sheet 3  "Enriched"-> every timesheet row + the filled columns (full detail).
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from src import config

_WHITE_BOLD = Font(bold=True, color="FFFFFF")
_BOLD = Font(bold=True)
_TITLE = Font(bold=True, size=13, color="1F3864")
_HEAD_FILL = PatternFill("solid", fgColor="2F5496")        # dark blue (originals)
_ADDED_HEAD_FILL = PatternFill("solid", fgColor="548235")  # green (added columns)
_ADDED_FILL = PatternFill("solid", fgColor="E2EFDA")       # light green data
_FILLED_ROW_FILL = PatternFill("solid", fgColor="FFF2CC")  # yellow: from previous report
_TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
_CENTER = Alignment(horizontal="center")

_THIN = Side(style="thin", color="C9D2E0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = _WHITE_BOLD
        cell.fill = _HEAD_FILL
        cell.alignment = _CENTER


def _style_total_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = _BOLD
        cell.fill = _TOTAL_FILL


def _buckets_present(data):
    return [b for b in config.BUCKET_ORDER if data.summary.get(b)]


# ---------------------------------------------------------------------------
# Report sheet (summary + OL + SPOC in one sheet)
# ---------------------------------------------------------------------------

def _title(ws, text):
    ws.append([text])
    ws.cell(row=ws.max_row, column=1).font = _TITLE


def _summary_block(ws, data):
    _title(ws, "SUBMISSION SUMMARY")
    ws.append(["Status", "Count", "Percent"])
    _style_header_row(ws, ws.max_row, 3)
    total = data.total or 1
    for b in _buckets_present(data):
        c = data.summary[b]
        ws.append([b, c, round(c / total * 100, 1)])
    ws.append(["GRAND TOTAL (Active)", data.total, 100.0])
    _style_total_row(ws, ws.max_row, 3)
    ws.append([])
    if config.PIVOT_ACTIVE_ONLY and data.excluded_inactive:
        ws.append(["Excluded (not Active)", data.excluded_inactive])
    if data.skipped_unknown_project:
        ws.append(["Dropped (project code 0)", data.skipped_unknown_project])
    if data.resolved:
        ws.append(["Filled from previous report", len(data.resolved)])
    ws.append(["Data issues (need manual fix)", len(data.issues)])


def _pivot_block(ws, title, name_label, pivot, buckets):
    note = ""
    if config.PIVOT_ACTIVE_ONLY:
        note = (f"  (Active employees only - {sum(sum(c.values()) for c in pivot.values())} rows)")
    _title(ws, title + note)
    ws.append([name_label] + buckets + ["Grand Total"])
    _style_header_row(ws, ws.max_row, len(buckets) + 2)

    rows_sorted = sorted(pivot.items(),
                         key=lambda kv: sum(kv[1].values()), reverse=True)
    col_totals = {b: 0 for b in buckets}
    grand = 0
    for name, counter in rows_sorted:
        line = [name]
        for b in buckets:
            v = counter.get(b, 0)
            col_totals[b] += v
            line.append(v)
        rowtot = sum(counter.values())
        grand += rowtot
        line.append(rowtot)
        ws.append(line)

    ws.append(["Grand Total"] + [col_totals[b] for b in buckets] + [grand])
    _style_total_row(ws, ws.max_row, len(buckets) + 2)


def _write_report_sheet(wb, data, buckets):
    ws = wb.active
    ws.title = "Report"
    _summary_block(ws, data)
    ws.append([])
    ws.append([])
    _pivot_block(ws, "BY OL", "OL Name", data.by_ol, buckets)
    ws.append([])
    ws.append([])
    _pivot_block(ws, "BY SPOC", "SPOC Name", data.by_spoc, buckets)
    ws.column_dimensions["A"].width = 30
    for col in "BCDEFG":
        ws.column_dimensions[col].width = 16


# ---------------------------------------------------------------------------
# Issues sheet
# ---------------------------------------------------------------------------

def _write_issues(wb, data):
    ws = wb.create_sheet("Issues")
    ws.append(["Employee_Name", "GGID", "Primary_Project_Number",
               "Problem", "Affects (which table)",
               "HR_Feed_Status", "OL_Name", "SPOC_Name"])
    _style_header_row(ws, 1, 8)
    for it in data.issues:
        ws.append([it["name"], it["ggid"], it["project_number"],
                   it["reason"], it["affects"],
                   it["hr_status"], it["ol_name"], it["spoc_name"]])
    if not data.issues:
        ws.append(["(none - every row matched cleanly)"])

    # second block: rows a gap was auto-filled from the previous report
    if data.resolved:
        ws.append([])
        ws.append([f"Filled from previous report: {len(data.resolved)} "
                   "(not live data - verify if unsure)"])
        ws.cell(row=ws.max_row, column=1).font = _TITLE
        ws.append(["Employee_Name", "GGID", "OL_Name", "SPOC_Name"])
        _style_header_row(ws, ws.max_row, 4)
        for rv in data.resolved:
            ws.append([rv["name"], rv["ggid"], rv["ol_name"], rv["spoc_name"]])

    widths = {"A": 24, "B": 12, "C": 20, "D": 38, "E": 40,
              "F": 14, "G": 18, "H": 18}
    for c, w in widths.items():
        ws.column_dimensions[c].width = w


# ---------------------------------------------------------------------------
# Enriched sheet (full detail)
# ---------------------------------------------------------------------------

def _write_enriched(wb, data):
    """Full timesheet + the filled lookup columns.

    This sheet can be very large (tens of thousands of rows), so styling is
    kept O(columns), not O(cells): we colour the header, freeze it, add a
    filter, size columns from a sample, and highlight ONLY the handful of rows
    that were filled from the previous report. We never touch every data cell.
    """
    ws = wb.create_sheet("Enriched")
    extra = ["Project_Codes", "HR_Feed_Status", "Service_Line",
             "OL_Name", "SPOC_Name", "Report_Status", "Active_For_Pivot",
             "Data_Source"]
    n_orig = len(data.timesheet_header)
    header = list(data.timesheet_header) + extra
    ncols = len(header)
    first_added = n_orig + 1          # 1-based column where the added block starts
    get_letter = openpyxl.utils.get_column_letter

    # --- header row: originals in blue, the added XLOOKUP columns in green ---
    ws.append(header)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = _WHITE_BOLD
        cell.alignment = _CENTER
        cell.border = _BORDER
        cell.fill = _HEAD_FILL if c < first_added else _ADDED_HEAD_FILL

    # --- data rows (values only - no per-cell styling, for speed) -----------
    filled_rows = []   # 1-based sheet rows that came from the previous report
    for e in data.enriched:
        ws.append(list(e["row"]) + [
            e["project_label"], e["hr_status"], e["service_line"],
            e["ol_name"], e["spoc_name"], e["bucket"],
            "Yes" if e.get("in_pivot") else "No",
            e.get("source", "Live"),
        ])
        if e.get("source", "Live") != "Live":
            filled_rows.append(ws.max_row)

    # highlight only the few reference-filled rows (cheap: a handful of rows)
    for r in filled_rows:
        for c in range(1, ncols + 1):
            ws.cell(row=r, column=c).fill = _FILLED_ROW_FILL

    # --- usability: freeze header, filter, sample-based column widths -------
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_letter(ncols)}{ws.max_row}"
    sample_last = min(ws.max_row, 201)     # measure header + up to 200 rows
    for c in range(1, ncols + 1):
        longest = len(str(header[c - 1]))
        for row in range(2, sample_last + 1):
            v = ws.cell(row=row, column=c).value
            if v is not None:
                longest = max(longest, len(str(v)))
        ws.column_dimensions[get_letter(c)].width = min(max(longest + 2, 10), 40)


# ---------------------------------------------------------------------------

def write_report(data, output_file=None):
    """Write the workbook. Returns the path written."""
    output_file = output_file or config.OUTPUT_FILE
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    buckets = _buckets_present(data)
    wb = openpyxl.Workbook()
    _write_report_sheet(wb, data, buckets)
    _write_issues(wb, data)
    _write_enriched(wb, data)
    wb.save(output_file)
    return output_file
