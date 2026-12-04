
# Timesheet Reporting Automation

Replaces the manual XLOOKUP + pivot-table process. Reads four Excel files,
fills the 5 lookup columns for every timesheet row, and produces a single
report workbook with status summary, SPOC-wise and OL-wise breakdowns, and an
HR-feed mismatch (Issues) sheet.

Runs with **openpyxl only** (pure Python) — no pandas/numpy — so it works on
locked-down corporate machines where compiled libraries are blocked.

## Project layout

```
timesheetautomation/
├── data/                  input Excel files (you drop them here)
│   ├── timesheet.xlsx
│   ├── hrfeed.xlsx
│   ├── projectcodes.xlsx
│   └── timesheet_spoc.xlsx
├── output/                generated report lands here
├── src/
│   ├── config.py          ALL settings: paths, file names, column names, rules
│   ├── loaders.py         read Excel + auto-detect the header row
│   ├── lookups.py         build lookups (XLOOKUP equivalent) + classify status
│   ├── report.py          core logic: enrich rows, build report data
│   └── writer.py          write the formatted output workbook
├── main.py                entry point
├── requirements.txt
└── README.md
```

## Setup (once)

```
python -m pip install -r requirements.txt
```

## Run

Two ways — both produce the same report.

**Command line:**
```
python main.py
```

**Browser UI** (for leads / non-technical users):
```
python ui.py
```
Opens `http://127.0.0.1:8000` in your browser. Drop the four Excel files in
(or leave blank to use the files already in `data/`), click **Generate**, view
the summary and SPOC/OL tables on screen, and download the Excel report. Built
with Python's standard-library web server only — no Streamlit, no pandas — so it
runs inside locked-down corporate environments. `Ctrl+C` in the terminal stops it.

Output: `output/Timesheet_Report.xlsx` with 5 sheets:

| Sheet    | What it shows |
|----------|---------------|
| Summary  | Counts & % by status (Submitted / Not Submitted / Awaiting Approval / Rejected) |
| By_SPOC  | Status breakdown per SPOC — forward to each SPOC |
| By_OL    | Status breakdown per OL — forward to each OL |
| Issues   | Rows where a lookup failed (GGID not in HR feed, blank OL, etc.) |
| Enriched | Every timesheet row + the 5 filled columns |

## The 5 lookups it performs

| Filled column      | Match on            | From file          | Returns            |
|--------------------|---------------------|--------------------|--------------------|
| Project code label | Primary_Project_Number | projectcodes.xlsx | Project codes      |
| HR Feed status     | GGID                | hrfeed.xlsx        | Status             |
| Service line       | GGID                | hrfeed.xlsx        | Service Line       |
| OL name            | GGID                | hrfeed.xlsx        | Product Lead       |
| SPOC name          | OL name             | timesheet_spoc.xlsx| SPOC names         |

## When a file changes next month

Columns are matched **by header name, not position**, so a shifted column is
fine automatically. Two cases need a one-line edit — all in **`src/config.py`**:

- **A header was renamed** → update the matching value in `COLUMNS`
  (e.g. HR renames `Product Lead` to `OL`: change `"ol_name": "Product Lead"`
  to `"ol_name": "OL"`).
- **A new status wording appears** (e.g. "Pending Manager") → add the keyword to
  the right bucket in `STATUS_RULES`.

If a required header can't be found, the script **stops and names it** — it
never guesses.

## Note on pandas

pandas is intentionally **not** used. On this environment its compiled libraries
are blocked by a Windows Application Control policy. openpyxl is pure Python and
produces the identical result, with no IT approval needed to deploy.

