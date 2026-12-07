"""
Central configuration - EDIT THIS FILE if anything changes.

Everything that might change month-to-month lives here:
  - where the files are,
  - what each file is called,
  - which column holds what,
  - how a status maps to a report bucket.

The rest of the code never hard-codes a column letter or name; it asks this
file. So if HR renames a column, you change ONE line here, not the logic.
"""

import os

# --- folders ----------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(BASE_DIR, "data")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "Timesheet_Report.xlsx")

# --- input file names (inside data/) ----------------------------------------
FILES = {
    "timesheet":    "timesheet.xlsx",
    "hrfeed":       "hrfeed.xlsx",
    "projectcodes": "projectcodes.xlsx",
    "spoc":         "timesheet_spoc.xlsx",
}

# --- optional reference file ------------------------------------------------
# A previously generated report (its "Enriched" sheet). When a timesheet row
# fails the live lookups (e.g. a person entered manually who is not yet in the
# HR feed, like Vikas / Sweta), the tool fills the gap from this file - matched
# by GGID. It can only ADD missing values, never overwrite a good live value.
# Drop it in data/ as this name, or upload it in the browser UI.
REFERENCE_FILE = "previous_report.xlsx"

# --- header signatures ------------------------------------------------------
# Used to locate the header row automatically (it is not always row 1).
# A row is treated as the header if it contains ALL of these names.
HEADER_SIGNATURES = {
    "timesheet":    ["GGID", "Time_Sheet_Status", "Primary_Project_Number"],
    "hrfeed":       ["GG ID", "Status", "Service Line", "Product Lead"],
    "projectcodes": ["Project code", "Project codes"],
    "spoc":         ["OL Name", "SPOC names"],
}

# --- column roles -> actual header text -------------------------------------
# Left side = the role the code uses. Right side = the header in your file.
# If a header gets renamed, update the right-hand value only.
COLUMNS = {
    "timesheet": {
        "ggid":           "GGID",
        "project_number": "Primary_Project_Number",
        "status":         "Time_Sheet_Status",
        "name":           "Employee_Name",
    },
    "hrfeed": {
        "key":          "GG ID",
        "status":       "Status",
        "service_line": "Service Line",
        "ol_name":      "Product Lead",   # the HR feed's "OL name"
    },
    "projectcodes": {
        "key":   "Project code",
        "label": "Project codes",
    },
    "spoc": {
        "key":   "OL Name",
        "value": "SPOC names",
    },
}

# --- status buckets ---------------------------------------------------------
# A Time_Sheet_Status value is matched against these keyword lists (in order).
# First matching bucket wins. Add keywords here if your data uses new wording.
STATUS_RULES = [
    ("Rejected",          ["reject"]),
    ("Awaiting Approval", ["wait", "await"]),
    ("Not Submitted",     ["not submit", "never", "missing"]),
    ("Submitted",         ["submit", "approv"]),
]
DEFAULT_BUCKET = "Other"

# Order the buckets appear in reports.
BUCKET_ORDER = ["Submitted", "Not Submitted", "Awaiting Approval", "Rejected", "Other"]

# Value written when a lookup finds no match.
NOT_FOUND = "#N/A"

# --- active-employee filter -------------------------------------------------
# The SPOC-wise and OL-wise pivots count only employees whose HR Feed status
# ("check with HR feed") equals this value. Non-active / not-in-feed rows are
# left out of the pivots (they are still listed on the Issues sheet).
# Set PIVOT_ACTIVE_ONLY = False to include everyone in the pivots.
HR_ACTIVE_VALUE = "Active"
PIVOT_ACTIVE_ONLY = True

# --- scope the report to real projects --------------------------------------
# "Project code = 0" in the manual XLOOKUP means the person's project is NOT in
# the Project Codes master (not a Pathways/in-scope project). Those employees
# are out of scope and are dropped entirely - not counted, not flagged, not
# written to the Enriched sheet. This mirrors the manual process exactly.
# Set False to keep everyone regardless of project.
ONLY_PROJECTS_IN_MASTER = True

# --- OL grouping source -----------------------------------------------------
# The By OL / By SPOC pivots group each person under a "lead" (OL). A person's
# OL can come from two places: the live HR-feed "Product Lead", or the previous
# report (last month's curated grouping).
#
# When True, the previous report is the MASTER for OL: if a person appears in
# it, their OL is carried forward from there and the live Product Lead is
# ignored. This keeps the grouping stable month-to-month and matches the manual
# process - e.g. people a reorg moved to a new Product Lead are still reported
# under last month's lead until the master (previous report) is updated. People
# NOT in the previous report fall back to the live HR-feed Product Lead.
# When False, the live Product Lead wins and the previous report only fills a
# blank OL (gap-fill only).
PREVIOUS_REPORT_IS_OL_MASTER = True

# Active employees whose OL ends up blank (#N/A - not in the HR feed and not in
# the previous report) cannot be placed under any lead. When True they are left
# OUT of the pivots (and still flagged as a data issue) instead of appearing as
# an "#N/A" row. Matches the manual process.
EXCLUDE_BLANK_OL = True
