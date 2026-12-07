"""
Core logic: load everything, enrich each timesheet row with the 5 lookup
columns, and build the report data structures.

Returns a plain ReportData object (no Excel formatting here - that is writer.py).
"""

import os
from collections import Counter, defaultdict

from src import config
from src.loaders import load_table, load_reference, norm, week_key
from src.lookups import build_lookup, lookup, classify, build_name_lookup, name_lookup


class ReportData:
    """Everything the writer needs, with no Excel/formatting concerns."""

    def __init__(self):
        self.timesheet_header = []     # original timesheet header row
        self.enriched = []             # list of dicts: original row + 5 fields + bucket
        self.summary = Counter()       # bucket -> count (ALL rows)
        self.by_spoc = defaultdict(Counter)   # spoc -> {bucket: count} (active only)
        self.by_ol = defaultdict(Counter)     # ol   -> {bucket: count} (active only)
        self.issues = []               # rows where a lookup failed (still unresolved)
        self.resolved = []             # rows a gap was filled from the reference
        self.excluded_inactive = 0     # rows left out of pivots (not Active)
        self.skipped_unknown_project = 0  # rows dropped: project not in master (code 0)
        self.reference_note = ""       # "" if a reference was used ok, else why not

    @property
    def total(self):
        return sum(self.summary.values())

    @property
    def pivot_total(self):
        return sum(sum(c.values()) for c in self.by_spoc.values())


def _default_path(key):
    return os.path.join(config.DATA_DIR, config.FILES[key])


def build_report(paths=None, reference_path=None):
    """Run the whole pipeline and return a ReportData.

    paths: optional dict {file_key -> full path} to override the defaults in
    data/. Keys are 'timesheet', 'hrfeed', 'projectcodes', 'spoc'. Any key not
    given falls back to data/<configured name>. Used by the UI to run on
    freshly uploaded files.

    reference_path: optional path to a previously generated report. Rows that
    fail the live lookups are filled from its "Enriched" sheet (matched by
    GGID). The reference can only ADD a missing value, never replace a good one.
    """
    paths = paths or {}

    def P(key):
        return paths.get(key) or _default_path(key)

    # --- optional reference (previously generated report) -------------------
    reference, ref_note = {}, ""
    if reference_path and os.path.exists(reference_path):
        reference, ref_note = load_reference(reference_path)

    # --- load the four files ------------------------------------------------
    ts   = load_table(P("timesheet"),    config.HEADER_SIGNATURES["timesheet"])
    hr   = load_table(P("hrfeed"),       config.HEADER_SIGNATURES["hrfeed"])
    pc   = load_table(P("projectcodes"), config.HEADER_SIGNATURES["projectcodes"])
    spoc = load_table(P("spoc"),         config.HEADER_SIGNATURES["spoc"])

    # --- timesheet column indexes ------------------------------------------
    tcol = config.COLUMNS["timesheet"]
    i_ggid = ts.col(tcol["ggid"])
    i_proj = ts.col(tcol["project_number"])
    i_stat = ts.col(tcol["status"])
    i_name = ts.col(tcol["name"])
    # Period_Start_Date is used to match a row to the previous report per week.
    # Optional: if the column is absent, per-row matching falls back gracefully.
    i_week = ts.col_opt("Period_Start_Date", "Period Start Date")

    # --- build lookups (XLOOKUP equivalents) --------------------------------
    hc, pcc, sc = config.COLUMNS["hrfeed"], config.COLUMNS["projectcodes"], config.COLUMNS["spoc"]
    lk_hr_status = build_lookup(hr, hc["key"], hc["status"])
    lk_hr_sl     = build_lookup(hr, hc["key"], hc["service_line"])
    lk_hr_ol     = build_lookup(hr, hc["key"], hc["ol_name"])
    lk_pc        = build_lookup(pc, pcc["key"], pcc["label"])
    # OL -> SPOC uses order-insensitive name matching (handles reversed names)
    lk_spoc      = build_name_lookup(spoc, sc["key"], sc["value"])

    # --- enrich every row ---------------------------------------------------
    data = ReportData()
    data.timesheet_header = list(ts.header)
    data.reference_note = ref_note
    NA = config.NOT_FOUND

    for r in ts.data:
        ggid = r[i_ggid] if i_ggid < len(r) else None
        proj = r[i_proj] if i_proj < len(r) else None
        stat = r[i_stat] if i_stat < len(r) else None
        name = r[i_name] if i_name < len(r) else None

        proj_label = lookup(lk_pc, proj)

        # "Project code = 0": the project is not in the Project Codes master,
        # so this employee is out of scope - do not consider them at all.
        if config.ONLY_PROJECTS_IN_MASTER and proj_label == NA:
            data.skipped_unknown_project += 1
            continue
        # --- live values from THIS month's files ----------------------------
        hr_status_live = lookup(lk_hr_status, ggid)
        service_live   = lookup(lk_hr_sl, ggid)
        ol_live        = lookup(lk_hr_ol, ggid)
        if ol_live is None or norm(ol_live) == "":
            ol_live = NA        # a blank Product Lead reads as not-found
        bucket = classify(stat)

        # --- previous-report lookups: per ROW (by GGID + week), then per GGID
        wk = week_key(r[i_week]) if (i_week is not None and i_week < len(r)) else ""
        row_entry  = reference.take_row(ggid, wk) if reference else None
        ggid_entry = reference.get(ggid)          if reference else None

        def _ref(entry, key):
            """A real (non-blank, non-#N/A) value from a reference entry, or None."""
            v = entry.get(key) if entry else None
            if v is not None and norm(v) != "" and norm(v) != norm(NA):
                return v
            return None

        # OL: prefer this row's value from the previous report (carries a
        # person's week-by-week lead and any manual fix); then, as the running
        # master, their per-GGID previous value; finally the live Product Lead.
        ol_from_ref = _ref(row_entry, "ol_name")
        if ol_from_ref is None:
            if config.PREVIOUS_REPORT_IS_OL_MASTER:
                ol_from_ref = _ref(ggid_entry, "ol_name")   # carry a person forward
            elif ol_live == NA:
                ol_from_ref = _ref(ggid_entry, "ol_name")   # gap-fill only
        ol_name = ol_from_ref if ol_from_ref is not None else ol_live
        ol_from_prev = ol_from_ref is not None

        # SPOC: a per-row (then per-GGID) SPOC from the previous report wins - it
        # carries manual splits such as a lead's people shared across two SPOCs.
        # Otherwise derive it from the OL via the SPOC file (defaulting to the
        # OL's own name when the SPOC file has no mapping).
        spoc_from_ref = _ref(row_entry, "spoc_name")
        if spoc_from_ref is None and ol_from_prev:
            spoc_from_ref = _ref(ggid_entry, "spoc_name")
        if spoc_from_ref is not None:
            spoc_name = spoc_from_ref
        elif ol_name != NA:
            mapped = name_lookup(lk_spoc, ol_name)
            spoc_name = mapped if mapped != NA else ol_name
        else:
            spoc_name = NA

        # Other fields: use the live value, filling a blank from the previous
        # report (per GGID) so recovered people still carry project / service.
        proj_label = proj_label if proj_label != NA else (_ref(ggid_entry, "project_label") or NA)
        hr_status  = hr_status_live if hr_status_live != NA else (_ref(ggid_entry, "hr_status") or NA)
        service    = service_live   if service_live   != NA else (_ref(ggid_entry, "service_line") or NA)

        # "check with HR feed" = Active?  Pivots count active employees only.
        is_active = norm(hr_status_live) == norm(config.HR_ACTIVE_VALUE)

        # A person NOT in this month's HR feed but present in the previous report
        # (so we carried an OL for them) is still counted - new joiners / manual
        # entries not yet in the feed. People IN the feed but not Active (paid
        # leave, transfer out) are NOT recovered - they stay excluded.
        recovered = (hr_status_live == NA) and (ggid_entry is not None) and (ol_name != NA)
        filled = ["from previous report"] if recovered else []
        source = "Filled from previous report" if recovered else "Live"

        # Who is counted in the pivots / summary:
        #   1. Active employees (per the HR feed "Status").
        #   2. Recovered people (not in the feed, but in the previous report).
        #   3. Everyone else - paid leave, transfer out, etc. -> excluded.
        # A row with no OL at all cannot be placed under a lead, so (when
        # config.EXCLUDE_BLANK_OL) it is left out of the pivots and flagged.
        in_scope = (is_active or recovered or not config.PIVOT_ACTIVE_ONLY)
        in_pivot = in_scope and (ol_name != NA or not config.EXCLUDE_BLANK_OL)

        data.enriched.append({
            "row": r,
            "project_label": proj_label,
            "hr_status": hr_status,
            "service_line": service,
            "ol_name": ol_name,
            "spoc_name": spoc_name,
            "bucket": bucket,
            "is_active": is_active,
            "in_pivot": in_pivot,
            "source": source,
        })

        if filled:
            data.resolved.append({
                "name": name,
                "ggid": ggid,
                "fields": ", ".join(filled),
                "ol_name": ol_name,
                "spoc_name": spoc_name,
            })

        # The submission summary uses the SAME population as the pivots
        # (Active employees), so Summary total == By OL / By SPOC total.
        if in_pivot:
            data.summary[bucket] += 1
            data.by_spoc[spoc_name][bucket] += 1
            data.by_ol[ol_name][bucket] += 1
        else:
            data.excluded_inactive += 1

        # --- build a plain-English issue record for what is STILL broken ----
        # A gap filled from the previous report (so the row now has a valid OL
        # and is counted in the pivots) is no longer flagged as an issue.
        reasons, affects = [], []
        if ol_name == NA and in_scope:
            # would be counted, but has no lead to group under
            reasons.append("OL (Product Lead) is blank, and GGID not in the previous report")
            if in_pivot:
                affects.append("Shows as #N/A in By OL and By SPOC")
            else:
                affects.append("Excluded from the pivots (no OL to group under)")
        elif not in_scope:
            if hr_status == NA:
                reasons.append("GGID not found in HR Feed or previous report")
                affects.append("Excluded from both pivots (not in HR feed)")
            # present in the feed but not Active (paid leave / transfer out):
            # intentionally excluded, not a data issue
        elif spoc_name == NA:
            reasons.append(f"OL '{ol_name}' has no match in the SPOC file")
            affects.append("Shows as #N/A in By SPOC")
        if proj_label == NA:
            reasons.append("Project number not found in Project Codes")
            affects.append("Blank Project Codes in Enriched sheet")

        if reasons:
            data.issues.append({
                "name": name,
                "ggid": ggid,
                "project_number": proj,
                "reason": "; ".join(reasons),
                "affects": "; ".join(affects),
                "hr_status": hr_status,
                "ol_name": ol_name,
                "spoc_name": spoc_name,
            })

    # The timesheet has many rows per person (one per week), so the follow-up
    # lists repeat people. Collapse to ONE entry per GGID - each person who
    # needs attention, or was filled, is listed once.
    data.issues = _dedupe_by_ggid(data.issues)
    data.resolved = _dedupe_by_ggid(data.resolved)

    return data


def _dedupe_by_ggid(records):
    """Keep one record per GGID (first seen), preserving order."""
    seen, out = set(), []
    for rec in records:
        key = norm(rec.get("ggid"))
        if key in seen:
            continue
        seen.add(key)
        out.append(rec)
    return out
