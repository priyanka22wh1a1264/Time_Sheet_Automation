"""
Core logic: load everything, enrich each timesheet row with the 5 lookup
columns, and build the report data structures.

Returns a plain ReportData object (no Excel formatting here - that is writer.py).
"""

import os
from collections import Counter, defaultdict

from src import config
from src.loaders import load_table, load_reference, norm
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
        hr_status  = lookup(lk_hr_status, ggid)
        service    = lookup(lk_hr_sl, ggid)
        ol_name    = lookup(lk_hr_ol, ggid)
        # a blank OL cell in the HR feed reads as None -> treat as not-found
        if ol_name is None or norm(ol_name) == "":
            ol_name = NA
        spoc_name  = NA   # derived from the OL below, after any reference fill
        bucket     = classify(stat)

        # --- fill any gap from the reference file (previous report) ---------
        # Only fills a value that is still #N/A; never overwrites a live match.
        ref_entry = reference.get(norm(ggid)) if reference else None
        filled = []

        def _fill(current, key, label):
            if ref_entry and current == NA:
                rv = ref_entry.get(key)
                if rv is not None and norm(rv) != "" and norm(rv) != norm(NA):
                    filled.append(label)
                    return rv
            return current

        proj_label = _fill(proj_label, "project_label", "Project Codes")
        hr_status  = _fill(hr_status,  "hr_status",     "HR Feed status")
        service    = _fill(service,    "service_line",  "Service Line")
        ol_name    = _fill(ol_name,    "ol_name",       "OL")

        # SPOC is derived from the OL: use the SPOC file's mapping, and if the
        # OL has no mapping there, the SPOC defaults to the OL's own name
        # (matches the manual process, e.g. Ish Kapoor -> Ish Kapoor).
        if ol_name != NA:
            mapped = name_lookup(lk_spoc, ol_name)
            spoc_name = mapped if mapped != NA else ol_name

        # "check with HR feed" = Active?  Pivots count active employees only.
        is_active = norm(hr_status) == norm(config.HR_ACTIVE_VALUE)
        source = "Filled from previous report" if filled else "Live"

        # A row filled from the previous report is a person we vouched for last
        # month; count it in the pivots as long as it now has a valid OL, even
        # if the HR feed still has no "Active" status for it (e.g. Vikas).
        in_pivot = (is_active or not config.PIVOT_ACTIVE_ONLY
                    or (bool(filled) and ol_name != NA))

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
        if not in_pivot:
            if hr_status == NA:
                reasons.append("GGID not found in HR Feed")
                affects.append("Excluded from both pivots (not in HR feed)")
        else:
            # row IS counted - flag only a gap that makes it show as #N/A
            if ol_name == NA:
                reasons.append("OL (Product Lead) is blank in HR Feed")
                affects.append("Shows as #N/A in By OL and By SPOC")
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
