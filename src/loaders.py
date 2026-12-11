"""
Loading Excel files and locating columns by header NAME (not position).

Pure openpyxl - no pandas - so it runs where compiled libraries are blocked.
"""

import os
import openpyxl


def norm(value):
    """Normalise a value for matching: lowercase, trimmed, no underscores."""
    if value is None:
        return ""
    return str(value).strip().lower().replace("_", " ").replace("  ", " ")


def load_rows(path):
    """Return all rows of the first sheet as a list of lists (values only)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def find_header_row(rows, signature, max_scan=8, label=""):
    """Index of the first row (within the top `max_scan`) containing all the
    header names in `signature`. Raises if none match."""
    want = [norm(c) for c in signature]
    for i in range(min(max_scan, len(rows))):
        present = [norm(v) for v in rows[i]]
        if all(w in present for w in want):
            return i
    where = f" in '{label}'" if label else ""
    raise SystemExit(
        f"\nERROR: could not find a header row{where} containing all of "
        f"{signature}.\n"
        f"  This usually means the WRONG FILE was uploaded into this slot, or a "
        f"column was renamed.\n"
        f"  Check you uploaded the right file, or update HEADER_SIGNATURES in "
        f"src/config.py.\n"
    )


class Table:
    """A loaded sheet: its header, its data rows, and name->index lookup."""

    def __init__(self, path, signature):
        self.path = path
        self.filename = os.path.basename(path)
        rows = load_rows(path)
        h = find_header_row(rows, signature, label=self.filename)
        self.header = rows[h]
        self.data = rows[h + 1:]
        self._index = {}
        for i, name in enumerate(self.header):
            key = norm(name)
            if name is not None and key not in self._index:
                self._index[key] = i

    def col(self, header_name):
        """Column index for a header name, or stop loudly."""
        key = norm(header_name)
        if key not in self._index:
            raise SystemExit(
                f"\nERROR in '{self.filename}': required column "
                f"'{header_name}' not found.\n"
                f"  Headers present: {list(self.header)}\n"
                f"  Update COLUMNS in src/config.py if it was renamed.\n"
            )
        return self._index[key]

    def col_opt(self, *header_names):
        """Column index for the first header name present, or None.
        Never raises - use for columns that may or may not be in the file."""
        for header_name in header_names:
            i = self._index.get(norm(header_name))
            if i is not None:
                return i
        return None


def load_table(path, signature):
    """Convenience wrapper returning a Table."""
    return Table(path, signature)


# ---------------------------------------------------------------------------
# Optional reference file (a previously generated report), read PER ROW
# ---------------------------------------------------------------------------
#
# The reference is a prior enriched report for the SAME pending data. It is the
# "running master" for the OL / SPOC grouping: each timesheet row is matched to
# it by GGID + week (Period_Start_Date), and that row's OL / SPOC are carried
# forward - so a person can sit under different leads on different weeks, and any
# manual correction in the reference survives. Where a row (or a whole person)
# is not in the reference, the live HR-feed value is used instead.
#
# This reader is deliberately forgiving: a missing sheet, missing columns or a
# different header all just mean "nothing to carry forward", never a crash, so a
# run always completes on the live files alone.

# Each logical field and the header texts it may appear under (matched with
# norm(), so case / spaces / underscores do not matter).
_REF_COLUMNS = {
    "ggid":           ["GGID", "GG ID"],
    "period_start":   ["Period_Start_Date", "Period Start Date"],
    "project_number": ["Primary_Project_Number", "Project Number", "Project_Number"],
    "project_label":  ["Project_Codes", "Project codes", "Project code"],
    "hr_status":      ["HR_Feed_Status", "Check with HR Feed", "Status"],
    "service_line":   ["Service_Line", "ServiceLine", "Service Line"],
    "ol_name":        ["OL_Name", "OL Name", "Product Lead"],
    "spoc_name":      ["SPOC_Name", "SPOC names", "SPOC Name"],
}
_REF_FILLABLE = ("project_label", "hr_status", "service_line", "ol_name", "spoc_name")


def _is_zero(v):
    """True if a project-code cell is effectively 0 (0, '0', 0.0, '0.0')."""
    if v is None:
        return False
    s = norm(v)
    if s in ("0", "0.0"):
        return True
    try:
        return float(s) == 0.0
    except (ValueError, TypeError):
        return False


def week_key(v):
    """A stable key for a week from a Period_Start_Date cell (date or text)."""
    if v is None:
        return ""
    try:
        return v.date().isoformat()        # a real datetime from openpyxl
    except AttributeError:
        return norm(v)


class Reference:
    """A previous report read for carrying OL / SPOC forward.

    by_row  : {(ggid, week) -> [entry, ...]}  in file order, consumed per row.
    by_ggid : {ggid -> entry}                 first row per GGID (fallback / recovery).
    ggids   : every GGID present.
    Each entry keeps only real values (blanks and '#N/A' are dropped).
    """

    def __init__(self):
        self.by_row = {}
        self.by_ggid = {}
        self.ggids = set()
        self.has_week = False
        self._cursor = {}

    def __bool__(self):
        return bool(self.by_ggid)

    def get(self, ggid):
        """Per-GGID entry (first row seen for that GGID), or None."""
        return self.by_ggid.get(norm(ggid))

    def take_row(self, ggid, wk):
        """Next unused per-row entry for (ggid, week), consumed in order.
        Returns None when there is no reference row for that key."""
        key = (norm(ggid), wk)
        lst = self.by_row.get(key)
        if not lst:
            return None
        i = self._cursor.get(key, 0)
        if i < len(lst):
            self._cursor[key] = i + 1
            return lst[i]
        return lst[-1]      # more live rows than reference rows: reuse the last


def _find_ref_header(rows, max_scan=10):
    """Locate the header row and each known field's column index.
    Needs GGID plus at least an OL or SPOC column. Returns (idx, row_i) or None."""
    for i in range(min(max_scan, len(rows))):
        present = {norm(v): j for j, v in enumerate(rows[i]) if v is not None}
        idx = {}
        for field, names in _REF_COLUMNS.items():
            for nm in names:
                if norm(nm) in present:
                    idx[field] = present[norm(nm)]
                    break
        if "ggid" in idx and ("ol_name" in idx or "spoc_name" in idx):
            return idx, i
    return None


def load_reference(path):
    """Read a previous report into a Reference (per-row OL/SPOC carry-forward).

    Returns (Reference, note). note is "" on success, else a short reason the
    file could not be used. Never raises - a bad/odd file yields an empty
    Reference so the run still completes on the live data alone.
    """
    from src import config  # local import avoids a circular import
    NA = norm(config.NOT_FOUND)

    ref = Reference()
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        return ref, f"could not open the reference file ({e})"

    try:
        # Prefer a likely data sheet, but try each until one parses.
        def rank(s):
            t = norm(s.title)
            if t == "enriched":
                return 0
            if "pending" in t:
                return 1
            return 2

        for ws in sorted(wb.worksheets, key=rank):
            try:
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
            except Exception:
                continue
            found = _find_ref_header(rows)
            if not found:
                continue
            idx, hrow = found
            g_i = idx["ggid"]
            ps_i = idx.get("period_start")
            pn_i = idx.get("project_number")
            pl_i = idx.get("project_label")

            for r in rows[hrow + 1:]:
                g = r[g_i] if g_i < len(r) else None
                if g is None or norm(g) == "":
                    continue
                # drop rows with no real project (project code 0), when we can tell
                pcode = r[pn_i] if (pn_i is not None and pn_i < len(r)) else None
                if (pcode is None or norm(pcode) == "") and pl_i is not None and pl_i < len(r):
                    pcode = r[pl_i]
                if _is_zero(pcode):
                    continue

                entry = {}
                for field in _REF_FILLABLE:
                    j = idx.get(field)
                    v = r[j] if (j is not None and j < len(r)) else None
                    # A 0 in these columns is a placeholder for "none" (no lead,
                    # no status), not a real value - treat it like blank / #N/A.
                    if (v is not None and norm(v) != "" and norm(v) != NA
                            and not _is_zero(v)):
                        entry[field] = v
                # Only rows that actually carry a lead (OL or SPOC) are useful:
                # they are the enriched, in-scope rows. Skipping the rest keeps
                # out-of-scope people out of the reference, so a stray status
                # value can't mask a genuine "not in HR feed" issue.
                if "ol_name" not in entry and "spoc_name" not in entry:
                    continue

                gg = norm(g)
                wk = week_key(r[ps_i]) if (ps_i is not None and ps_i < len(r)) else ""
                ref.by_row.setdefault((gg, wk), []).append(entry)
                ref.by_ggid.setdefault(gg, entry)
                ref.ggids.add(gg)
                if wk:
                    ref.has_week = True

            if ref:
                return ref, ""
        return ref, "no sheet with a GGID column and an OL/SPOC column was found"
    finally:
        wb.close()
