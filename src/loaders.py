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


def load_table(path, signature):
    """Convenience wrapper returning a Table."""
    return Table(path, signature)


# ---------------------------------------------------------------------------
# Optional reference file (a previously generated report)
# ---------------------------------------------------------------------------

def _match_reference_header(rows, wanted, max_scan=8):
    """Find the header row of a reference sheet and the column index of each
    wanted field. Needs a GGID column plus at least one fillable field.
    Returns {field: index, '_row': header_row_index} or None."""
    for i in range(min(max_scan, len(rows))):
        present = {norm(v): j for j, v in enumerate(rows[i]) if v is not None}
        idx = {}
        for field, names in wanted.items():
            for nm in names:
                if norm(nm) in present:
                    idx[field] = present[norm(nm)]
                    break
        if "ggid" in idx and len(idx) >= 2:
            idx["_row"] = i
            return idx
    return None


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


def load_reference(path):
    """Read a previously generated report and return a lookup
        { normalised GGID -> {project_label, hr_status, service_line,
                              ol_name, spoc_name} }
    built from its "Enriched" sheet (the timesheet + the filled columns).

    Only real values are kept - blanks and "#N/A" are skipped - so the
    reference can ever only ADD a missing value, never replace a good one.

    Rows whose project code is 0 are ignored (people with no real project).

    Returns (mapping, note). note is "" on success, else why nothing was read.
    """
    from src import config  # local import to avoid a circular import

    wanted = {
        "ggid":           ["GGID"],
        "project_number": ["Primary_Project_Number", "Project code",
                           "Project Number", "Project_Number"],
        "project_label":  ["Project_Codes", "Project codes"],
        "hr_status":      ["HR_Feed_Status", "Status"],
        "service_line":   ["Service_Line", "Service Line"],
        "ol_name":        ["OL_Name", "Product Lead"],
        "spoc_name":      ["SPOC_Name", "SPOC names"],
    }
    fillable = ("project_label", "hr_status", "service_line", "ol_name", "spoc_name")

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        return {}, f"could not open the reference file ({e})"

    try:
        # prefer a sheet literally named "Enriched", else any usable sheet
        sheets = sorted(wb.worksheets,
                        key=lambda s: 0 if norm(s.title) == "enriched" else 1)
        for ws in sheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            idx = _match_reference_header(rows, wanted)
            if idx is None:
                continue
            out = {}
            pn_i = idx.get("project_number")
            pl_i = idx.get("project_label")
            for r in rows[idx["_row"] + 1:]:
                gi = idx["ggid"]
                g = r[gi] if gi < len(r) else None
                if g is None or norm(g) == "":
                    continue

                # skip rows whose project code is 0 (no real project)
                pcode = None
                if pn_i is not None and pn_i < len(r):
                    pcode = r[pn_i]
                if (pcode is None or norm(pcode) == "") and pl_i is not None and pl_i < len(r):
                    pcode = r[pl_i]
                if _is_zero(pcode):
                    continue

                entry = {}
                for field in fillable:
                    i = idx.get(field)
                    v = r[i] if (i is not None and i < len(r)) else None
                    if (v is not None and norm(v) != ""
                            and norm(v) != norm(config.NOT_FOUND)):
                        entry[field] = v
                if entry:
                    out.setdefault(norm(g), entry)
            if out:
                return out, ""
        return {}, "no 'Enriched'-style sheet with a GGID column was found"
    finally:
        wb.close()
