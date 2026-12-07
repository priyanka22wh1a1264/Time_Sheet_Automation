"""
Browser UI for the Timesheet Reporting Automation.

Pure Python standard library only (http.server) - no Streamlit, no pandas,
so it runs on locked-down corporate machines. It reuses build_report() from
src/, so all the logic lives in one place.

Run:
    python ui.py

Then open the address it prints (default http://127.0.0.1:8000) in your browser.
Drop the four Excel files in, click Generate, view the summary, download the report.
"""

import os
import io
import sys
import html
import socket
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from src import config
from src.report import build_report
from src.writer import write_report

HOST, PORT = "127.0.0.1", 8000


class _FileBusy(Exception):
    """Raised when an Excel file can't be written because it is open/locked."""
    def __init__(self, name):
        super().__init__(name)
        self.name = name

# file_key -> (label, config file name)
UPLOAD_FIELDS = [
    ("timesheet",    "Timesheet"),
    ("hrfeed",       "HR Feed"),
    ("projectcodes", "Project Codes"),
    ("spoc",         "SPOC / OL mapping"),
]


# ---------------------------------------------------------------------------
# Minimal multipart/form-data parser (no cgi module - removed in Python 3.13)
# ---------------------------------------------------------------------------

def _attr(header_line, name):
    """Pull name="value" out of a Content-Disposition header line."""
    token = f'{name}="'
    i = header_line.find(token)
    if i == -1:
        return None
    i += len(token)
    j = header_line.find('"', i)
    return header_line[i:j] if j != -1 else None


def parse_multipart(body, boundary):
    """Return {field_name: (filename, raw_bytes)} for a multipart POST body."""
    results = {}
    delim = b"--" + boundary
    for part in body.split(delim):
        part = part.strip(b"\r\n")
        if not part or part == b"--":
            continue
        if b"\r\n\r\n" not in part:
            continue
        head, content = part.split(b"\r\n\r\n", 1)
        head_text = head.decode("utf-8", "replace")
        disp = next((l for l in head_text.splitlines()
                     if l.lower().startswith("content-disposition")), None)
        if not disp:
            continue
        name = _attr(disp, "name")
        filename = _attr(disp, "filename")
        if name:
            results[name] = (filename, content)
    return results


# ---------------------------------------------------------------------------
# HTML rendering
# ---------------------------------------------------------------------------

PAGE_CSS = """
:root { --accent:#2F5496; --bg:#f4f6fb; --card:#fff; --line:#e3e8f0; --ink:#1f2733; }
* { box-sizing:border-box; }
body { font-family:Segoe UI,system-ui,Arial,sans-serif; margin:0; background:var(--bg);
       color:var(--ink); }
.wrap { max-width:960px; margin:0 auto; padding:32px 20px 64px; }
h1 { font-size:24px; margin:0 0 4px; }
.sub { color:#5b6878; margin:0 0 28px; }
.card { background:var(--card); border:1px solid var(--line); border-radius:12px;
        padding:22px 24px; margin-bottom:22px; box-shadow:0 1px 3px rgba(20,30,60,.05); }
.card h2 { font-size:16px; margin:0 0 14px; }
label.f { display:flex; align-items:center; justify-content:space-between; gap:14px;
          padding:10px 0; border-bottom:1px dashed var(--line); }
label.f:last-of-type { border-bottom:none; }
.fname { font-weight:600; }
.present { color:#1a7f4b; font-size:13px; }
.absent  { color:#b23b3b; font-size:13px; }
input[type=file] { font-size:13px; }
button { background:var(--accent); color:#fff; border:0; border-radius:8px;
         padding:11px 22px; font-size:15px; font-weight:600; cursor:pointer; }
button:hover { background:#24427a; }
.tiles { display:flex; gap:14px; flex-wrap:wrap; margin:4px 0 8px; }
.tile { flex:1 1 150px; background:var(--card); border:1px solid var(--line);
        border-radius:12px; padding:16px 18px; }
.tile .n { font-size:30px; font-weight:700; color:var(--accent); }
.tile .l { font-size:13px; color:#5b6878; margin-top:2px; }
table { border-collapse:collapse; width:100%; font-size:14px; }
th,td { text-align:left; padding:8px 10px; border-bottom:1px solid var(--line); }
th { background:var(--accent); color:#fff; font-weight:600; }
td.num, th.num { text-align:right; }
tr.gt td { background:#eef2fb; border-top:2px solid var(--accent); }
a.dl { display:inline-block; background:#1a7f4b; color:#fff; text-decoration:none;
       padding:11px 22px; border-radius:8px; font-weight:600; }
a.dl:hover { background:#156339; }
.note { font-size:13px; color:#5b6878; }
.err { background:#fdecec; border:1px solid #f3b7b7; color:#8a2b2b; padding:14px 16px;
       border-radius:10px; }
.back { color:var(--accent); text-decoration:none; font-size:14px; }
"""


def _page(title, body):
    return (
        "<!doctype html><html><head><meta charset='utf-8'>"
        f"<title>{html.escape(title)}</title><style>{PAGE_CSS}</style></head>"
        f"<body><div class='wrap'>{body}</div></body></html>"
    ).encode("utf-8")


def _upload_form():
    rows = []
    for key, label in UPLOAD_FIELDS:
        path = os.path.join(config.DATA_DIR, config.FILES[key])
        if os.path.exists(path):
            status = f"<span class='present'>&#10003; {html.escape(config.FILES[key])} present</span>"
        else:
            status = "<span class='absent'>not uploaded yet</span>"
        rows.append(
            f"<label class='f'><span class='fname'>{html.escape(label)}</span>"
            f"{status}<input type='file' name='{key}' accept='.xlsx'></label>"
        )
    ref_path = os.path.join(config.DATA_DIR, config.REFERENCE_FILE)
    if os.path.exists(ref_path):
        ref_status = (f"<span class='present'>&#10003; "
                      f"{html.escape(config.REFERENCE_FILE)} present</span>")
    else:
        ref_status = "<span class='absent'>none uploaded</span>"
    ref_card = (
        "<div class='card'><h2>Previous report &middot; optional</h2>"
        "<p class='note'>Upload last month's generated report to fill gaps for "
        "people entered manually (not yet in the HR feed). Matched by GGID, it "
        "only fills blanks - it never changes a value found in this month's "
        "files.</p>"
        "<label class='f'><span class='fname'>Previous report</span>"
        f"{ref_status}<input type='file' name='reference' accept='.xlsx'></label>"
        "</div>"
    )
    return (
        "<h1>Timesheet Reporting</h1>"
        "<p class='sub'>Upload the four Excel files (or leave blank to use the "
        "files already in <code>data/</code>), then generate the report.</p>"
        "<form method='post' action='/generate' enctype='multipart/form-data'>"
        f"<div class='card'><h2>Input files</h2>{''.join(rows)}</div>"
        f"{ref_card}"
        "<button type='submit'>Generate report</button>"
        "</form>"
    )


def _tiles(data):
    total = data.total or 1
    tiles = []
    for b in config.BUCKET_ORDER:
        c = data.summary.get(b, 0)
        if c:
            pct = round(c / total * 100, 1)
            tiles.append(f"<div class='tile'><div class='n'>{c}</div>"
                         f"<div class='l'>{html.escape(b)} &middot; {pct}%</div></div>")
    tiles.append(f"<div class='tile'><div class='n'>{data.total}</div>"
                 f"<div class='l'>Total</div></div>")
    return "<div class='tiles'>" + "".join(tiles) + "</div>"


def _pivot_table(title, name_label, pivot, buckets, subtitle=None):
    head = (f"<th>{html.escape(name_label)}</th>"
            + "".join(f"<th class='num'>{html.escape(b)}</th>" for b in buckets)
            + "<th class='num'>Grand Total</th>")
    rows = []
    col_totals = {b: 0 for b in buckets}
    grand = 0
    for name, counter in sorted(pivot.items(),
                                key=lambda kv: str(kv[0]).lower()):
        cells = ""
        for b in buckets:
            v = counter.get(b, 0)
            col_totals[b] += v
            cells += f"<td class='num'>{v}</td>"
        rowtot = sum(counter.values())
        grand += rowtot
        rows.append(f"<tr><td>{html.escape(str(name))}</td>{cells}"
                    f"<td class='num'>{rowtot}</td></tr>")
    # grand-total row
    gt_cells = "".join(f"<td class='num'><b>{col_totals[b]}</b></td>" for b in buckets)
    rows.append(f"<tr class='gt'><td><b>Grand Total</b></td>{gt_cells}"
                f"<td class='num'><b>{grand}</b></td></tr>")
    sub = f"<p class='note'>{html.escape(subtitle)}</p>" if subtitle else ""
    return (f"<div class='card'><h2>{html.escape(title)}</h2>{sub}"
            f"<table><tr>{head}</tr>{''.join(rows)}</table></div>")


def _results_page(data, out_path):
    buckets = [b for b in config.BUCKET_ORDER if data.summary.get(b)]
    in_scope = data.pivot_total + data.excluded_inactive
    pivot_sub = (f"Active employees only - {data.pivot_total} of {in_scope} in-scope "
                 f"rows ({data.excluded_inactive} excluded as not Active)."
                 if config.PIVOT_ACTIVE_ONLY else None)
    SHOW_MAX = 100   # keep the page small even when thousands of rows have gaps
    if data.issues:
        irows = []
        for it in data.issues[:SHOW_MAX]:
            irows.append(
                "<tr>"
                f"<td><b>{html.escape(str(it['name']))}</b></td>"
                f"<td>{html.escape(str(it['ggid']))}</td>"
                f"<td>{html.escape(it['reason'])}</td>"
                f"<td>{html.escape(it['affects'])}</td>"
                "</tr>"
            )
        more = ""
        if len(data.issues) > SHOW_MAX:
            more = (f"<p class='note'>Showing the first {SHOW_MAX} of "
                    f"{len(data.issues)}. The full list is on the <b>Issues</b> "
                    f"sheet of the download.</p>")
        issues = (
            f"<div class='card'><h2>Data issues &middot; {len(data.issues)}</h2>"
            "<p class='note'>These rows could not be fully matched. The tool never "
            "guesses - leads should get these fixed in the HR feed (or filled from a "
            "previous report). Full list on the <b>Issues</b> sheet of the download.</p>"
            "<table><tr><th>Employee</th><th>GGID</th><th>Problem</th>"
            "<th>Where it shows</th></tr>" + "".join(irows) + "</table>"
            + more + "</div>"
        )
    else:
        issues = ("<div class='card'><h2>Data issues &middot; 0</h2>"
                  "<p class='note'>Every row matched cleanly. Nothing to follow up.</p></div>")

    # rows auto-filled from the previous report (count only - detail is in Excel)
    resolved = ""
    if data.resolved:
        resolved = (
            f"<div class='card'><h2>Filled from previous report &middot; "
            f"{len(data.resolved)}</h2>"
            f"<p class='note'>{len(data.resolved)} row(s) failed this month's "
            "lookups but were matched by GGID in the previous report, so the gap "
            "was filled from there. The list (names, GGIDs, OL/SPOC) is on the "
            "<b>Issues</b> sheet of the download.</p></div>"
        )
    if data.reference_note:
        resolved += (f"<div class='card'><p class='note'>Reference file was not "
                     f"used: {html.escape(data.reference_note)}</p></div>")

    body = (
        "<a class='back' href='/'>&larr; New report</a>"
        "<h1>Report generated</h1>"
        "<p class='sub'>Summary below. Download the full workbook (5 sheets) for "
        "SPOC/OL follow-up.</p>"
        f"<div class='card'><h2>Submission summary</h2>{_tiles(data)}"
        + (f"<p class='note'>{data.skipped_unknown_project} row(s) with project "
           "code 0 (project not in the Project Codes master) were dropped as "
           "out of scope.</p>"
           if data.skipped_unknown_project else "")
        + "</div>"
        f"{_pivot_table('By OL', 'OL Name', data.by_ol, buckets, pivot_sub)}"
        f"{_pivot_table('By SPOC', 'SPOC Name', data.by_spoc, buckets, pivot_sub)}"
        f"{resolved}"
        f"{issues}"
        f"<a class='dl' href='/download'>Download Excel report</a>"
    )
    return _page("Report generated", body)


# ---------------------------------------------------------------------------
# HTTP handler
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):

    def _send(self, code, body, ctype="text/html; charset=utf-8", headers=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        pass  # keep the console clean

    def do_GET(self):
        if self.path.startswith("/download"):
            path = config.OUTPUT_FILE
            if not os.path.exists(path):
                return self._send(404, _page("Not found", "<p>No report yet.</p>"))
            with open(path, "rb") as f:
                data = f.read()
            return self._send(
                200, data,
                ctype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={"Content-Disposition":
                         'attachment; filename="Timesheet_Report.xlsx"'},
            )
        return self._send(200, _page("Timesheet Reporting", _upload_form()))

    def do_POST(self):
        if self.path != "/generate":
            return self._send(404, _page("Not found", "<p>Unknown action.</p>"))

        ctype = self.headers.get("Content-Type", "")
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length)

        uploaded = {}
        if "multipart/form-data" in ctype and "boundary=" in ctype:
            boundary = ctype.split("boundary=", 1)[1].strip().strip('"').encode()
            uploaded = parse_multipart(body, boundary)

        # save any provided files into data/ (monthly workflow: replace & keep)
        os.makedirs(config.DATA_DIR, exist_ok=True)

        def _save(dest, content):
            """Write an uploaded file, turning a Windows file-lock into a clear
            message instead of a server traceback."""
            try:
                with open(dest, "wb") as f:
                    f.write(content)
            except (PermissionError, OSError) as e:
                raise _FileBusy(os.path.basename(dest)) from e

        try:
            for key, _label in UPLOAD_FIELDS:
                filename, content = uploaded.get(key, (None, b""))
                if filename and content:
                    _save(os.path.join(config.DATA_DIR, config.FILES[key]), content)

            # optional reference (previous report) - save if provided, else reuse
            ref_filename, ref_content = uploaded.get("reference", (None, b""))
            ref_dest = os.path.join(config.DATA_DIR, config.REFERENCE_FILE)
            if ref_filename and ref_content:
                _save(ref_dest, ref_content)
            reference_path = ref_dest if os.path.exists(ref_dest) else None

            data = build_report(reference_path=reference_path)
            out_path = write_report(data)
        except _FileBusy as e:
            body = ("<a class='back' href='/'>&larr; Back</a>"
                    "<h1>A file is open in Excel</h1>"
                    f"<div class='err'><p><b>{html.escape(e.name)}</b> could not be "
                    "saved because it is open in Excel (or another program).</p>"
                    "<p>Close that file and the generated report "
                    "<b>Timesheet_Report.xlsx</b>, then click Generate again.</p></div>")
            return self._send(200, _page("File in use", body))
        except PermissionError as e:
            # e.g. output/Timesheet_Report.xlsx itself is open
            name = html.escape(os.path.basename(getattr(e, "filename", "") or "the report"))
            body = ("<a class='back' href='/'>&larr; Back</a>"
                    "<h1>A file is open in Excel</h1>"
                    f"<div class='err'><p><b>{name}</b> is open in Excel (or another "
                    "program) and could not be written.</p>"
                    "<p>Close it and click Generate again.</p></div>")
            return self._send(200, _page("File in use", body))
        except SystemExit as e:
            msg = html.escape(str(e))
            body = ("<a class='back' href='/'>&larr; Back</a><h1>Could not generate</h1>"
                    f"<div class='err'><pre>{msg}</pre></div>")
            return self._send(200, _page("Error", body))

        return self._send(200, _results_page(data, out_path))


def _lan_ip():
    """Best-effort LAN IP of this machine (the address other laptops use)."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))     # no packets sent; just picks the route
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def main():
    # "--share" (or TS_SHARE=1) lets other laptops on the same network open it.
    share = "--share" in sys.argv or os.environ.get("TS_SHARE") == "1"
    bind_host = "0.0.0.0" if share else HOST

    local_url = f"http://127.0.0.1:{PORT}"
    print(f"\nTimesheet Reporting UI running.")
    print(f"  On this laptop:     {local_url}")
    if share:
        print(f"  On other laptops:   http://{_lan_ip()}:{PORT}"
              "   (same office network, no install needed)")
    print("\nPress Ctrl+C to stop.\n")

    try:
        webbrowser.open(local_url)     # open on THIS machine
    except Exception:
        pass

    server = ThreadingHTTPServer((bind_host, PORT), Handler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
        server.server_close()


if __name__ == "__main__":
    main()
