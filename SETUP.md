# Running this project on another laptop

## 0. Copy the whole `timesheetautomation` folder to the new laptop
Make sure these are all inside it:

```
timesheetautomation/
├── src/            (config.py, loaders.py, lookups.py, report.py, writer.py)
├── data/           (timesheet.xlsx, hrfeed.xlsx, projectcodes.xlsx, timesheet_spoc.xlsx)
├── main.py
├── ui.py
├── requirements.txt
└── SETUP.md
```

> Tip: open the folder in VS Code and check the terminal path is the folder that
> directly contains `requirements.txt`. If you see `timesheetautomation\timesheetautomation`,
> you are one level too high — run `cd timesheetautomation` first.

## 1. Check Python is installed
In the VS Code terminal (Terminal -> New Terminal):

```powershell
python --version
```

No version? Install from https://www.python.org/downloads/ and **tick "Add Python to PATH"** during install.

## 2. One-time setup (only the first time on this laptop)

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

If step 2 shows "running scripts is disabled", run this once then retry:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

## 3. Run it

**Command-line report** (writes `output\Timesheet_Report.xlsx`):

```powershell
python main.py
```

**Browser version:**

```powershell
python ui.py
```

Then open http://127.0.0.1:8000 , upload the files, click Generate.

## Every time after the first setup
You only do step 2 once. After that just:

```powershell
.\.venv\Scripts\Activate.ps1
python main.py
```

## Notes
- Only one library is needed: **openpyxl** (pure Python, works on locked-down machines).
- If the browser shows an old version after a code change, fully stop the app
  (Ctrl + C in its terminal) and run `python ui.py` again.
- Optional: drop last month's report in `data\` as `previous_report.xlsx` (or upload
  it in the browser) to fill gaps for people not yet in the HR feed.
