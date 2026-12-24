"""
gui_logic.py - everything the app window needs that isn't drawing the window.

Kept apart from app.py so it can be unit-tested without a screen (tests/test_gui_logic.py):
  * check_inputs     - which input files are present, in plain words, before a run
  * available_weeks  - the reporting weeks found in the folder (from the outlet filenames)
  * thresholds       - read, validate and save the thresholds in config.yaml, keeping its comments
  * summarise        - the numbers on the Summary tab
  * run_validation   - one validation run plus the exceptions report, with a progress callback
  * issue_view       - what the in-app issue viewer shows: the rows around a mistake, the bad cell marked
  * record_decision  - HQ's Accept / Reject on a held row, from the app: saved to the consolidated workbook
                       (the same place a decision typed in Excel goes) and logged in hq_decisions_log.csv
"""

from __future__ import annotations

import csv
import datetime as dt
import logging
import re
import shutil
import statistics
from dataclasses import dataclass
from pathlib import Path

import outputs
import validate

CONFIG = validate.HERE / "config.yaml"           # the main rules; a folder may carry its own
log = logging.getLogger("kopi")


# ---------- inputs ----------
@dataclass
class InputCheck:
    label: str
    ok: bool
    detail: str
    required: bool = True


def check_inputs(folder: Path) -> list[InputCheck]:
    """What the validator needs, checked up front so a missing file gives a clear message, not a crash."""
    folder = Path(folder)
    out_files = sorted((folder / "outlet_files").glob("*.xlsx")) if (folder / "outlet_files").is_dir() else []
    pos = sorted(folder.glob("POS_export_*.xlsx"))
    recipes, items = (folder / "recipes.xlsx").exists(), sorted(folder.glob("POS_items_*.xlsx"))
    return [
        InputCheck("Outlet master", (folder / "outlet_master.xlsx").exists(), "outlet_master.xlsx"),
        InputCheck("Item master", (folder / "item_master.xlsx").exists(), "item_master.xlsx"),
        InputCheck("POS export", bool(pos), pos[-1].name if pos else "POS_export_<YYYYMMDD>.xlsx"),
        InputCheck("Outlet files", bool(out_files), f"{len(out_files)} files in outlet_files" if out_files
                   else "an outlet_files folder with the outlets' workbooks"),
        InputCheck("Stock take and incidents (Tiers 2 and 3)", recipes and bool(items),
                   "recipes.xlsx + POS_items export found" if recipes and items
                   else "off: needs recipes.xlsx and a POS_items export", required=False),
    ]


def ready(checks: list[InputCheck]) -> bool:
    return all(c.ok for c in checks if c.required)


def available_weeks(folder: Path) -> list[dt.date]:
    """Week-ending Sundays in the outlet filenames (newest first). Bad names are ignored here; the
    validator still finds and flags them."""
    pattern = re.compile(validate.load_config(folder)["filename_pattern"])
    weeks = set()
    for p in (Path(folder) / "outlet_files").glob("*.xlsx"):
        m = pattern.match(p.name)
        if m:
            try:
                d = dt.datetime.strptime(m["week_end"], "%Y%m%d").date()
            except ValueError:
                continue
            if d.weekday() == 6:
                weeks.add(d)
    return sorted(weeks, reverse=True)


def parse_week(text: str) -> dt.date:
    """'2026-11-22' or '22/11/2026' -> date; must be a Sunday (the reporting week ends on Sunday)."""
    text = text.strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            d = dt.datetime.strptime(text, fmt).date()
            break
        except ValueError:
            continue
    else:
        raise ValueError(f"'{text}' is not a date. Use YYYY-MM-DD, e.g. 2026-11-22.")
    if d.weekday() != 6:
        raise ValueError(f"{d:%a %d %b %Y} is not a Sunday. The reporting week ends on a Sunday.")
    return d


# ---------- thresholds (config.yaml) ----------
# key, label, low, high, help
THRESHOLDS = [
    ("wastage_pct_of_sales_warn", "Wastage warning (% of sales)", 0, 100, "Error 11: wastage above this share of sales"),
    ("max_daily_hours", "Max hours per shift", 1, 24, "Error 12: more hours than this in a day is impossible"),
    ("splh_outlier_pct", "Sales per labour hour outlier (%)", 1, 100,
     "Error 15: this far above or below the chain median"),
    ("held_rows_escalate_pct", "Held rows before a file is blocked (%)", 0, 100,
     "More than this share of a sheet's rows held -> the whole file is Blocking"),
    ("food_cost_low", "Food cost band: low (%)", 0, 100, "Error 19: actual food cost below this"),
    ("food_cost_high", "Food cost band: high (%)", 0, 100, "Error 19: actual food cost above this"),
    ("unexplained_variance_pct", "Unexplained stock usage (% of sales)", 0, 100,
     "Error 23: actual - recipes - logged wastage above this"),
]


def read_thresholds(folder: Path | None = None) -> dict[str, float]:
    t = validate.load_config(folder)["thresholds"]
    vals = {k: t[k] for k, *_ in THRESHOLDS if k in t}
    if "food_cost_band" in t:                         # only setups with a stock take have a food cost band
        vals["food_cost_low"], vals["food_cost_high"] = t["food_cost_band"]
    return vals


def check_thresholds(raw: dict[str, str]) -> tuple[dict[str, float], list[str]]:
    """Validate what the user typed. Returns (values, problems); save only when problems is empty."""
    vals, problems = {}, []
    for key, label, lo, hi, _ in THRESHOLDS:
        if key not in raw:                            # not used by this setup (e.g. no stock take)
            continue
        text = str(raw.get(key, "")).strip()
        try:
            v = float(text)
        except ValueError:
            problems.append(f"{label}: '{text}' is not a number")
            continue
        if not lo <= v <= hi:
            problems.append(f"{label}: {v:g} must be between {lo} and {hi}")
            continue
        vals[key] = int(v) if v.is_integer() else v
    if "food_cost_low" in vals and "food_cost_high" in vals and vals["food_cost_low"] >= vals["food_cost_high"]:
        problems.append("Food cost band: the low end must be below the high end")
    return vals, problems


def save_thresholds(vals: dict[str, float], path: Path | None = None) -> Path:
    """Change only the numbers on the threshold lines, so the comments in config.yaml survive.
    The previous file is kept as config.yaml.bak."""
    path = path or CONFIG          # looked up at call time (a default argument would be fixed at import)
    text = path.read_text(encoding="utf-8")
    backup = path.with_suffix(".yaml.bak")
    shutil.copyfile(path, backup)
    new = {k: v for k, v in vals.items() if not k.startswith("food_cost_")}
    if "food_cost_low" in vals:
        new["food_cost_band"] = f"[{vals['food_cost_low']}, {vals['food_cost_high']}]"
    changes = []
    for key, v in new.items():
        pattern = rf"(?m)^(\s+{key}:\s*)([^#\n]*?)(\s*(#.*)?)$"
        m = re.search(pattern, text)
        if m and m[2].strip() != str(v):
            changes.append((key, m[2].strip(), str(v)))
        text, n = re.subn(pattern, lambda m: f"{m[1]}{v}{m[3]}", text, count=1)
        if n != 1:
            raise KeyError(f"{key} not found in {path.name}")
    path.write_text(text, encoding="utf-8")
    validate.load_config(path.parent)          # fails loudly now, not mid-run, if the file is broken
    _log_changes("Thresholds", path, backup, changes)
    return backup


# ---------- deadline and email settings (config.yaml: submission:, email:) ----------
SUBMISSION = [                                  # key, label, kind, help
    ("deadline_day", "Files due on", "day", "The day after the week (ends Sunday) that files are due"),
    ("deadline_time", "Due by (24-hour, HH:MM)", "time", "e.g. 12:00. A file received after this is late"),
    ("resend_within_days", "Corrected file due within (days)", "int", "Counted from HQ's email draft"),
    ("received_time", "Received time comes from", "choice:cover,file",
     "cover = Submitted on (Cover sheet); file = when saved to the folder"),
    ("email_mode", "Email drafts", "choice:auto,outlook,eml",
     "auto = Outlook if installed, else .eml files"),
    ("hq_name", "Sign emails as", "text", "{company} is replaced by the organisation's name"),
    ("draft_for_ok", "Also email branches with nothing to fix", "bool", "On: every branch gets an email with its note, clean ones included. Off: only branches that must act"),
    ("auto_send_ok", "Send clean branches' emails automatically", "bool",
     "Outlook only, after you confirm. Branches with anything to fix always get a draft for you to check"),
]


def read_submission(folder: Path | None = None) -> dict:
    cfg = validate.load_config(folder)
    return {k: (cfg["submission"] if k in cfg["submission"] else cfg["email"]).get(k) for k, *_ in SUBMISSION}


def check_submission(raw: dict) -> tuple[dict, list[str]]:
    vals, problems = {}, []
    for key, label, kind, _ in SUBMISSION:
        if key not in raw:
            continue
        text = str(raw[key]).strip()
        if kind == "day":
            if text.capitalize() not in validate.WEEKDAYS:
                problems.append(f"{label}: choose a day of the week")
            else:
                vals[key] = text.capitalize()
        elif kind == "time":
            m = re.fullmatch(r"(\d{1,2}):(\d{2})", text)
            if not m or int(m[1]) > 23 or int(m[2]) > 59:
                problems.append(f"{label}: '{text}' is not a time like 12:00")
            else:
                vals[key] = f"{int(m[1]):02d}:{m[2]}"
        elif kind == "int":
            if not text.isdigit() or not 0 <= int(text) <= 14:
                problems.append(f"{label}: a whole number of days from 0 to 14")
            else:
                vals[key] = int(text)
        elif kind.startswith("choice:"):
            options = kind.split(":", 1)[1].split(",")
            if text.lower() not in options:
                problems.append(f"{label}: one of {', '.join(options)}")
            else:
                vals[key] = text.lower()
        elif kind == "bool":
            vals[key] = text.lower() in ("1", "true", "yes", "on")
        else:
            if not text:
                problems.append(f"{label}: can't be empty")
            vals[key] = text
    return vals, problems


def _yaml_scalar(v) -> str:
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return str(v)
    return '"' + str(v).replace("\\", "\\\\").replace('"', '\\"') + '"'


def save_submission(vals: dict, path: Path) -> Path:
    """Same approach as the thresholds: change only the values on those lines, keep every comment."""
    text = path.read_text(encoding="utf-8")
    if "auto_send_ok" in vals and not re.search(r"(?m)^\s+auto_send_ok:", text):   # settings file from v1.0
        text = re.sub(r"(?m)^(\s+)(draft_for_ok:[^\n]*\n)", r"\1\2\1auto_send_ok: true\n", text, count=1)
        path.write_text(text, encoding="utf-8")
    return _replace_values(path, {k: _yaml_scalar(v) for k, v in vals.items()})


def _replace_values(path: Path, new: dict[str, str]) -> Path:
    text = path.read_text(encoding="utf-8")
    backup = path.with_suffix(".yaml.bak")
    shutil.copyfile(path, backup)
    changes = []
    for key, v in new.items():
        pattern = rf'(?m)^(\s+{key}:\s*)("[^"\n]*"|[^#\n]*?)(\s*(#.*)?)$'
        m = re.search(pattern, text)
        if m and m[2].strip() != str(v):
            changes.append((key, m[2].strip(), str(v)))
        text, n = re.subn(pattern, lambda m: f"{m[1]}{v}{m[3]}", text, count=1)
        if n != 1:
            raise KeyError(f"{key} not found in {path.name}: add it under submission: or email: (see config.yaml)")
    path.write_text(text, encoding="utf-8")
    try:
        validate.load_config(path.parent if path.parent != validate.HERE else None)
    except Exception:
        shutil.copyfile(backup, path)                 # never leave a broken config behind
        raise
    _log_changes("Settings", path, backup, changes)
    return backup


def _log_changes(what: str, path: Path, backup: Path, changes: list[tuple[str, str, str]]) -> None:
    """Record what changed, from what to what, and who changed it: settings drive every rule."""
    detail = "; ".join(f"{k}: {old} -> {new}" for k, old, new in changes) or "no values changed"
    log.info("%s saved to %s by %s (previous version kept as %s): %s", what, path, validate.run_user(),
             backup.name, detail)


# ---------- follow-up and email drafts ----------
def follow_up(v: "validate.Validator", folder: Path, out_dir: Path):
    import tracker
    return tracker.update(v, out_dir, folder)


def email_plan(v: "validate.Validator", out_dir: Path):
    """(all emails this week, the clean ones that would be sent automatically). Nothing is written or sent."""
    import mailer
    drafts = mailer.plan(v, out_dir)
    return drafts, mailer.to_send(v, out_dir, drafts)


def email_drafts(v: "validate.Validator", out_dir: Path, send: bool = True):
    import mailer
    return mailer.make_drafts(v, out_dir, send=send)


# ---------- results ----------
def summarise(v: "validate.Validator") -> dict:
    live = [f for f in v.files if not f.skip_content]
    sales = sum(v.sales(f.outlet) for f in live)
    waste = sum(v.wastage_cost(f) for f in live)
    splh = [v.sales(f.outlet) / v.hours(f) for f in live if v.hours(f)]
    sev = {s: sum(e.severity == s for e in v.exceptions) for s in ("Blocking", "Held for review", "Warning")}
    return {
        "files": len(v.files),
        "expected": len(v.outlets) if v.scope is None else len(v.scope),
        # outlets, not files: a duplicate (error 3) or a misnamed copy must not make "41 of 40"
        "reported": len({f.outlet for f in v.files} & (set(v.outlets) if v.scope is None else set(v.scope))),
        "missing": sum(e.error == 2 for e in v.exceptions),
        "status": {s: sum(f.status == s for f in v.files) for s in ("OK", "Provisional", "Blocking")},
        "severity": sev,
        "escalations": sum(e.error in (20, 21) for e in v.exceptions),
        "app_failures": sum(e.error == 26 for e in v.exceptions),
        "wastage_pct": round(100 * waste / sales, 2) if sales else None,
        "median_splh": round(statistics.median(splh), 2) if splh else None,
        "tier2": v.tier2,
    }


def report_path(out_dir: Path, week: dt.date) -> Path:
    return Path(out_dir) / f"exceptions_{week:%Y%m%d}.xlsx"


def run_validation(folder: Path, week: dt.date, out_dir: Path, progress=None, decisions: dict | None = None):
    """One run: validate (applying HQ's decisions from this week's consolidated workbook, if there is one,
    or the decisions given), then write the exceptions report. Returns (validator, report path)."""
    if decisions is None:
        decisions = outputs.read_decisions(outputs.consolidated_path(out_dir, week), folder)
    v = validate.Validator(Path(folder), week, decisions=decisions).run(progress)
    try:                                        # statistics on top of the rules: never allowed to stop a run
        import anomaly
        v.findings = anomaly.detect(v, Path(folder))
    except Exception:
        log.warning("Unusual-pattern check skipped:\n%s", __import__("traceback").format_exc())
        v.findings = []
    path = report_path(out_dir, week)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        v.write_report(path)
    except PermissionError:                     # Windows: the old report is still open in Excel
        raise PermissionError(f"Can't overwrite {path.name}: it is probably open in Excel. "
                              "Close it and run again.") from None
    log.info("Exceptions report written: %s", path)
    return v, path


def setup_file_logging(log_dir: Path) -> Path:
    """Every run is also logged to logs/app_<date>.log, so a problem can be traced after the fact."""
    log_dir.mkdir(parents=True, exist_ok=True)
    path = log_dir / f"app_{dt.date.today():%Y%m%d}.log"
    if not any(isinstance(h, logging.FileHandler) and Path(h.baseFilename) == path.resolve()
               for h in log.handlers):
        h = logging.FileHandler(path, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
    log.setLevel(logging.INFO)
    return path


def build_output(kind: str, v: "validate.Validator", folder: Path, out_dir: Path) -> Path:
    """kind: workbook | notes | deck. Returns what to open: the file, or the notes folder."""
    import deck
    out_dir = Path(out_dir)
    if kind == "workbook":
        return outputs.build_workbook(v, outputs.consolidated_path(out_dir, v.week_end))
    if kind == "notes":
        paths = outputs.build_notes(v, out_dir)
        return paths[0].parent if paths else out_dir
    if kind == "deck":
        hist = outputs.history(Path(folder), v.week_end, v)
        return deck.build_deck(v, deck.deck_path(out_dir, v.week_end), hist)
    raise ValueError(kind)


# ---------- issue viewer ----------
# Which column(s) each row-level rule is about, so the viewer can mark the cell. Error 25 (a value the app
# can't read) names its column(s) in the detail text instead.
PROBLEM_COLUMNS = {7: ["Item code"], 8: ["Quantity"], 9: ["Reason"], 10: ["Date"], 12: ["Actual hours"],
                   13: ["Actual hours", "Absence code"], 16: ["Opening qty"],
                   17: ["Closing counted qty", "Opening qty", "Received qty"], 18: ["Closing counted qty"],
                   20: ["Severity", "Action taken"], 21: ["Type", "Description"]}
ATTR_BY_KEY = {"wastage": "wastage", "manpower": "manpower", "stock_take": "stock", "incidents": "incidents"}


@dataclass
class IssueView:
    title: str                      # "KC34 · Wastage · row 14"
    rule: str                       # "#8 Quantity not a positive number (Held for review)"
    detail: str                     # the validator's own words
    fix: str                        # what the outlet must do (config.yaml error_fixes)
    file: str
    sheet: str
    header: list                    # column names of the sheet ([] for file-level issues)
    rows: list                      # [(Excel row, [values])] around the problem row
    target_row: int | None
    problem_cols: list              # indexes into header of the cells to mark
    cell: str | None                # Excel address of the first marked cell, e.g. "E14"
    decidable: bool                 # a held row in a file that is consolidated: HQ can Accept or Reject it
    decision: str                   # the row's current HQ decision ("" if none)
    why_not: str                    # why Accept / Reject isn't offered, in plain words


def _col_letter(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _show(x) -> str:
    if x is None:
        return ""
    if isinstance(x, dt.datetime):
        return f"{x:%d/%m/%Y}" if (x.hour, x.minute, x.second) == (0, 0, 0) else f"{x:%d/%m/%Y %H:%M}"
    if isinstance(x, dt.date):
        return f"{x:%d/%m/%Y}"
    if isinstance(x, float):
        return f"{x:g}"
    return str(x)


def problem_columns(e, header: list) -> list:
    names = PROBLEM_COLUMNS.get(e.error, [])
    if e.error == 25:                                 # the detail names the unreadable column(s)
        text = e.detail.lower()
        names = [h for h in header if h and str(h).split(" (")[0].lower() in text]
    return [header.index(n) for n in names if n in header]


def source_row(v, e) -> dict | None:
    """The validator's copy of the row an exception is about (None for file-level issues)."""
    if e.row is None:
        return None
    key = next((k for k, name in v.cfg["sheets"].items() if name == e.sheet), None)
    attr = ATTR_BY_KEY.get(key)
    for f in v.files:
        if f.path.name == e.file and attr:
            return next((r for r in getattr(f, attr) if r["_row"] == e.row), None)
    return None


def _file_of(v, e):
    return next((f for f in v.files if f.path.name == e.file), None)


def current_decision(v, e) -> str:
    r = source_row(v, e)
    if r is None:
        return ""
    if r.get("_decision"):
        return r["_decision"]
    d = v.decisions.get((e.file, e.sheet, e.row))
    return d[0] if d else ""


def issue_view(v, e, context: int = 6) -> IssueView:
    """Everything the viewer needs for one exception, read from the outlet's own file (read-only: the app
    never changes outlet data)."""
    cfg = v.cfg
    sev = e.severity
    rule = f"#{e.error} {cfg['error_names'].get(e.error, '')} ({sev})"
    fix = cfg.get("error_fixes", {}).get(e.error, "")
    f = _file_of(v, e)
    header, rows, cols, cell = [], [], [], None
    if e.row is not None and f is not None:
        try:
            from openpyxl import load_workbook
            wb = load_workbook(f.path, read_only=True, data_only=True)
            ws = wb[e.sheet]
            all_rows = list(ws.iter_rows(values_only=True))
            wb.close()
            if all_rows:
                header = [str(h).strip() if h is not None else "" for h in all_rows[0]]
                while header and not header[-1]:
                    header.pop()
                lo, hi = max(2, e.row - context), min(len(all_rows), e.row + context)
                rows = [(i, [_show(x) for x in all_rows[i - 1][:len(header)]]) for i in range(lo, hi + 1)]
                cols = problem_columns(e, header)
                if cols:
                    cell = f"{_col_letter(cols[0])}{e.row}"
        except Exception as ex:                       # a file that won't open is itself an exception (#6)
            log.warning("Issue viewer couldn't read %s: %s", e.file, ex)
    decision = current_decision(v, e)
    held_row = e.row is not None and sev == "Held for review"
    why = ""
    if not held_row:
        why = {"Blocking": "Blocking: the outlet must fix the file and send it again.",
               "Warning": "A warning only: the row is counted as entered."}.get(sev, "Only held rows take an HQ decision.")
        if e.row is None and sev == "Held for review":
            why = "This applies to the whole file, so it can't be accepted row by row."
    elif f is None or f.status == "Blocking" or f.skip_content:
        why = "The file is blocked, so its rows aren't consolidated. The outlet must resend it."
    elif source_row(v, e) is None:
        why = "Row not found in this week's file."
    title = f"{e.outlet} · {e.sheet}" + (f" · row {e.row}" if e.row else "") + f" · {e.file}"
    return IssueView(title, rule, e.detail, fix, e.file, e.sheet, header, rows, e.row, cols, cell,
                     held_row and not why, decision, why)


# ---------- HQ decisions from the app ----------
DECISIONS_LOG = "hq_decisions_log.csv"
DECISIONS_LOG_HEAD = ["Logged at", "Run by", "Run ID", "Week ending", "File", "Outlet", "Sheet", "Excel row",
                      "Decision", "Previous decision", "Row check", "Made in"]


def locked(path: Path) -> bool:
    """True if Excel has the file open, so it mustn't be overwritten. Excel leaves a ~$name owner file beside
    a workbook it has open, and on Windows it also refuses anyone else write access: so try opening the file
    for writing (without changing it). The app's own read-only handles don't count."""
    path = Path(path)
    if (path.parent / ("~$" + path.name)).exists():
        return True
    if path.exists():
        try:
            with open(path, "r+b"):
                pass
        except OSError:
            return True
    return False


def record_decision(v, out_dir: Path, e, decision: str, progress=None):
    """HQ's Accept / Reject (or "" to clear) on the held row behind exception e.

    The decision is stored where a decision typed in Excel is stored - the HQ decision column of this week's
    consolidated workbook - so there is one record whichever way HQ works. It is tied to the row's current
    values (Row check): if the outlet later changes the row, the decision is ignored, as in Excel.
    Steps: refuse if the workbook or report is open; log the decision; re-validate with it; rebuild the
    workbook so its colours and Decisions log show the outcome. Returns (validator, report path, workbook)."""
    if decision not in ("Accept", "Reject", ""):
        raise ValueError(decision)
    out_dir = Path(out_dir)
    wb_path = outputs.consolidated_path(out_dir, v.week_end)
    for p in (wb_path, report_path(out_dir, v.week_end)):
        if locked(p):
            raise PermissionError(f"{p.name} is open in Excel. Close it, then try again "
                                  "(the decision has not been recorded).")
    r = source_row(v, e)
    if r is None:
        raise ValueError(f"Row {e.row} of {e.sheet} isn't in this week's {e.file}")
    if not issue_view(v, e).decidable and decision:
        raise ValueError(issue_view(v, e).why_not or "This issue doesn't take an HQ decision.")
    key = (e.file, e.sheet, e.row)
    decisions = outputs.read_decisions(wb_path, v.folder) if wb_path.exists() else dict(v.decisions)
    previous = (decisions.get(key) or ("",))[0]
    fp = validate.fingerprint(r)
    if decision:
        decisions[key] = (decision, fp)
    else:
        decisions.pop(key, None)
    log_path = out_dir / DECISIONS_LOG
    out_dir.mkdir(parents=True, exist_ok=True)
    new = not log_path.exists()
    with open(log_path, "a", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        if new:
            w.writerow(DECISIONS_LOG_HEAD)
        w.writerow([dt.datetime.now().replace(microsecond=0).isoformat(" "), validate.run_user(), v.run_id,
                    f"{v.week_end:%Y-%m-%d}", e.file, e.outlet, e.sheet, e.row, decision or "Cleared",
                    previous or "", fp, "App"])
    log.info("HQ decision made in the app by %s: %s %s row %s -> %s (was %s)", validate.run_user(), e.file,
             e.sheet, e.row, decision or "cleared", previous or "none")
    v2, path = run_validation(v.folder, v.week_end, out_dir, progress, decisions=decisions)
    wb = outputs.build_workbook(v2, wb_path)
    return v2, path, wb
