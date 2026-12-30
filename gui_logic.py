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
  * full_run         - the whole chain in one step: validate, exceptions report, workbook, notes, deck and
                       tracker, so nothing downstream is ever older than the results on screen
  * outputs_current  - whether this week's outputs still match the inputs (files, settings, targets, HQ's
                       decisions); every action that uses them refreshes first if not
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
    """One line of the app's 'Inputs' check, e.g. 'Outlet master: found, 40 outlets'. 'required' separates inputs
    the run can't do without (outlet files, masters, POS) from optional ones (recipes, targets) that only switch
    extra checks on, so a missing optional file is a note rather than a stop.
    """
    label: str
    ok: bool
    detail: str
    required: bool = True


def check_inputs(folder: Path) -> list[InputCheck]:
    """What the validator needs, checked up front so a missing file gives a clear message, not a crash.

    Why up front: a run that fails halfway is confusing and leaves partial outputs. Checking first means HQ sees
    exactly which input is missing before anything is written.
    """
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
    """True when every required input is present: the Validate button is enabled only then, so HQ never starts a
    run that is bound to fail.
    """
    return all(c.ok for c in checks if c.required)


def available_weeks(folder: Path) -> list[dt.date]:
    """Week-ending Sundays in the outlet filenames (newest first). Bad names are ignored here; the
    validator still finds and flags them.

    Why from file names: the week picker offers only weeks that have files, so HQ can't choose a week with
    nothing to check.
    """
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
    """'2026-11-22' or '22/11/2026' -> date; must be a Sunday (the reporting week ends on Sunday).

    Why insist on Sunday: every rule, deadline and file name assumes the week ends on Sunday, so another date is
    refused with a clear message rather than giving an empty run.
    """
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
    """The thresholds the Settings tab shows, read from the active config.yaml. The food cost band is split into
    low and high fields for editing, and only appears for setups with a stock take.
    """
    t = validate.load_config(folder)["thresholds"]
    vals = {k: t[k] for k, *_ in THRESHOLDS if k in t}
    if "food_cost_band" in t:                         # only setups with a stock take have a food cost band
        vals["food_cost_low"], vals["food_cost_high"] = t["food_cost_band"]
    return vals


def check_thresholds(raw: dict[str, str]) -> tuple[dict[str, float], list[str]]:
    """Validate what the user typed. Returns (values, problems); save only when problems is empty.

    Why ranges: each threshold must be a number within its valid range (a percentage from 0 to 100, a shift of 1
    to 24 hours), and the food cost band's low end must be below its high end, so an entry that would make a rule
    meaningless is refused before it is saved.
    """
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
    The previous file is kept as config.yaml.bak.

    Why: the thresholds decide which findings are raised, so a change must be reversible (the .bak) and
    attributable (logged with who and what changed).
    """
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
    """The deadline, resend and email settings the Settings tab shows. They live in two sections of config.yaml
    (submission and email) but are edited together because they are one decision: when branches report, and how
    HQ follows up.
    """
    cfg = validate.load_config(folder)
    return {k: (cfg["submission"] if k in cfg["submission"] else cfg["email"]).get(k) for k, *_ in SUBMISSION}


def check_submission(raw: dict) -> tuple[dict, list[str]]:
    """Validate the deadline and email settings as typed: a real weekday, a valid 24-hour time, sensible day
    counts, yes/no switches. Returns (values, problems), and nothing is saved while there are problems. A bad
    setting would silently change who gets chased and when, so it is caught at the point of entry.
    """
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
    """Write a value as YAML text: true/false, a plain number, or a quoted, escaped string. Quoting text means
    wording such as 'Kopi & Co: report due' can't be misread as YAML syntax and break the settings file.
    """
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return str(v)
    return '"' + str(v).replace("\\", "\\\\").replace('"', '\\"') + '"'


def save_submission(vals: dict, path: Path) -> Path:
    """Same approach as the thresholds: change only the values on those lines, keep every comment.

    Why: settings files from v1.0 lack the auto_send_ok line, so it is added in the email section rather than
    failing to save.
    """
    text = path.read_text(encoding="utf-8")
    if "auto_send_ok" in vals and not re.search(r"(?m)^\s+auto_send_ok:", text):   # settings file from v1.0
        text = re.sub(r"(?m)^(\s+)(draft_for_ok:[^\n]*\n)", r"\1\2\1auto_send_ok: true\n", text, count=1)
        path.write_text(text, encoding="utf-8")
    return _replace_values(path, {k: _yaml_scalar(v) for k, v in vals.items()})


def _replace_values(path: Path, new: dict[str, str]) -> Path:
    """Change only the values on the named lines of config.yaml, leaving every comment and every other line
    untouched. The previous file is kept as a .bak and every change is logged. HQ's settings file is also
    documentation, so rewriting it from scratch would throw away the explanations next to each rule.
    """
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
    """Record what changed, from what to what, and who changed it: settings drive every rule.

    Why: settings change what the app decides, so the audit trail must show who changed which value, and from
    what.
    """
    detail = "; ".join(f"{k}: {old} -> {new}" for k, old, new in changes) or "no values changed"
    log.info("%s saved to %s by %s (previous version kept as %s): %s", what, path, validate.run_user(),
             backup.name, detail)


# ---------- follow-up and email drafts ----------
def follow_up(v: "validate.Validator", folder: Path, out_dir: Path):
    """Update the follow-up tracker for this run. Imported here, not at the top, so the module loads only when
    needed.
    """
    import tracker
    return tracker.update(v, out_dir, folder)


def email_plan(v: "validate.Validator", out_dir: Path):
    """(all emails this week, the clean ones that would be sent automatically). Nothing is written or sent.

    Why separate from sending: HQ sees exactly who would be emailed, and which emails would go automatically,
    before confirming. No email ever leaves without that confirmation.
    """
    import mailer
    drafts = mailer.plan(v, out_dir)
    return drafts, mailer.to_send(v, out_dir, drafts)


def email_drafts(v: "validate.Validator", out_dir: Path, send: bool = True):
    """Write this week's email drafts, and send the clean ones if allowed. The guardrails are in
    mailer.make_drafts, so this is a thin entry point for the app.
    """
    import mailer
    return mailer.make_drafts(v, out_dir, send=send)


# ---------- results ----------
def summarise(v: "validate.Validator") -> dict:
    """The headline figures for the Summary tab: files and outlets reported, sales, wastage, median productivity
    and findings by severity. Outlets are counted, not files, so a duplicate or misnamed copy can't make '41 of
    40'. Only files whose content was checked contribute figures.
    """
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
    """Where the week's exceptions report goes, named by week so weeks never overwrite each other."""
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
    """Every run is also logged to logs/app_<date>.log, so a problem can be traced after the fact.

    Why one file per day: a day's runs are kept together, and old logs can be archived by date.
    """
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
    """kind: workbook | notes | deck. Returns what to open: the file, or the notes folder.

    Why one entry point: the app's buttons and the full run build outputs the same way, so they can't drift
    apart.
    """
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
    """What the issue viewer shows for one finding: a title, the rule and its severity, the validator's own words,
    the fix for the branch, and the sheet rows around the problem with the cells to mark. Built from the
    outlet's file read-only, so HQ sees exactly what the branch sent.
    """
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
    """Excel column letter for a 0-based column index (0 -> A, 26 -> AA), so the viewer can say 'cell D14' the way
    Excel does.
    """
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _show(x) -> str:
    """Show a cell value the way the branch typed it in Excel: Singapore dates (dd/mm/yyyy, with the time only if
    there is one), numbers without float noise (2.5, not 2.5000000001), blanks as empty. HQ then judges the real
    entry, not a Python rendering of it.
    """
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
    """Which cells of the row to mark for a finding. Most rules always concern the same column(s)
    (PROBLEM_COLUMNS). For #25 ('a value the app can't interpret') the detail text names the column(s), so they
    are matched from it.
    """
    names = PROBLEM_COLUMNS.get(e.error, [])
    if e.error == 25:                                 # the detail names the unreadable column(s)
        text = e.detail.lower()
        names = [h for h in header if h and str(h).split(" (")[0].lower() in text]
    return [header.index(n) for n in names if n in header]


def source_row(v, e) -> dict | None:
    """The validator's copy of the row an exception is about (None for file-level issues).

    Why the validator's copy: it carries the held flag and any decision, which the raw file doesn't.
    """
    if e.row is None:
        return None
    key = next((k for k, name in v.cfg["sheets"].items() if name == e.sheet), None)
    attr = ATTR_BY_KEY.get(key)
    for f in v.files:
        if f.path.name == e.file and attr:
            return next((r for r in getattr(f, attr) if r["_row"] == e.row), None)
    return None


def _file_of(v, e):
    """The OutletFile a finding belongs to, by file name."""
    return next((f for f in v.files if f.path.name == e.file), None)


def current_decision(v, e) -> str:
    """HQ's decision on a held row as it stands: one just made in the app, otherwise one read from the workbook,
    otherwise none. Lets the viewer show the current state before HQ changes it.
    """
    r = source_row(v, e)
    if r is None:
        return ""
    if r.get("_decision"):
        return r["_decision"]
    d = v.decisions.get((e.file, e.sheet, e.row))
    return d[0] if d else ""


def issue_view(v, e, context: int = 6) -> IssueView:
    """Everything the viewer needs for one exception, read from the outlet's own file (read-only: the app
    never changes outlet data).

    Why read-only: the viewer exists so HQ can judge a finding against the evidence without leaving the app, and
    it must never become a way to edit a branch's data.
    """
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
    Steps: refuse if any of this week's outputs is open in Office; log the decision; then a full run with it,
    so the report, workbook, notes, deck and tracker all show the outcome. Returns (validator, report path,
    workbook); the follow-up summary is on validator.follow_up."""
    if decision not in ("Accept", "Reject", ""):
        raise ValueError(decision)
    out_dir = Path(out_dir)
    wb_path = outputs.consolidated_path(out_dir, v.week_end)
    try:
        refuse_if_open(output_files(v, out_dir))
    except PermissionError as ex:
        raise PermissionError(str(ex).replace("(nothing was changed)", "(the decision has not been recorded)"))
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
    v2, path, fu = full_run(v.folder, v.week_end, out_dir, progress, decisions=decisions)
    v2.follow_up = fu
    return v2, path, wb_path


# ---------- keeping every output in step with the results ----------
# One rule: whenever the results can change (Validate, a decision in the app, a decision saved in the workbook,
# a resent file, new targets, new settings), everything built from them is rebuilt in the same step. A stamp
# per week records which run built the outputs and what the inputs looked like then; before any action that
# uses the outputs (emails, opening an output) the app compares it with the inputs now and refreshes if needed.
OUTPUT_KINDS = ("workbook", "notes", "deck")


def stamp_path(out_dir: Path, week: dt.date) -> Path:
    """Where the week's freshness stamp goes: outputs_<YYYYMMDD>.json in the reports folder, beside the outputs it
    describes.
    """
    return Path(out_dir) / f"outputs_{week:%Y%m%d}.json"


def input_signature(folder: Path, out_dir: Path, week: dt.date) -> dict:
    """Name, size and modified time of everything the week's results depend on: the data folder's files (POS
    exports, masters, targets.xlsx, its config.yaml), outlet_files/ (every outlet workbook, so a resent or newly
    arrived file counts), the settings in use, and the consolidated workbook, where HQ's Excel decisions live.
    Cheap enough to check every few seconds."""
    sig = {}
    folder = Path(folder)
    paths = [p for p in folder.iterdir() if p.is_file()] if folder.exists() else []
    if (folder / "outlet_files").is_dir():                     # where the outlets' workbooks are saved
        paths += [p for p in (folder / "outlet_files").iterdir() if p.is_file()]
    wb = outputs.consolidated_path(out_dir, week)
    paths.append(wb)
    cfg = validate.config_path(folder)                         # the app's own config.yaml if the folder has none
    if cfg.parent.resolve() != Path(folder).resolve():
        paths.append(cfg)
    own = ("exceptions_", "consolidated_", "follow_up_tracker", "flash_deck_", "outputs_")   # if reports go here too
    for p in paths:
        if p.name.startswith("~$") or p.suffix.lower() not in (".xlsx", ".yaml", ".yml"):
            continue
        if p != wb and p.name.startswith(own):
            continue
        try:
            st = p.stat()
            key = (str(p.relative_to(Path(out_dir))) if p == wb else "settings: " + p.name if p == cfg
                   else "outlet_files/" + p.name if p.parent.name == "outlet_files" else p.name)
            sig[key] = [st.st_size, round(st.st_mtime, 3)]
        except OSError:
            pass
    return sig


def output_files(v, out_dir: Path) -> list:
    """Every file a full run writes for this week (those that exist), for the open-in-Office check.

    Why: this is the list checked against Office locks before anything is written.
    """
    import deck
    import tracker
    out_dir = Path(out_dir)
    files = [report_path(out_dir, v.week_end), outputs.consolidated_path(out_dir, v.week_end),
             deck.deck_path(out_dir, v.week_end), tracker.tracker_path(out_dir)]
    notes = out_dir / f"notes_{v.week_end:%Y%m%d}"
    if notes.exists():
        files += sorted(notes.glob("*.docx"))
    return [f for f in files if f.exists()]


def open_files(paths) -> list:
    """The outputs that Excel, Word or PowerPoint has open (so they mustn't be overwritten).

    Why also scan for owner files: Word shortens the ~$ owner-file name for long document names, so a lock can't
    always be detected by trying the file itself.
    """
    hits = [p for p in paths if locked(p)]
    for d in {Path(p).parent for p in paths}:                 # Word shortens the owner file of long names
        for owner in d.glob("~$*"):
            tail = owner.name[2:]
            hits += [p for p in paths if Path(p).parent == d and Path(p).name.endswith(tail) and p not in hits]
    return hits


def refuse_if_open(paths):
    """Stop before writing anything if any output is open in Office, naming the files. Without this, the workbook
    could be rebuilt while the deck failed to save, leaving outputs that disagree. All or nothing is the safer
    failure.
    """
    hits = open_files(paths)
    if hits:
        names = ", ".join(Path(p).name for p in hits[:4]) + (" and others" if len(hits) > 4 else "")
        raise PermissionError(f"{names} {'is' if len(hits) == 1 else 'are'} open in Excel, Word or PowerPoint. "
                              f"Close {'it' if len(hits) == 1 else 'them'}, then try again (nothing was changed).")


def full_run(folder: Path, week: dt.date, out_dir: Path, progress=None, decisions: dict | None = None):
    """Validate, then rebuild everything that depends on the results: exceptions report, consolidated workbook,
    outlet notes, flash deck and follow-up tracker. Refuses before changing anything if one of them is open in
    Office. Returns (validator, report path, follow-up summary or None)."""
    folder, out_dir = Path(folder), Path(out_dir)
    tick = progress or (lambda d, n, msg: None)

    class _V:                                                  # just enough to list this week's output files
        """A stand-in with just a week, so the open-in-Office check can list this week's output paths before the
        validator has run.
        """
        week_end = week
    refuse_if_open(output_files(_V, out_dir))
    v, report = run_validation(folder, week, out_dir, lambda d, n, m: tick(d, n + 4, m), decisions=decisions)
    n = len(v.files) + 4
    for i, k in enumerate(OUTPUT_KINDS):
        tick(n - 4 + i, n, f"Rebuilding the {'consolidated workbook' if k == 'workbook' else 'outlet notes' if k == 'notes' else 'flash deck'}...")
        build_output(k, v, folder, out_dir)
    tick(n - 1, n, "Updating the follow-up tracker...")
    try:
        fu = follow_up(v, folder, out_dir)
    except Exception:                                          # the tracker must never stop the week's results
        log.error("Follow-up tracker failed", exc_info=True)
        fu = None
    write_stamp(v, folder, out_dir)
    tick(n, n, "Done")
    log.info("Run %s: workbook, notes, deck and tracker rebuilt from these results", v.run_id)
    return v, report, fu


def write_stamp(v, folder: Path, out_dir: Path) -> None:
    """Record which run built the outputs, when, and the input signature at that moment. outputs_current compares
    this with the folder later to decide whether anything is out of date.
    """
    import json
    data = {"run_id": v.run_id, "week_end": f"{v.week_end:%Y-%m-%d}", "built": list(OUTPUT_KINDS),
            "at": dt.datetime.now().replace(microsecond=0).isoformat(" "),
            "inputs": input_signature(folder, out_dir, v.week_end)}
    stamp_path(out_dir, v.week_end).write_text(json.dumps(data, indent=1), encoding="utf-8")


def outputs_current(v, folder: Path, out_dir: Path) -> tuple[bool, str]:
    """(True, "") if this week's outputs were built from these results and no input has changed since;
    otherwise (False, what changed), in words HQ can act on."""
    import json
    if v is None:
        return False, "nothing validated yet"
    try:
        data = json.loads(stamp_path(out_dir, v.week_end).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False, "the outputs haven't been built from these results"
    if data.get("run_id") != v.run_id:
        return False, "the outputs were built from an earlier run"
    now, then = input_signature(folder, out_dir, v.week_end), data.get("inputs", {})
    changed = sorted(k for k in set(now) | set(then) if now.get(k) != then.get(k))
    if changed:
        names = ", ".join(Path(k).name for k in changed[:3]) + (" and others" if len(changed) > 3 else "")
        return False, f"{names} changed since the last run"
    return True, ""
