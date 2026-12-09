"""
gui_logic.py - everything the app window needs that isn't drawing the window.

Kept apart from app.py so it can be unit-tested without a screen (tests/test_gui_logic.py):
  * check_inputs     - which input files are present, in plain words, before a run
  * available_weeks  - the reporting weeks found in the folder (from the outlet filenames)
  * thresholds       - read, validate and save the thresholds in config.yaml, keeping its comments
  * summarise        - the numbers on the Summary tab
  * run_validation   - one validation run plus the exceptions report, with a progress callback
"""

from __future__ import annotations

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


def run_validation(folder: Path, week: dt.date, out_dir: Path, progress=None):
    """One run: validate (applying HQ's decisions from this week's consolidated workbook, if there is one),
    then write the exceptions report. Returns (validator, report path)."""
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
