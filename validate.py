"""
validate.py - validator for the branch report consolidator (Kopi & Co is the demo setup).

Reads every outlet workbook for one reporting week, checks it against the rules in
config.yaml, joins it with the POS export and the masters, and returns:
  * exceptions  - one record per problem (file, sheet, Excel row, error #, severity, detail)
  * file status - OK / Provisional / Blocking for each outlet file
  * clean rows  - wastage and manpower rows that may be counted (held rows excluded)

Severity rule (locked 23 Nov):
  Blocking        - the whole file can't be trusted -> nothing from it is consolidated
  Held for review - one value would distort a KPI -> row kept and shown, but not counted
  Warning         - data valid but unusual -> counted and flagged

Usage
-----
  python validate.py --in timing_test_kit --week-end 2026-11-22 --outlets KC03,KC11,KC18,KC22,KC27
  python validate.py --in sample_data --week-end 2026-11-22

Libraries
---------
  openpyxl : reads the workbooks cell by cell, so a quantity typed as "2kg" stays visible as text
             instead of being silently coerced (pandas would turn the whole column to object/NaN).
  PyYAML   : config.yaml holds every column name, allowed value, threshold and severity.
  re       : the filename rule (#1), reused from the class scan_by_prefix pattern.
"""

from __future__ import annotations

import argparse
import datetime as dt
import getpass
import hashlib
import logging
import re
import sys
import statistics
import time
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

# Packaged as a Windows .exe (PyInstaller), the app lives next to its config.yaml and examples, which stay
# outside the .exe so HQ can still edit the rules.
HERE = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
# The example data sits beside the code in the repository and the packaged app (examples/), and in data/examples/
# in the course submission layout (src/, data/, ...). Every module asks for EXAMPLES, so the same code runs from
# either layout without edits.
EXAMPLES = HERE / "examples" if (HERE / "examples").is_dir() or not (HERE.parent / "data" / "examples").is_dir() \
    else HERE.parent / "data" / "examples"
APP_VERSION = "1.2.2"
# HQ inputs besides the outlet files, recorded (with a content fingerprint) for every run
HQ_INPUTS = ("item_master.xlsx", "outlet_master.xlsx", "recipes.xlsx", "POS_export_*.xlsx", "POS_items_*.xlsx",
             "targets.xlsx")
NEXT_STEP_26 = ("Next step for HQ: this file is left out of the totals. Check that it opens and uses the "
                "current template, then ask the outlet to resend it. If the resent file fails too, send it "
                "with this run's log (logs/app_<date>.log, run {run}) to the app's maintainer.")


@dataclass
class Exception_:
    """One finding: which file, outlet, sheet and Excel row, which rule (error number), its severity and a
    plain-words detail. Severity comes from config.yaml, not from code, so HQ can decide how strict a rule is.
    'resolution' records what HQ decided on a held row, so the decision travels with the finding into the
    workbook, the notes and the log. Named with a trailing underscore to avoid shadowing Python's built-in
    Exception.
    """
    file: str
    outlet: str
    sheet: str           # "(file)" for file-level errors
    row: int | None      # Excel row number for row-level errors
    error: int
    severity: str
    detail: str
    resolution: str = ""  # HQ decision on a held row: "Accepted by HQ", "Rejected by HQ", or a note why not


RESOLVED = ("Accepted by HQ", "Rejected by HQ")


def file_sha256(path: Path) -> str:
    """Content fingerprint of an input file: proves exactly which version a run checked.

    Why: if an outlet resends a file with the same name, the size and date may barely change, but the
    fingerprint will. The run details can therefore prove which version of each file a result came from.
    """
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


_BUILD: dict = {}


def build_hash() -> str:
    """SHA-256 of the running .exe, recorded with every run so each report can be traced to the exact build
    that produced it. This is traceability, not a security check: a tampered .exe could report any value.
    To check a download is genuine, compute the hash yourself and compare it with SHA256SUMS.txt on the
    release page (README: Verify your download)."""
    if "hash" not in _BUILD:
        if getattr(sys, "frozen", False):
            try:
                _BUILD["hash"] = file_sha256(Path(sys.executable))
            except OSError as e:
                _BUILD["hash"] = f"unreadable: {e}"
        else:
            _BUILD["hash"] = "not a packaged build (running from source)"
    return _BUILD["hash"]


def run_user() -> str:
    """Who ran the app (the Windows or Linux login), for the run header and the decision log.

    Why: accountability. Every result and decision is tied to a named login rather than to 'the app'.
    """
    try:
        return getpass.getuser()
    except Exception:
        return "unknown"


def fingerprint(row: dict) -> str:
    """Short hash of a row's values. An HQ decision is applied only if the row still has the same values,
    so a decision can't land on the wrong row after an outlet resubmits a corrected file."""
    text = "|".join(f"{k}={row[k]!r}" for k in sorted(row) if not str(k).startswith("_"))
    return hashlib.sha1(text.encode("utf-8")).hexdigest()[:12]


@dataclass
class OutletFile:
    """Everything read from one outlet's workbook: its Cover details, the rows of each sheet (each tagged with its
    Excel row number and whether it is held), its status, and the branch's own submission time. 'skip_content'
    marks a structurally broken file whose rows must not be read at all, because a renamed column or missing
    sheet means the values can't be trusted.
    """
    path: Path
    outlet: str = ""
    cover_week: dt.date | None = None
    template_version: str = ""
    wastage: list[dict] = field(default_factory=list)    # each row carries "_row" and "_held"
    manpower: list[dict] = field(default_factory=list)
    stock: list[dict] = field(default_factory=list)      # Tier 2 Stock take
    incidents: list[dict] = field(default_factory=list)  # Tier 3 Incidents
    status: str = "OK"
    submitted: object = None                             # Cover "Submitted on", used by the follow-up tracker
    skip_content: bool = False                           # structural Blocking: don't check rows


log = logging.getLogger("kopi")       # the GUI shows these messages and writes them to logs/


DEFAULTS = {
    "submission": {"deadline_day": "Monday", "deadline_time": "12:00", "resend_within_days": 2,
                   "received_time": "cover"},
    "email": {"email_mode": "auto", "hq_name": "{company} HQ", "draft_for_ok": True, "auto_send_ok": True, "subjects": {}, "bodies": {}},
}
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def deadline(cfg: dict, week_end: dt.date) -> dt.datetime:
    """When this week's files are due: the configured day after the Sunday the week ends, at the configured time.

    Why from settings: each chain sets its own deadline (Monday 12:00 in both examples), in config.yaml or on
    the Settings tab, so changing it never needs a code change.
    """
    sub = cfg["submission"]
    days = WEEKDAYS.index(str(sub["deadline_day"]).strip().capitalize()) + 1     # Monday -> 1 ... Sunday -> 7
    hh, mm = (int(x) for x in str(sub["deadline_time"]).strip().split(":"))
    return dt.datetime.combine(week_end + dt.timedelta(days=days), dt.time(hh, mm))


def config_path(folder: Path | None = None) -> Path:
    """The rules for a folder: its own config.yaml if it has one (a ready-made setup such as the mini-mart
    example carries its rules with its data), otherwise the app's main config.yaml."""
    if folder is not None and (Path(folder) / "config.yaml").is_file():
        return Path(folder) / "config.yaml"
    return HERE / "config.yaml"


def load_config(folder: Path | None = None) -> dict:
    """Read the settings that drive every rule: thresholds, severities, sheet and column names, allowed values, the
    email wording. Anything missing from an older config.yaml is filled in from DEFAULTS, so upgrading the app
    never breaks a chain's settings file. Keys come back from YAML as text and are turned into rule numbers
    here, once.
    """
    cfg = yaml.safe_load(config_path(folder).read_text(encoding="utf-8"))
    cfg.setdefault("file_prefix", "OPS")
    for key, defaults in DEFAULTS.items():               # older config files: fill in the newer settings
        cfg[key] = {**defaults, **(cfg.get(key) or {})}
    cfg["severity"] = {int(k): v for k, v in cfg["severity"].items()}
    cfg["error_names"] = {int(k): v for k, v in (cfg.get("error_names") or {}).items()}
    return cfg


def as_date(v) -> dt.date | None:
    """openpyxl returns datetimes for date cells; anything else is treated as missing.

    Why so strict: a date typed as text ('3/11') could mean two different days, so it is never parsed and
    guessed. The row is held instead, and the branch is asked to fix it.
    """
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def is_num(v) -> bool:
    """A real number (bool is excluded: Excel TRUE would otherwise count as 1; NaN/inf too)."""
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v == v and abs(v) != float("inf")


def pct(x: float) -> float:
    """Percentages are compared as reported (2 dp) so float noise like 35.000000000000004 can't flip a rule."""
    return round(x, 2)


def read_table(ws) -> tuple[list[str], list[dict]]:
    """Header row + rows as dicts keyed by header. Rows that are entirely empty are skipped.

    Why by header: columns are found by name, not position, so a branch inserting a column doesn't shift every
    value into the wrong field.
    """
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    out = []
    for i, r in enumerate(rows[1:], start=2):
        if all(v is None for v in r):
            continue
        d = dict(zip(headers, r))
        d["_row"], d["_held"] = i, False
        out.append(d)
    return headers, out

_TABLES: dict = {}


def hq_table(path: Path, sheet: str | None = None) -> tuple[list, list[dict]]:
    """read_table for HQ's own files (POS exports, masters, recipes), cached by size and modified time: the
    follow-up tracker and the trend charts re-validate earlier weeks, and the POS item export alone takes
    seconds to read. A changed file is read again. Callers must not change the rows they get."""
    st = Path(path).stat()
    key = (str(path), sheet, st.st_size, st.st_mtime)
    if key not in _TABLES:
        wb = load_workbook(path, read_only=True)
        try:
            _TABLES[key] = read_table(wb[sheet] if sheet else wb.active)
        finally:
            wb.close()
        if len(_TABLES) > 64:
            _TABLES.pop(next(iter(_TABLES)))
    return _TABLES[key]



class Validator:
    """Checks one week of outlet files and produces the findings, statuses and figures everything else uses. The
    order is fixed: find the files and record them, check each file's structure and rows, apply HQ's decisions,
    cross-check against the till and between outlets, then set the statuses. Each step relies on the one before.
    One object holds the whole run, so the workbook, notes, deck and emails all come from identical results.
    Every run records its version, settings fingerprint, user and inputs for audit.
    """
    def __init__(self, folder: Path, week_end: dt.date, scope: set[str] | None = None,
                 decisions: dict | None = None):
        """decisions: {(file name, sheet, Excel row): ("Accept" | "Reject", row fingerprint)} from HQ's
        previous consolidated workbook (outputs.read_decisions)."""
        self.cfg = load_config(folder)
        # run identity: which app version and which settings produced this result, run by whom
        self.config_file = config_path(folder)
        self.config_hash = file_sha256(self.config_file)[:12]
        self.user = run_user()
        self.run_id = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        self.started: dt.datetime | None = None
        self.duration: float | None = None
        self.inputs: list[dict] = []          # every file this run read, with size, time and SHA-256
        self.decision_log: list[dict] = []    # every HQ decision read, and what happened to it
        self.decisions = decisions or {}
        self.folder, self.week_end, self.scope = folder, week_end, scope
        self.week = {week_end - dt.timedelta(days=d) for d in range(7)}
        self.exceptions: list[Exception_] = []
        self.files: list[OutletFile] = []
        self.items = self._load_master("item_master.xlsx", "Item code")
        self.outlets = self._load_master("outlet_master.xlsx", "Outlet code")
        self.pos = self._load_pos()
        # Tier 2 switches on when HQ's recipe master and product-mix export are in the folder
        self.tier2 = (folder / "recipes.xlsx").exists() and any(folder.glob("POS_items_*.xlsx"))
        if self.tier2:
            self.recipes, self.mix = self._load_recipes(), self._load_mix()
        # Tier 3 rides with Tier 2: both belong to the full five-sheet template. (The timing-test kit used
        # a reduced Tier 1 template with three sheets.)
        self.tier3 = self.tier2

    # ---------- inputs HQ already holds ----------
    def _load_master(self, name: str, key: str) -> dict:
        """Read an HQ master (outlets or items) as {code: row}, through the shared cache so a master is read once
        per change.
        """
        _, rows = hq_table(self.folder / name)
        return {r[key]: r for r in rows}

    def _load_pos(self) -> dict[tuple[str, dt.date], float]:
        """POS export(s) in the folder -> {(outlet, date): net sales} for the run week only.

        Why only the run week: the export may cover more days, and counting a neighbouring week's sales would
        overstate this week's ratios.
        """
        pos = {}
        for p in self.folder.glob("POS_export_*.xlsx"):
            _, rows = hq_table(p)
            for r in rows:
                d = as_date(r["Date"])
                if d in self.week:
                    pos[(r["Outlet code"], d)] = pos.get((r["Outlet code"], d), 0) + float(r["Net sales (S$)"])
        return pos

    def _load_recipes(self) -> dict[str, list[tuple[str, float, str]]]:
        """Read recipes.xlsx as {menu code: [(item code, quantity, unit), ...]}, for the theoretical-usage side of
        the stock check.
        """
        _, rows = hq_table(self.folder / "recipes.xlsx", "Recipes")
        rec = {}
        for r in rows:
            rec.setdefault(r["Menu code"], []).append((r["Item code"], float(r["Quantity"]), r["Unit"]))
        return rec

    def _load_mix(self) -> dict[str, dict[str, tuple[str, float]]]:
        """Product mix for the run week -> {outlet: {menu code: (menu item, qty sold)}}.

        Why: the stock check needs how many of each menu item each outlet sold, to work out how much stock the
        recipes should have used.
        """
        mix = {}
        for p in self.folder.glob("POS_items_*.xlsx"):
            _, rows = hq_table(p)
            for r in rows:
                if as_date(r["Date"]) in self.week:
                    o = mix.setdefault(r["Outlet code"], {})
                    name, q = o.get(r["Menu code"], (r["Menu item"], 0))
                    o[r["Menu code"]] = (name, q + float(r["Quantity sold"]))
        return mix

    def theoretical(self, outlet: str) -> dict[str, float]:
        """Recipe quantity x items sold, converted to the stock unit (e.g. 18 g -> 0.018 kg).

        Why convert units: recipes are written in grams and millilitres, but stock is counted in kilograms and
        litres, so both sides of the comparison must be in the same unit.
        """
        conv = self.cfg["unit_conversions"]
        use = {}
        for code, (_, q) in self.mix.get(outlet, {}).items():
            for item, qty, unit in self.recipes.get(code, []):
                stock_unit, factor = conv[unit]
                assert stock_unit == self.items[item]["Unit"], f"{code}: recipe {unit} vs stock {stock_unit}"
                use[item] = use.get(item, 0.0) + q * qty * factor
        return use

    def flag(self, f: OutletFile | None, sheet: str, row: int | None, err: int, detail: str,
             file_name: str | None = None, outlet: str | None = None) -> None:
        """Record a finding. The severity is looked up from config.yaml at this one point, so a rule's strictness
        can never differ between places in the code.
        """
        self.exceptions.append(Exception_(file_name or (f.path.name if f else ""), outlet or (f.outlet if f else ""),
                                          sheet, row, err, self.cfg["severity"][err], detail))

    # ---------- 1. discovery: which files belong to this week (#1, #3) ----------
    def discover(self) -> None:
        """Find this week's files and decide which belong to whom. Well-named files are taken first, so a correctly
        named file wins over a stray copy. The outlet and week come from the Cover, not just the name. A second
        file for the same outlet and week is blocked as a duplicate (#3). A misnamed file is still matched to
        its outlet if its Cover says which (#1), so the outlet is told what to fix instead of being marked
        missing. A file for another week is ignored.
        """
        pattern = re.compile(self.cfg["filename_pattern"])
        seen: dict[tuple[str, dt.date], str] = {}
        candidates = sorted((self.folder / "outlet_files").glob("*.xlsx"),
                            key=lambda p: (pattern.match(p.name) is None, p.name))  # well-named files first
        for path in candidates:
            m = pattern.match(path.name)
            if m and m["week_end"] != f"{self.week_end:%Y%m%d}":
                continue                                            # another week's file
            f = OutletFile(path)
            if not self._open_cover(f):
                if m:                                               # unreadable but clearly this week's
                    self.files.append(f)
                continue
            if not m and f.cover_week not in self.week and f.cover_week != self.week_end:
                continue                                            # badly named file from another week
            key = (f.outlet, self.week_end)
            if key in seen:
                self.flag(f, "(file)", None, 3, f"Same outlet and week as {seen[key]}")
                f.status, f.skip_content = "Blocking", True
            elif not m:
                self.flag(f, "(file)", None, 1, f"File name does not follow {self.cfg['file_prefix']}-<Code>-<YYYYMMDD>.xlsx")
                f.status = "Blocking"
                seen[key] = path.name
            else:
                seen[key] = path.name
            if self.scope is None or f.outlet in self.scope:
                self.files.append(f)

    def _open_cover(self, f: OutletFile) -> bool:
        """Read the Cover sheet by label (column A) -> value (column B). False if unreadable.

        Why by label: the Cover is found by its labels, not by cell positions, so a branch moving a row doesn't
        break it. An unreadable workbook is blocked (#6), and the outlet code is recovered from the file name if
        possible, so the branch can still be told.
        """
        try:
            wb = load_workbook(f.path, read_only=False)
        except Exception as e:                                       # corrupt / not a workbook
            f.outlet = re.sub(r"\W.*", "", f.path.stem.replace(f"{self.cfg['file_prefix']}-", ""))[:4]
            self.flag(f, "(file)", None, 6, f"Workbook unreadable: {type(e).__name__}")
            f.status, f.skip_content = "Blocking", True
            return False
        f._wb = wb
        labels = {v: k for k, v in self.cfg["cover_labels"].items()}
        cover = {}
        if self.cfg["sheets"]["cover"] in wb.sheetnames:
            for a, b in wb[self.cfg["sheets"]["cover"]].iter_rows(min_col=1, max_col=2, values_only=True):
                if a in self.cfg["cover_labels"]:
                    cover[self.cfg["cover_labels"][a]] = b
        f.outlet = str(cover.get("outlet_code") or "")
        f.cover_week = as_date(cover.get("week_end"))
        f.template_version = str(cover.get("template_version") or "")
        f.submitted = cover.get("submitted_on")            # the branch's own Submitted on (date, or date and time)
        return True

    # ---------- 2. structure and content checks per file ----------
    def check_file(self, f: OutletFile) -> None:
        """Structure first, content second. Cover-level problems (wrong week #5, old template #4) are reported
        before sheet checks, so the branch sees the real cause even if a sheet is also missing. A structural
        failure stops row checks, because rows read from the wrong layout would produce false findings. Then
        each sheet's rows are checked, each step inside the safety net (_guard).
        """
        if f.skip_content or not hasattr(f, "_wb"):
            return
        wb, s = f._wb, self.cfg["sheets"]

        if f.cover_week != self.week_end:                     # Cover-level check first, so it is
            self.flag(f, "(file)", None, 5,                   # reported even if a sheet is missing
                      f"Cover week ending {f.cover_week} is not {self.week_end:%d %b %Y}")
            f.status = "Blocking"
        if f.template_version != self.cfg["template_version"]:  # Cover-level: report before #6
            self.flag(f, "(file)", None, 4, f"Template {f.template_version or '?'} "
                                            f"(expected {self.cfg['template_version']})")
            f.status, f.skip_content = "Blocking", True
        needed = (s["cover"], s["wastage"], s["manpower"]) + ((s["stock_take"],) if self.tier2 else ()) \
            + ((s["incidents"],) if self.tier3 else ())
        missing = [n for n in needed if n not in wb.sheetnames]
        if missing:
            self.flag(f, "(file)", None, 6, f"Sheet(s) missing: {', '.join(missing)}")
            f.status, f.skip_content = "Blocking", True
            return

        if f.skip_content:                                     # wrong template: rows can't be trusted
            return
        w_head, f.wastage = read_table(wb[s["wastage"]])
        m_head, f.manpower = read_table(wb[s["manpower"]])
        wrong = [c for c in self.cfg["wastage_columns"] if c not in w_head] + \
                [c for c in self.cfg["manpower_columns"] if c not in m_head]
        if self.tier2:
            s_head, f.stock = read_table(wb[s["stock_take"]])
            wrong += [c for c in self.cfg["stock_take_columns"] if c not in s_head]
        if self.tier3:
            i_head, f.incidents = read_table(wb[s["incidents"]])
            wrong += [c for c in self.cfg["incident_columns"] if c not in i_head]
        if wrong:                                              # right version label, wrong columns
            self.flag(f, "(file)", None, 4, f"Columns missing or renamed: {', '.join(wrong)}")
            f.status, f.skip_content = "Blocking", True
            return

        self._check_wastage(f)
        self._check_manpower(f)
        if self.tier2:
            self._check_stock(f)
        if self.tier3:
            self._check_incidents(f)

    def _check_wastage(self, f: OutletFile) -> None:
        """Row checks on wastage: unknown item (#7), quantity not a positive number (#8), reason missing or not in
        the list (#9), date outside the week (#10). Rows that can't be counted correctly (#7, #8, #10) are held
        rather than dropped or guessed: they stay out of the totals until HQ accepts or rejects them, so one
        typo never distorts the week and nothing is lost. A missing reason is a warning, because the cost is
        still right; the branch is asked to complete it.
        """
        sheet, allowed = self.cfg["sheets"]["wastage"], self.cfg["allowed_values"]["reason"]
        for r in f.wastage:
            qty, raw_d = r["Quantity"], r["Date"]
            d = as_date(raw_d)
            if r["Item code"] not in self.items:
                self.flag(f, sheet, r["_row"], 7, f"Item code {r['Item code']} not in item master")
                r["_held"] = True
            if not is_num(qty) or qty <= 0:
                self.flag(f, sheet, r["_row"], 8, f"Quantity {qty!r} is not a positive number")
                r["_held"] = True
            if r["Reason"] not in allowed:
                self.flag(f, sheet, r["_row"], 9, "Reason left blank" if r["Reason"] in (None, "")
                          else f"Reason {r['Reason']!r} is not in the allowed list")
            if d is None:                                      # safety net: text or blank where a date belongs
                self.flag(f, sheet, r["_row"], 25, f"Date {raw_d!r} is not a date")
                r["_held"] = True
            elif d not in self.week:
                self.flag(f, sheet, r["_row"], 10, f"Date {d:%d %b %Y} outside the reporting week")
                r["_held"] = True

    def _check_manpower(self, f: OutletFile) -> None:
        """Row checks on hours: an impossible shift length (#12), and rostered staff with no actual hours and no
        absence code (#13). A safety net first catches values that can't be read at all (not a date, not a
        number, unknown absence code) and holds those rows with the exact reason (#25), so nothing unreadable
        reaches the hours total.
        """
        sheet, max_h = self.cfg["sheets"]["manpower"], self.cfg["thresholds"]["max_daily_hours"]
        for r in f.manpower:
            h, ros, code = r["Actual hours"], r["Rostered hours"], r["Absence code"]
            bad = []                                           # safety net: values we can't interpret
            if as_date(r["Date"]) is None:
                bad.append(f"Date {r['Date']!r} is not a date")
            if h is not None and not is_num(h):
                bad.append(f"Actual hours {h!r} is not a number")
            if ros is not None and (not is_num(ros) or not 0 <= ros <= max_h):
                bad.append(f"Rostered hours {ros!r} is not a valid shift length")
            if code and code not in self.cfg["allowed_values"]["absence_code"]:
                bad.append(f"Absence code {code!r} is not in the allowed list")
            if bad:
                self.flag(f, sheet, r["_row"], 25, f"{r['Employee ID']}: " + "; ".join(bad))
                r["_held"] = True
                continue
            if as_date(r["Date"]) not in self.week:                # same rule as wastage dates
                self.flag(f, sheet, r["_row"], 10, f"{r['Employee ID']}: date {as_date(r['Date']):%d %b %Y} "
                                                   f"outside the reporting week")
                r["_held"] = True
                continue
            # #13: rostered but no hours (blank, or 0 on a rostered shift) and no reason given
            no_show = h is None or (h == 0 and is_num(ros) and ros > 0)
            if no_show and not code:
                self.flag(f, sheet, r["_row"], 13, f"{r['Employee ID']}: no actual hours and no absence code")
                r["_held"] = True
            elif is_num(h) and not 0 <= h <= max_h:
                self.flag(f, sheet, r["_row"], 12, f"{r['Employee ID']}: {h} hours is impossible")
                r["_held"] = True

    def _last_closing(self, outlet: str) -> dict[str, object] | None:
        """Last week's reported closing counts, from last week's file in the same folder (run history).

        Why from last week's file: the files themselves are the history, so no separate database has to be kept
        in step with them.
        """
        prev_week = self.week_end - dt.timedelta(days=7)
        prev = self.folder / "outlet_files" / f"{self.cfg['file_prefix']}-{outlet}-{prev_week:%Y%m%d}.xlsx"
        if not prev.exists():                                 # last week's file may have had a bad name (#1):
            prev = self._find_by_cover(outlet, prev_week)      # HQ still holds it, so find it by its Cover
        try:
            ws = load_workbook(prev, read_only=True)[self.cfg["sheets"]["stock_take"]]
        except Exception:
            return None                                       # no history: first week, or file missing
        _, rows = read_table(ws)
        return {r["Item code"]: r for r in rows}

    def _find_by_cover(self, outlet: str, week_end: dt.date) -> Path | None:
        """Find a misnamed file whose Cover says it is this outlet's report for this week. Used so a branch that
        only got the name wrong is told to rename the file, rather than being chased as missing. Files that
        already match the pattern, and Windows copies, are skipped: they are handled by discovery.
        """
        pattern = re.compile(self.cfg["filename_pattern"])
        for p in sorted((self.folder / "outlet_files").glob("*.xlsx")):
            if pattern.match(p.name) or " - Copy" in p.name:
                continue
            try:
                ws = load_workbook(p, read_only=True)[self.cfg["sheets"]["cover"]]
            except Exception:
                continue
            cover = {self.cfg["cover_labels"].get(a): b for a, b in ws.iter_rows(min_col=1, max_col=2, values_only=True)}
            if str(cover.get("outlet_code")) == outlet and as_date(cover.get("week_end")) == week_end:
                return p
        return None

    def _check_stock(self, f: OutletFile) -> None:
        """Row checks on the stock take: the opening must match last week's closing (#16), a closing count larger
        than opening plus received is impossible (#17), and every item must be counted (#18). Values that can't
        be read, or items missing from the sheet, are caught by the safety net (#25). An item whose last count
        was impossible is left out of the food-cost maths this week, because its opening figure inherits that
        error; it is not flagged again.
        """
        sheet, last = self.cfg["sheets"]["stock_take"], self._last_closing(f.outlet)
        impossible = lambda x: is_num(x["Opening qty"]) and is_num(x["Received qty"]) \
            and is_num(x["Closing counted qty"]) \
            and x["Closing counted qty"] > x["Opening qty"] + x["Received qty"] + 1e-6
        seen = set()
        for r in f.stock:
            code, o, rcv, c = r["Item code"], r["Opening qty"], r["Received qty"], r["Closing counted qty"]
            prev = (last or {}).get(code)
            # Last week's count was impossible (#17), so this week's opening inherits it: leave the item
            # out of the food-cost maths (not a new error - it was flagged last week).
            r["_skip_cost"] = bool(prev and impossible(prev))
            bad = []                                           # safety net
            if code not in self.items:
                bad.append(f"item code {code!r} not in item master")
            elif code in seen:
                bad.append(f"{code} appears more than once")
            seen.add(code)
            for col, v in (("Opening qty", o), ("Received qty", rcv)):
                if not is_num(v) or v < 0:
                    bad.append(f"{col} {v!r} is not a count")
            if c not in (None, "") and (not is_num(c) or c < 0):
                bad.append(f"Closing counted qty {c!r} is not a count")
            if bad:
                self.flag(f, sheet, r["_row"], 25, "; ".join(bad))
                r["_held"] = True
                continue
            if prev and is_num(prev["Closing counted qty"]) and abs(o - prev["Closing counted qty"]) > 1e-6:
                self.flag(f, sheet, r["_row"], 16, f"{code}: opening {o} vs last week's closing "
                                                   f"{prev['Closing counted qty']}")
                r["_held"] = True
            if c in (None, ""):
                self.flag(f, sheet, r["_row"], 18, f"{code} {r['Item name']}: closing count blank")
                r["_held"] = True
            elif c > o + rcv + 1e-6:
                self.flag(f, sheet, r["_row"], 17, f"{code}: closing {c} > opening {o} + received {rcv}")
                r["_held"] = True
        missing = sorted(set(self.items) - seen)
        if missing:                                            # a deleted row would silently drop out of the maths
            self.flag(f, "(file)", None, 25, f"Stock take has no row for {', '.join(missing[:5])}"
                                             + (f" and {len(missing) - 5} more" if len(missing) > 5 else ""))

    def _check_incidents(self, f: OutletFile) -> None:
        """Row checks on the incident log: a serious incident (severity 3) with no action is escalated (#20), and
        every food-safety incident is escalated (#21). Unreadable rows are held first by the safety net.
        Escalations are warnings, not blocks: the figures still count, but the area manager must be told.
        """
        sheet, allowed = self.cfg["sheets"]["incidents"], self.cfg["allowed_values"]
        for r in f.incidents:
            kind, sev, action, closed = r["Type"], r["Severity"], r["Action taken"], r["Closed (Y/N)"]
            d = as_date(r["Date"])
            bad = []                                           # safety net
            if d is None:
                bad.append(f"Date {r['Date']!r} is not a date")
            if kind not in allowed["incident_type"]:
                bad.append(f"Type {kind!r} is not in the allowed list")
            if not (is_num(sev) and sev in allowed["incident_severity"]):
                bad.append(f"Severity {sev!r} is not 1, 2 or 3")
            if closed not in allowed["incident_closed"]:
                bad.append(f"Closed {closed!r} is not Y or N")
            if bad:
                self.flag(f, sheet, r["_row"], 25, "; ".join(bad))
                r["_held"] = True
            elif d not in self.week:
                self.flag(f, sheet, r["_row"], 10, f"Date {d:%d %b %Y} outside the reporting week")
                r["_held"] = True
            # Escalations are read leniently, even on a row held above: a typo must never stop a serious
            # or food-safety incident reaching the area manager ("Food Safety ", "3" typed as text).
            serious = str(sev).strip() == "3" or (is_num(sev) and sev == 3)
            no_action = action is None or not str(action).strip()
            if serious and no_action:
                self.flag(f, sheet, r["_row"], 20, f"Severity 3 incident on {r['Date']:%d %b} with no action taken"
                          if d else "Severity 3 incident with no action taken")
            if "food" in str(kind).lower():
                self.flag(f, sheet, r["_row"], 21, f"Food-safety incident: {r['Description'] or '(no description)'}")

    def incident_counts(self, f: OutletFile) -> dict:
        """Incidents logged (excluding held rows), still open, and escalated, for the notes and the deck."""
        rows = [r for r in f.incidents if not r["_held"]]
        mine = [e for e in self.exceptions if e.file == f.path.name and e.error in (20, 21)]
        return {"incidents": len(rows), "open": sum(r["Closed (Y/N)"] == "N" for r in rows),
                "escalations": len(mine)}

    def food_cost(self, f: OutletFile) -> dict | None:
        """Actual vs theoretical usage at cost, counted rows only (held items left out of both sides).

        Why both sides: a held item is excluded from both actual and theoretical usage, so leaving a row out
        can't create a fake variance.
        """
        if not f.stock:
            return None
        cost = lambda code: float(self.items[code]["Unit cost (S$)"])
        theo, waste = self.theoretical(f.outlet), {}
        for r in f.wastage:
            if not r["_held"]:
                waste[r["Item code"]] = waste.get(r["Item code"], 0.0) + r["Quantity"]
        actual = t = w = 0.0
        for r in f.stock:
            if r["_held"] or r.get("_skip_cost") or r["Item code"] not in self.items:
                continue
            c = r["Item code"]
            actual += (r["Opening qty"] + r["Received qty"] - r["Closing counted qty"]) * cost(c)
            t += theo.get(c, 0.0) * cost(c)
            w += waste.get(c, 0.0) * cost(c)
        return {"actual": actual, "theoretical": t, "wastage": w, "unexplained": actual - t - w}

    # ---------- 3. checks that need POS or the whole chain ----------
    def sales(self, outlet: str) -> float:
        """The outlet's net sales for the week, from the POS export. The till, not the branch's own workbook, is
        the source of truth for sales, so wastage and productivity ratios can't be inflated by a typo in the
        branch's file.
        """
        return sum(v for (o, d), v in self.pos.items() if o == outlet)

    def wastage_cost(self, f: OutletFile) -> float:
        """Wastage cost at HQ's unit costs from the item master, counted rows only. Branches don't price their own
        wastage, so every outlet is priced the same way and held rows are kept out.
        """
        return sum(r["Quantity"] * float(self.items[r["Item code"]]["Unit cost (S$)"])
                   for r in f.wastage if not r["_held"])

    def hours(self, f: OutletFile) -> float:
        """Actual hours worked in the week, counted rows only. A blank actual counts as zero hours; that case is
        caught by #13.
        """
        return sum(r["Actual hours"] or 0 for r in f.manpower if not r["_held"])

    def cross_checks(self) -> None:
        """Checks that need more than one file or source. Per outlet: hours against till days (#14), wastage
        against sales (#11), food cost and unexplained usage (#19, #23). Then across outlets: sales per labour
        hour against the chain median (#15). The median is used so one extreme outlet can't hide others. Outlets
        with missing days are left out of #15, because their productivity can't be judged.
        """
        t = self.cfg["thresholds"]
        splh = {}
        for f in [f for f in self.files if not f.skip_content]:
            self._guard(f, "cross-checks", lambda f=f: self._cross_one(f, t, splh))
        live = [f for f in self.files if not f.skip_content]
        if splh:
            med = statistics.median(splh.values())
            for f in live:
                v = splh.get(f.outlet)
                if v and pct(abs(v - med) / med * 100) > t["splh_outlier_pct"]:
                    self.flag(f, "(file)", None, 15, f"Sales per labour hour S${v:.0f} vs chain median S${med:.0f}")

        # #24 menu items sold with no recipe (needs only POS + recipe master, so structural errors don't hide it)
        if self.tier2:
            first = {}
            for f in self.files:
                first.setdefault(f.outlet, f)
            for o, f in first.items():
                for code, (name, q) in sorted(self.mix.get(o, {}).items()):
                    if code not in self.recipes:
                        self.flag(f, "(file)", None, 24, f"POS sold {q:.0f} x {code} '{name}', which has no recipe")

        # #2 missing files and #22 POS vs master (outlet-level)
        submitted = {f.outlet for f in self.files}
        expected = set(self.outlets) if self.scope is None else self.scope
        for o in sorted(expected - submitted):
            self.flag(None, "(file)", None, 2, "Outlet sent no file this week",
                      file_name=f"{self.cfg['file_prefix']}-{o}-{self.week_end:%Y%m%d}.xlsx", outlet=o)
        for o in sorted({o for o, _ in self.pos} - set(self.outlets)):
            self.flag(None, "POS", None, 22, f"POS export contains outlet {o}, which is not in the outlet master",
                      file_name="(POS export)", outlet=o)

    def _cross_one(self, f: OutletFile, t: dict, splh: dict) -> None:
        """The cross-checks for one outlet, run inside the safety net. Days with till sales but no hours make the
        week's hours incomplete (#14); productivity is then not judged for that outlet, because a false outlier
        would accuse the branch wrongly.
        """
        sales = self.sales(f.outlet)
        days_with_hours = {as_date(r["Date"]) for r in f.manpower
                           if not r["_held"] and (r["Actual hours"] or 0) > 0}
        hours_incomplete = False
        for d in sorted(self.week):
            if self.pos.get((f.outlet, d), 0) > 0 and d not in days_with_hours:
                self.flag(f, "(file)", None, 14, f"No labour hours on {d:%a %d %b} although POS shows sales")
                hours_incomplete = True
        if sales and pct(100 * self.wastage_cost(f) / sales) > t["wastage_pct_of_sales_warn"]:
            self.flag(f, "(file)", None, 11,
                      f"Wastage {100 * self.wastage_cost(f) / sales:.2f}% of sales "
                      f"(threshold {t['wastage_pct_of_sales_warn']}%)")
        # Don't judge productivity on incomplete hours: a missing day (#14) inflates sales per
        # labour hour and would raise a false #15. Those outlets are already provisional.
        if self.hours(f) and not hours_incomplete:
            splh[f.outlet] = sales / self.hours(f)
        fc = self.food_cost(f) if self.tier2 else None
        if fc and sales:
            lo, hi = t["food_cost_band"]
            fcp = pct(100 * fc["actual"] / sales)
            if not lo <= fcp <= hi:
                self.flag(f, "(file)", None, 19, f"Actual food cost {fcp:.2f}% of sales is outside "
                                                 f"{lo}-{hi}%: check received quantities")
            u = pct(100 * fc["unexplained"] / sales)
            if abs(u) > t["unexplained_variance_pct"]:
                self.flag(f, "(file)", None, 23, f"Unexplained usage S${fc['unexplained']:,.0f} ({u:.2f}% of sales)"
                                                 f" = actual - recipes S${fc['theoretical']:,.0f}"
                                                 f" - logged wastage S${fc['wastage']:,.0f}")

    # ---------- 4. status ----------
    def set_status(self) -> None:
        """Decide each file's status from its findings. Any blocking finding blocks the file. If more than the
        configured share of any sheet's rows is held and still undecided, the file is blocked too: at that point
        the figures that would remain aren't representative. Otherwise any open held row makes the file
        Provisional. Rows HQ has already ruled on don't count towards the limit.
        """
        limit = self.cfg["thresholds"]["held_rows_escalate_pct"]
        for f in self.files:
            mine = [e for e in self.exceptions if e.file == f.path.name]
            if any(e.severity == "Blocking" for e in mine):
                f.status = "Blocking"
                continue
            # rows HQ has already ruled on don't count towards the 10% escalation
            for rows in (f.wastage, f.manpower, f.stock, f.incidents):
                open_holds = sum(r["_held"] and not r.get("_decision") for r in rows)
                if rows and pct(100 * open_holds / len(rows)) > limit:
                    f.status = "Blocking"
            if f.status != "Blocking" and any(e.severity == "Held for review" and e.resolution not in RESOLVED
                                              for e in mine):
                f.status = "Provisional"

    def _countable(self, attr: str, r: dict) -> bool:
        """Can an accepted held row be counted? Only if its values make sense as numbers: HQ can vouch for a
        17-hour shift or an out-of-week date, but not turn "2kg" or an unknown item into a cost."""
        if attr == "wastage":
            return r["Item code"] in self.items and is_num(r["Quantity"]) and r["Quantity"] > 0
        if attr == "manpower":
            h = r["Actual hours"]
            return h is None or (is_num(h) and h >= 0)
        if attr == "stock":
            return r["Item code"] in self.items and all(is_num(r[c]) and r[c] >= 0 for c in
                                                        ("Opening qty", "Received qty", "Closing counted qty"))
        if attr == "incidents":
            a = self.cfg["allowed_values"]
            return as_date(r["Date"]) is not None and r["Type"] in a["incident_type"] and \
                is_num(r["Severity"]) and r["Severity"] in a["incident_severity"]
        return False

    def apply_decisions(self) -> None:
        """HQ's Accept/Reject on held rows (the HQ decision column of the consolidated workbook). Every
        decision read is recorded in decision_log with what happened to it, so each one can be audited."""
        if not self.decisions:
            return
        sheets = {"wastage": "wastage", "manpower": "manpower", "stock": "stock_take", "incidents": "incidents"}
        applied, seen = 0, set()

        def record(fname, outlet, sheet, row, decision, outcome, level=logging.INFO):
            """Write one line to the decision log (shown in the workbook) and to the run log, so every HQ decision,
            and what happened to it, is traceable.
            """
            self.decision_log.append({"File": fname, "Outlet": outlet, "Sheet": sheet, "Row": row,
                                      "Decision": decision, "Outcome": outcome})
            log.log(level, "HQ decision: %s %s row %s -> %s: %s", fname, sheet, row, decision, outcome)

        for f in self.files:
            if f.skip_content:
                continue
            for attr, key in sheets.items():
                sheet = self.cfg["sheets"].get(key)
                for r in getattr(f, attr):
                    k = (f.path.name, sheet, r["_row"])
                    d = self.decisions.get(k)
                    if not d:
                        continue
                    seen.add(k)
                    decision, fp = d
                    if not r["_held"]:
                        record(f.path.name, f.outlet, sheet, r["_row"], decision, "Not needed: the row is no longer held")
                        continue
                    if fp and fp != fingerprint(r):
                        record(f.path.name, f.outlet, sheet, r["_row"], decision,
                               "Ignored: the outlet has changed this row since the decision", logging.WARNING)
                        continue
                    mine = [e for e in self.exceptions if e.file == f.path.name and e.sheet == sheet
                            and e.row == r["_row"] and e.severity == "Held for review"]
                    if decision == "Reject":
                        r["_decision"] = "Reject"
                        note = "Rejected by HQ"
                    elif self._countable(attr, r):
                        r["_held"], r["_accepted"], r["_decision"] = False, True, "Accept"
                        note = "Accepted by HQ"
                    else:
                        note = "Accept noted, but the value can't be counted: fix it at source"
                    for e in mine:
                        e.resolution = note
                    record(f.path.name, f.outlet, sheet, r["_row"], decision,
                           f"Applied: {note[0].lower()}{note[1:]}" if note.endswith("by HQ")
                           else "Not applied: the value can't be counted; the outlet must fix it")
                    applied += 1
        for k, (decision, _) in self.decisions.items():
            if k not in seen:
                record(k[0], "", k[1], k[2], decision, "Not applied: row not found this week, or its file is blocked")
        log.info("%d HQ decisions applied (%d read)", applied, len(self.decision_log))

    def _guard(self, f: OutletFile, step: str, fn) -> None:
        """Safety net #26: if any check crashes on a file, block that file and carry on with the others.

        Why: one malformed file must never stop 39 others from being checked. The crash is turned into a finding
        on that file, with the step that failed, so it is visible and fixable rather than silent.
        """
        try:
            fn()
        except Exception as e:                                 # deliberately broad: nothing may slip through
            self.flag(f, "(file)", None, 26, f"Validator failed during {step}: {type(e).__name__}: {e}. "
                                         + NEXT_STEP_26.format(run=self.run_id))
            f.status, f.skip_content = "Blocking", True

    def self_check(self) -> None:
        """Safety net #26: rules that must hold if the validator worked. A break means a bug in the validator
        (or input it never anticipated), so the file is blocked rather than trusted."""
        sheets = {"wastage": self.cfg["sheets"]["wastage"], "manpower": self.cfg["sheets"]["manpower"],
                  "stock": self.cfg["sheets"].get("stock_take"), "incidents": self.cfg["sheets"].get("incidents")}
        for f in self.files:
            if f.skip_content:
                continue
            mine = [e for e in self.exceptions if e.file == f.path.name]
            problems = []
            for attr, sheet in sheets.items():
                rows = getattr(f, attr)
                held = {r["_row"] for r in rows if r["_held"] or r.get("_accepted")}
                flagged = {e.row for e in mine if e.sheet == sheet and e.severity == "Held for review"}
                if held != flagged:                            # every held row has a reason, and vice versa
                    problems.append(f"{sheet}: rows {sorted(held ^ flagged)} held without a reason, or vice versa")
                if {e.row for e in mine if e.sheet == sheet} - {r["_row"] for r in rows}:
                    problems.append(f"{sheet}: an exception points at a row that does not exist")
            kpis = [self.wastage_cost(f), self.hours(f), self.sales(f.outlet)]
            if not all(is_num(k) and k >= 0 for k in kpis):
                problems.append(f"KPI out of range: {kpis}")
            if f.status == "OK" and any(e.severity != "Warning" and e.resolution not in RESOLVED for e in mine):
                problems.append("status OK despite Held/Blocking exceptions")
            if problems:
                self.flag(f, "(file)", None, 26, "Validator self-check failed: " + " | ".join(problems) + ". "
                          + NEXT_STEP_26.format(run=self.run_id))
                f.status = "Blocking"

    def run(self, progress=None) -> "Validator":
        """progress(done, total, message), if given, is called as the run moves on (the GUI's progress bar).

        Why this order: each step depends on the one before. Inputs are recorded as soon as the files are found,
        so the audit trail exists even if a later step fails. HQ's decisions are applied after the row checks,
        which create the held rows they decide on, and before the statuses are set, so an accepted row can lift
        a file from Provisional to OK in the same run. A final self-check confirms the results are consistent
        before anything is built from them.
        """
        tick = progress or (lambda *a: None)
        self.started, t0 = dt.datetime.now(), time.perf_counter()
        self.run_id = f"{self.started:%Y%m%d-%H%M%S}"
        log.info("Run %s | app v%s | build %s | settings %s (fingerprint %s) | run by %s", self.run_id,
                 APP_VERSION, build_hash(), self.config_file, self.config_hash, self.user)
        log.info("Week ending %s: reading %s", f"{self.week_end:%d %b %Y}", self.folder)
        self.discover()
        self.record_inputs()
        n = len(self.files)
        log.info("%d outlet files found for this week; Tier 2/3 checks %s", n, "on" if self.tier2 else "off")
        for i, f in enumerate(self.files, 1):
            tick(i - 1, n + 1, f"Checking {f.path.name}")
            self._guard(f, "file checks", lambda f=f: self.check_file(f))
        self.apply_decisions()
        tick(n, n + 1, "Cross-checks against POS and the chain")
        self.cross_checks()
        self.set_status()
        self.self_check()
        counts = {s: sum(f.status == s for f in self.files) for s in ("OK", "Provisional", "Blocking")}
        log.info("Done: %d exceptions; %d OK, %d provisional, %d blocking", len(self.exceptions),
                 counts["OK"], counts["Provisional"], counts["Blocking"])
        for e in self.exceptions:
            if e.error == 26:
                log.error("%s: %s", e.file, e.detail)
        self.log_outlets()
        self.duration = time.perf_counter() - t0
        log.info("Run %s finished in %.1f s", self.run_id, self.duration)
        tick(n + 1, n + 1, "Done")
        return self

    def record_inputs(self) -> None:
        """Size, modified time and SHA-256 of every file this run reads: the outlet files and HQ's inputs.

        Why: an auditor can confirm, file by file, exactly what was read, even months later.
        """
        paths = [(f.path, "Outlet file", f.outlet) for f in self.files]
        for pat in HQ_INPUTS:
            paths += [(p, "HQ input", "") for p in sorted(self.folder.glob(pat))]
        self.inputs = []
        for p, role, outlet in paths:
            try:
                st = p.stat()
                self.inputs.append({"File": p.name, "Role": role, "Outlet": outlet, "Bytes": st.st_size,
                                    "Modified": dt.datetime.fromtimestamp(st.st_mtime).replace(microsecond=0),
                                    "SHA-256": file_sha256(p)})
            except OSError as e:                              # unreadable: #6 will block it; note it here too
                self.inputs.append({"File": p.name, "Role": role, "Outlet": outlet, "Bytes": None,
                                    "Modified": None, "SHA-256": f"unreadable: {e}"})
        combined = hashlib.sha256("".join(i["SHA-256"] for i in self.inputs).encode()).hexdigest()[:12]
        log.info("Inputs: %d files (%d outlet files), combined fingerprint %s", len(self.inputs),
                 len(self.files), combined)

    def log_outlets(self) -> None:
        """One line per outlet file (and per missing outlet): its status and which rules it broke. Skipped when
        the log has been quietened (earlier weeks re-validated for trends), so only this week's run is listed."""
        if log.getEffectiveLevel() > logging.INFO:
            return
        for f in sorted(self.files, key=lambda f: (f.outlet, f.path.name)):
            mine = [e.error for e in self.exceptions if e.file == f.path.name]
            rules = ", ".join(f"#{n}x{mine.count(n)}" if mine.count(n) > 1 else f"#{n}" for n in sorted(set(mine)))
            log.log(logging.WARNING if f.status == "Blocking" else logging.INFO, "%s %s: %s%s", f.outlet,
                    f.path.name, f.status, f" ({rules})" if rules else "")
        for e in sorted((e for e in self.exceptions if e.error == 2), key=lambda e: e.outlet):
            log.warning("%s: Missing (#2)", e.outlet)

    def status_table(self) -> tuple[list[str], list[list]]:
        """One row per outlet file: status and KPIs. Shared by the report and the app's Outlet status tab.

        Why shared: the app and the report show the same table, so they can't disagree.
        """
        head = ["File", "Outlet", "Status", "Net sales (S$)", "Wastage counted (S$)", "Actual hours"]
        if self.tier2:
            head += ["Theoretical food cost %", "Actual food cost %", "Unexplained variance (S$)"]
        if self.tier3:
            head += ["Incidents", "Open incidents", "Escalations"]
        rows = []
        for f in self.files:
            live = not f.skip_content
            sales = self.sales(f.outlet)
            row = [f.path.name, f.outlet, f.status, round(sales, 2),
                   round(self.wastage_cost(f), 2) if live else None, self.hours(f) if live else None]
            if self.tier2:
                fc = self.food_cost(f) if live else None
                row += ([round(100 * fc["theoretical"] / sales, 2), round(100 * fc["actual"] / sales, 2),
                         round(fc["unexplained"], 2)] if fc and sales else [None] * 3)
            if self.tier3:
                ic = self.incident_counts(f) if live else None
                row += [ic["incidents"], ic["open"], ic["escalations"]] if ic else [None] * 3
            rows.append(row)
        return head, rows

    # ---------- 5. output ----------
    def write_report(self, path: Path) -> None:
        """Exceptions + file status. (The highlighted consolidated workbook is the outputs module.)

        Why a separate report: it is the quick, rule-by-rule list HQ can send or file, while the consolidated
        workbook is where HQ works.
        """
        fills = {"Blocking": "F8CBAD", "Held for review": "FFE699", "Warning": "FFF2CC"}
        wb = Workbook()
        ws = wb.active
        ws.title = "Exceptions"
        ws.append(["File", "Outlet", "Sheet", "Excel row", "Error #", "Error", "Severity", "Escalate to", "Detail",
                   "HQ decision"])
        escalate = {int(k): v for k, v in (self.cfg.get("escalate_to") or {}).items()}
        for e in sorted(self.exceptions, key=lambda e: (e.outlet, e.error)):
            ws.append([e.file, e.outlet, e.sheet, e.row, e.error, self.cfg["error_names"].get(e.error), e.severity,
                       escalate.get(e.error), e.detail, e.resolution or None])
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor=fills[e.severity])
        st = wb.create_sheet("File status")
        head, rows = self.status_table()
        for row in [head] + rows:
            st.append(row)
        for s in (ws, st):
            for c in s[1]:
                c.font = Font(bold=True)
        wb.save(path)


def main() -> None:
    """Command line: validate one week of a data folder (optionally a few outlets, as for a pilot) and write the
    exceptions report. This lets the rules run without the GUI, for testing and scripting.
    """
    ap = argparse.ArgumentParser(description="Validate one week of outlet reports (Tier 1, Tier 2 stock take, Tier 3 incidents)")
    ap.add_argument("--in", dest="folder", type=Path, required=True)
    ap.add_argument("--week-end", type=dt.date.fromisoformat, required=True)
    ap.add_argument("--outlets", help="comma-separated outlet codes to limit the run (e.g. a pilot)")
    ap.add_argument("--report", type=Path, default=None)
    a = ap.parse_args()
    v = Validator(a.folder, a.week_end, set(a.outlets.split(",")) if a.outlets else None).run()
    out = a.report or a.folder / f"exceptions_{a.week_end:%Y%m%d}.xlsx"
    v.write_report(out)
    counts = {s: sum(f.status == s for f in v.files) for s in ("OK", "Provisional", "Blocking")}
    print(f"{len(v.files)} files, {len(v.exceptions)} exceptions, status {counts} -> {out}")


if __name__ == "__main__":
    main()
