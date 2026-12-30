"""
insights.py - targets, trends and charts for each branch's weekly note (v1.1).

What it adds to the note, and who decides what:
  - Targets are HQ's. The app PROPOSES one per branch and measure (the branch's own average over the last 8 weeks,
    shown in grey in targets.xlsx); HQ types the target it wants in the column next to it. Only HQ's entries are
    used. Every run fingerprints targets.xlsx and logs what changed since the last run.
  - This week: the branch's figure, the chain median, the branch's quarter (no league table) and its target.
  - Trend: the branch's last 8 weeks against the chain median and its target, with a plain-words direction once
    there are at least 4 usable weeks. Weeks whose file was missing or blocked are gaps, never zeros.
  - Nothing here changes a status, a total or an exception: these are feedback, not rules.

Speed: rebuilding 8 weeks means re-checking ~300 files, so each week's branch figures are cached in the data
folder (_history/). A cache entry is only used while every file it was built from is byte-for-byte the same
(SHA-256) and the settings are unchanged; otherwise the week is checked again.

Libraries
---------
  matplotlib : draws the two charts as PNG pictures for Word (python-docx can't make native Word charts).
  openpyxl   : reads and writes targets.xlsx.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import logging
import math
import statistics
from pathlib import Path

import validate

log = logging.getLogger("kopi")

WEEKS = 8                       # weeks of history in the note and behind the suggested targets
MIN_TREND_WEEKS = 4             # fewer usable weeks than this: no direction is claimed
TARGETS_FILE = "targets.xlsx"
CACHE_DIR = "_history"

# key, label, unit, better, plausible range for a target, needs Tier 2
MEASURES = [
    ("wastage_pct", "Wastage, % of sales", "%", "low", (0.0, 50.0), False),
    ("splh", "Sales per labour hour", "S$", "high", (1.0, 1000.0), False),
    ("act_fc", "Actual food cost, % of sales", "%", "low", (1.0, 100.0), True),
]
SHORT = {"wastage_pct": "Wastage (% of sales)", "splh": "Sales per labour hour (S$)",
         "act_fc": "Food cost (% of sales)"}


def measures(v) -> list[tuple]:
    """The measures that apply to this data set. Food cost and unexplained stock need the stock-take sheets (Tier
    2), so they are left out for a chain without them, rather than shown as blanks.
    """
    return [m for m in MEASURES if v.tier2 or not m[5]]


def fmt(x, unit: str) -> str:
    """Format a figure for the notes, emails and targets sheet: '-' when there is no value, so a missing week never
    reads as zero, money to the cent and percentages to two decimals.
    """
    if x is None:
        return "-"
    return f"S${x:,.2f}" if unit == "S$" else f"{x:.2f}%"


# ---------- history (cached, fingerprinted) ----------
def _week_fingerprint(folder: Path, week: dt.date) -> str:
    """A fingerprint of everything that decides a week's figures: the app version, the settings file, that week's
    outlet files and HQ's input files (SHA-256 of each). Targets are left out because they don't change a week's
    figures. If any of these changes, the cached figures for that week are recomputed, so the trend in a note
    can't show stale numbers.
    """
    folder = Path(folder)
    h = hashlib.sha256(validate.APP_VERSION.encode())
    cfg = folder / "config.yaml" if (folder / "config.yaml").exists() else validate.HERE / "config.yaml"
    paths = [cfg] + sorted((folder / "outlet_files").glob(f"*{week:%Y%m%d}*.xlsx"))
    for pat in validate.HQ_INPUTS:
        if pat != TARGETS_FILE:                          # targets don't change a week's figures
            paths += sorted(folder.glob(pat))
    for p in paths:
        h.update(p.name.encode())
        h.update(validate.file_sha256(p).encode())
    return h.hexdigest()


def week_kpis(folder: Path, week: dt.date) -> list[dict]:
    """Every branch's figures for one earlier week (as checked then, no HQ decisions), from the cache if valid.

    Why a cache: the notes need eight weeks of history, and re-validating 40 outlets for seven earlier weeks on
    every run would take minutes. The cache is trusted only while the fingerprint of every input still matches.
    Earlier weeks are shown as checked at the time, without later HQ decisions, so a past week's figures don't
    shift.
    """
    import outputs
    folder = Path(folder)
    cache = folder / CACHE_DIR / f"kpis_{week:%Y%m%d}.json"
    fp = _week_fingerprint(folder, week)
    try:
        saved = json.loads(cache.read_text(encoding="utf-8"))
        if saved.get("fingerprint") == fp and "chain" in saved:
            _CHAIN[(str(folder), week)] = saved["chain"]
            return saved["rows"]
    except (OSError, ValueError, KeyError):
        pass
    level = log.level
    log.setLevel(logging.WARNING)                       # keep the log about this week's run
    try:
        past = validate.Validator(folder, week).run()
    finally:
        log.setLevel(level)
    flagged = {e.outlet for e in past.exceptions}
    rows = outputs.outlet_kpis(past)
    for k in rows:                                      # a week any rule flagged is no guide to the usual level
        k["clean"] = k["code"] not in flagged
    chain = outputs.chain_kpis(past)
    try:
        cache.parent.mkdir(exist_ok=True)
        cache.write_text(json.dumps({"fingerprint": fp, "week": f"{week:%Y-%m-%d}", "rows": rows, "chain": chain},
                                    default=str), encoding="utf-8")
    except OSError:
        pass                                            # read-only folder: just slower next time
    _CHAIN[(str(folder), week)] = chain
    return rows


_CHAIN: dict = {}


def week_chain(folder: Path, week: dt.date) -> dict:
    """Chain KPIs for an earlier week, from the same fingerprinted cache as week_kpis.

    Why: the trend slide in the deck needs chain figures for earlier weeks. They are read from the same
    fingerprinted cache as the outlet figures, so both always agree.
    """
    chain = dict(_week_chain(folder, week))
    if isinstance(chain.get("week"), str):              # JSON keeps dates as text
        chain["week"] = dt.date.fromisoformat(chain["week"][:10])
    return chain


def _week_chain(folder: Path, week: dt.date) -> dict:
    """Chain figures for an earlier week, from the in-memory store or the cache file. A cache written before chain
    figures were stored is deleted and rebuilt rather than trusted with a missing field.
    """
    folder = Path(folder)
    cache = folder / CACHE_DIR / f"kpis_{week:%Y%m%d}.json"
    week_kpis(folder, week)                             # makes or validates the cache entry
    if (str(folder), week) in _CHAIN:
        return _CHAIN[(str(folder), week)]
    saved = json.loads(cache.read_text(encoding="utf-8"))
    if "chain" not in saved:                            # cache from before chain figures were kept
        cache.unlink(missing_ok=True)
        week_kpis(folder, week)
        return _CHAIN[(str(folder), week)]
    return saved["chain"]


def earlier_weeks(folder: Path, week: dt.date, weeks: int) -> list[dt.date]:
    """Up to `weeks` week-ending dates before this one that have outlet files in the folder, oldest first. The
    folder's own files decide what history exists. gui_logic is imported inside the function because it imports
    this module (avoids a circular import).
    """
    import gui_logic
    return sorted(w for w in gui_logic.available_weeks(folder) if w < week)[-weeks:] if weeks > 0 else []


def history(v, weeks: int = WEEKS) -> dict:
    """{"weeks": [...], "rows": [[kpis]...]} for up to `weeks` weeks ending with this run's week (oldest first).
    This week's figures come from the run itself, so HQ's decisions are included."""
    import outputs
    past = earlier_weeks(v.folder, v.week_end, weeks - 1)
    rows = [week_kpis(v.folder, w) for w in past]
    rows.append(outputs.outlet_kpis(v))
    return {"weeks": past + [v.week_end], "rows": rows}


def series(hist: dict, code: str, key: str) -> list[float | None]:
    """One branch's values for one measure across the history weeks. None for a week where its file was missing or
    didn't count: the chart shows a gap rather than inventing a value.
    """
    out = []
    for rows in hist["rows"]:
        k = next((r for r in rows if r["code"] == code), None)
        out.append(k.get(key) if k and k.get("live") else None)
    return out


def chain_median(rows: list[dict], key: str) -> float | None:
    """The chain median of a measure across branches whose files counted. The median is used rather than the mean,
    so one extreme branch can't move the benchmark every other branch is compared with.
    """
    vals = [r[key] for r in rows if r.get("live") and r.get(key) is not None]
    return round(statistics.median(vals), 2) if vals else None


def quarter(rows: list[dict], code: str, key: str, better: str) -> str:
    """Which quarter of this week's branches the branch is in (top = best). No ranks are shown.

    Why quarters rather than ranks: a branch learns roughly where it stands without a league table that names
    and shames. Fewer than 8 branches gives '-', because quarters of a tiny group mean little.
    """
    vals = sorted(((r[key], r["code"]) for r in rows if r.get("live") and r.get(key) is not None),
                  reverse=(better == "high"))
    codes = [c for _, c in vals]
    if code not in codes or len(codes) < 8:
        return "-"
    q = math.ceil(4 * (codes.index(code) + 1) / len(codes))
    return ["Top quarter", "Second quarter", "Third quarter", "Bottom quarter"][q - 1]


def direction(values: list[float | None], better: str) -> str:
    """Plain-words trend over the usable weeks (least-squares slope), or why none is claimed.

    Why a fitted slope rather than first week against last: one unusual week at either end can't reverse the
    reported trend. Fewer than MIN_TREND_WEEKS usable weeks gives no claim at all, because a trend from two
    points is noise.
    """
    pts = [(i, x) for i, x in enumerate(values) if x is not None]
    if len(pts) < MIN_TREND_WEEKS:
        return f"not enough history yet ({len(pts)} usable week{'s' if len(pts) != 1 else ''})"
    n = len(pts)
    mx, my = sum(i for i, _ in pts) / n, sum(x for _, x in pts) / n
    sxx = sum((i - mx) ** 2 for i, _ in pts)
    slope = sum((i - mx) * (x - my) for i, x in pts) / sxx if sxx else 0.0
    rel = slope / my if my else 0.0                    # change per week, relative to the average
    if abs(rel) < 0.015:
        return f"steady over {n} weeks"
    good = (rel < 0) == (better == "low")
    return f"{'improving' if good else 'getting worse'} over {n} weeks (about {abs(rel) * 100:.0f}% a week)"


def met(value, target, better: str) -> bool | None:
    """Whether a figure meets its target: at or below for 'lower is better' measures (wastage, food cost), at or
    above for 'higher is better' ones (sales per labour hour). None if either value is missing, so 'not met' is
    never claimed without evidence.
    """
    if value is None or target is None:
        return None
    return value <= target if better == "low" else value >= target


# ---------- targets: suggested by the app, set by HQ ----------
def _headers(ms):
    """Column headers of targets.xlsx: for each measure, the app's suggestion next to HQ's own target, then who set
    it, when and why. Suggestion and decision sit side by side, so HQ can see the starting point but the target
    is always HQ's choice.
    """
    head = ["Outlet code", "Outlet name"]
    for _, label, unit, better, *_ in ms:
        head += [f"Suggested: {label}", f"HQ target: {label}"]
    return head + ["Set by", "Set on", "HQ note"]


def suggestions(v, hist: dict | None = None) -> dict:
    """Each branch's average over the last 8 weeks (usable weeks only): HQ's starting point, never applied.

    Why an average, and why never applied: an outlet's own recent performance is a fair, explainable starting
    point. The target itself is HQ's decision, so suggestions only appear in grey on the sheet until HQ types a
    value.
    """
    hist = hist or history(v)
    out = {}
    for code in v.outlets:
        out[code] = {}
        for key, *_ in measures(v):
            vals = [x for x in series(hist, code, key) if x is not None]
            out[code][key] = round(sum(vals) / len(vals), 2) if vals else None
    return out


def make_targets_sheet(v, hist: dict | None = None) -> Path:
    """Write or refresh targets.xlsx in the data folder: suggestions in grey, HQ's columns kept as they are.

    Why refresh rather than overwrite: HQ's own entries, who set them and their notes are carried over exactly
    as typed, so refreshing the suggestions can never lose a target HQ set.
    """
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    ms = measures(v)
    path = Path(v.folder) / TARGETS_FILE
    keep = {}
    if path.exists():
        keep, _ = read_targets(path, v.outlets, raw=True)
    sugg = suggestions(v, hist)
    wb = Workbook()
    ws = wb.active
    ws.title = "Targets"
    head = _headers(ms)
    ws.append(head)
    grey, bold = Font(color="8A8A8A", italic=True), Font(bold=True, color="FFFFFF")
    for c in ws[1]:
        c.font, c.fill = bold, PatternFill("solid", fgColor="3B2A20")
    for code, m in v.outlets.items():
        old = keep.get(code, {})
        row = [code, m.get("Outlet name")]
        for key, *_ in ms:
            row += [sugg[code].get(key), old.get(key)]
        row += [old.get("Set by"), old.get("Set on"), old.get("HQ note")]
        ws.append(row)
        for j, (key, *_r) in enumerate(ms):
            ws.cell(ws.max_row, 3 + 2 * j).font = grey
            ws.cell(ws.max_row, 3 + 2 * j).number_format = "0.00"
            ws.cell(ws.max_row, 4 + 2 * j).number_format = "0.00"
    for j, (key, label, unit, better, (lo, hi), _t) in enumerate(ms):
        col = ws.cell(1, 4 + 2 * j).column_letter
        dv = DataValidation(type="decimal", operator="between", formula1=str(lo), formula2=str(hi), allow_blank=True,
                            showErrorMessage=True, errorTitle="Target", error=f"Enter a number from {lo} to {hi}.")
        dv.add(f"{col}2:{col}{ws.max_row}")
        ws.add_data_validation(dv)
        ws.cell(1, 3 + 2 * j).comment = Comment(
            f"The branch's own average over its last {WEEKS} usable weeks. A starting point only: the app never "
            "uses it as a target.", "app")
        ws.cell(1, 4 + 2 * j).comment = Comment(
            f"HQ's target for this branch ({'at most' if better == 'low' else 'at least'}). Blank = no target. "
            "Copy the suggestion across or type your own.", "app")
    for i, w in enumerate([11, 22] + [16, 16] * len(ms) + [14, 12, 30], start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    ws.freeze_panes = "C2"
    ws.row_dimensions[1].height = 45
    for c in ws[1]:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    info = wb.create_sheet("How to use")
    for line in [
        "Targets for each branch's weekly note. HQ sets them; the app only suggests.",
        f"Grey columns: the app's suggestion, each branch's average over its last {WEEKS} usable weeks (refreshed "
        "each time you press Make targets sheet). They are never used as targets.",
        "HQ target columns: type the target you want, or copy the suggestion across. Leave blank for no target.",
        "Wastage and food cost: the target is a maximum. Sales per labour hour: the target is a minimum.",
        "Fill in Set by and Set on, so every target can be traced to the person who set it.",
        "Each run records this file's fingerprint and logs every target that changed since the last run.",
    ]:
        info.append([line])
    info.column_dimensions["A"].width = 120
    try:
        wb.save(path)
    except PermissionError:
        raise PermissionError(f"Can't save {path.name}: it is probably open in Excel. Close it and try again.") from None
    log.info("Targets sheet written to %s by %s: suggestions for %d branches; HQ targets kept for %d", path,
             validate.run_user(), len(v.outlets), sum(1 for o in keep.values() if any(o.get(k) is not None
                                                                                        for k, *_ in ms)))
    return path


def read_targets(path: Path, outlets: dict, raw: bool = False) -> tuple[dict, list[str]]:
    """HQ's targets {code: {measure: value}}. Bad entries are ignored and reported, never guessed.
    raw=True (refreshing the sheet): HQ's entries exactly as typed, valid or not, plus who set them.

    Why never guess: a target that is not a number or outside the plausible range is reported to HQ and
    ignored, because a typo such as 40 instead of 4.0 must not quietly turn every week into 'not met'.
    """
    from openpyxl import load_workbook
    path = Path(path)
    if not path.exists():
        return {}, []
    try:
        ws = load_workbook(path, data_only=True)["Targets"]
    except Exception as e:                                  # damaged file, no Targets sheet...
        return {}, [f"{path.name} couldn't be read ({type(e).__name__}); no targets used"]
    head = [str(c.value or "").strip() for c in ws[1]]
    out, problems = {}, []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rec = dict(zip(head, row))
        code = str(rec.get("Outlet code") or "").strip()
        if not code:
            continue
        if code not in outlets:
            problems.append(f"{path.name}: outlet {code} isn't in the outlet master; its targets are ignored")
            continue
        t = {}
        for key, label, unit, better, (lo, hi), _t in MEASURES:
            x = rec.get(f"HQ target: {label}")
            if x in (None, ""):
                continue
            if raw:                                         # refreshing the sheet: keep exactly what HQ typed
                t[key] = x
                continue
            try:
                x = float(x)
            except (TypeError, ValueError):
                problems.append(f"{path.name}: {code} {label} target '{x}' isn't a number; ignored")
                continue
            if not lo <= x <= hi:
                problems.append(f"{path.name}: {code} {label} target {x} is outside {lo} to {hi}; ignored")
                continue
            t[key] = x
        if raw:
            t.update({"Set by": rec.get("Set by"), "Set on": rec.get("Set on"), "HQ note": rec.get("HQ note")})
        if t:
            out[code] = t
    return out, problems


def load_targets(v) -> dict:
    """Read HQ's targets for this run, log any problems and every change since the last run (traceability).

    Why log changes: targets change what a branch is told, so every change since the last run (outlet, measure,
    old and new value) is written to the run log, with the targets file's fingerprint, as part of the audit
    trail.
    """
    path = Path(v.folder) / TARGETS_FILE
    targets, problems = read_targets(path, v.outlets)
    for p in problems:
        log.warning("Targets: %s", p)
    if not path.exists():
        log.info("Targets: no %s in the data folder; notes show no targets (Make targets sheet to start one)",
                 TARGETS_FILE)
        return {}
    log.info("Targets: %d branch(es) have HQ targets (%s, fingerprint %s)", len(targets), path.name,
             validate.file_sha256(path)[:12])
    last = Path(v.folder) / CACHE_DIR / "targets_last.json"
    try:
        before = json.loads(last.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        before = None
    if before is not None:
        changes = []
        for code in sorted(set(before) | set(targets)):
            for key, label, *_ in MEASURES:
                a, b = (before.get(code) or {}).get(key), (targets.get(code) or {}).get(key)
                if a != b:
                    changes.append(f"{code} {label}: {a if a is not None else 'none'} -> {b if b is not None else 'none'}")
        if changes:
            log.info("Targets changed since the last run: %s", "; ".join(changes))
    try:
        last.parent.mkdir(exist_ok=True)
        last.write_text(json.dumps(targets), encoding="utf-8")
    except OSError:
        pass
    return targets


# ---------- what the note and the email say ----------
def outlet_view(v, hist: dict, targets: dict, code: str) -> list[dict]:
    """One entry per measure: this week, chain, quarter, target, met, 8-week series and direction.

    Why one view: the note, the email headline and the charts all read from this one list, so they can't
    disagree about a branch's figures.
    """
    now = hist["rows"][-1]
    out = []
    for key, label, unit, better, _r, _t in measures(v):
        k = next((r for r in now if r["code"] == code), {})
        value = k.get(key) if k.get("live") else None
        target = (targets.get(code) or {}).get(key)
        s = series(hist, code, key)
        out.append({"key": key, "label": label, "unit": unit, "better": better, "value": value,
                    "chain": chain_median(now, key), "quarter": quarter(now, code, key, better),
                    "target": target, "met": met(value, target, better), "series": s,
                    "chain_series": [chain_median(rows, key) for rows in hist["rows"]],
                    "direction": direction(s, better),
                    "weeks_met": sum(1 for x in s if met(x, target, better)) if target is not None else None,
                    "weeks_usable": sum(1 for x in s if x is not None)})
    return out


def headline(view: list[dict]) -> str:
    """One line for the email: each figure, with its target where HQ has set one.

    Why one line: the email body stays short and the attached note carries the detail. Measures with no figure
    this week are skipped rather than shown as blanks.
    """
    parts = []
    for m in view:
        if m["value"] is None:
            continue
        t = ""
        if m["target"] is not None:
            t = f" (target {fmt(m['target'], m['unit'])}: {'met' if m['met'] else 'not met'})"
        parts.append(f"{m['label']} {fmt(m['value'], m['unit'])}{t}")
    return "; ".join(parts) or "see the attached note"


# ---------- charts ----------
OUTLET, CHAIN, TARGET, INK = "#6F4E37", "#9AA5B1", "#2E7D32", "#3B2A20"


def _plt():
    """Matplotlib set up for drawing to files with no window (the 'Agg' backend), so charts work inside the
    packaged app and on a server. The style is set once: small fonts and light axes, to suit a printed A4 note.
    """
    import matplotlib
    matplotlib.use("Agg")                                # no window: draw straight to a file
    import matplotlib.pyplot as plt
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 8, "axes.edgecolor": "#BBBBBB",
                         "axes.spines.top": False, "axes.spines.right": False})
    return plt


_FIGS: dict = {}                 # one figure per chart shape, reused for every branch (much faster than rebuilding)


def _week_fig(n: int):
    """Build the reusable figure for the 'this week' chart: one small bar panel per measure (branch and chain
    median), with a dashed target line. Built once per number of measures and refilled for each branch, because
    creating a matplotlib figure 40 times is much slower than updating one.
    """
    plt = _plt()
    fig, axes = plt.subplots(1, n, figsize=(6.7, 1.7), dpi=150)
    axes = list(axes) if n > 1 else [axes]
    parts = []
    for ax in axes:
        bars = ax.barh([0, 1], [0, 0], color=[OUTLET, CHAIN], height=0.55)
        ax.set_yticks([0, 1])
        ax.invert_yaxis()
        labels = [ax.text(0, i, "", va="center", fontsize=7.5) for i in (0, 1)]
        tline = ax.axvline(0, color=TARGET, ls="--", lw=1.2)
        ttext = ax.text(0, 0.5, " target", color=TARGET, fontsize=6.5, ha="left", va="center",
                        transform=ax.get_xaxis_transform())
        ax.tick_params(axis="x", labelsize=6.5)
        parts.append((ax, bars, labels, tline, ttext))
    return fig, parts


def chart_week(view: list[dict], code: str, path: Path) -> Path | None:
    """This week: the branch against the chain median, with HQ's target as a line.

    Why bars against the chain median, with no other branches named: the branch sees whether it is above or
    below typical, and how far from its own target, without a ranking.
    """
    view = [m for m in view if m["value"] is not None]
    if not view:
        return None
    key = ("week", len(view))
    if key not in _FIGS:
        _FIGS[key] = _week_fig(len(view))
    fig, parts = _FIGS[key]
    for (ax, bars, labels, tline, ttext), m in zip(parts, view):
        vals = [m["value"], m["chain"] or 0]
        top = max(vals + [m["target"] or 0]) * 1.3 or 1
        ax.set_xlim(0, top)
        ax.set_yticklabels([code, "Chain median"])
        for bar, lab, x in zip(bars, labels, vals):
            bar.set_width(x)
            lab.set_position((x + top * 0.02, lab.get_position()[1]))
            lab.set_text(fmt(x, m["unit"]))
        has_t = m["target"] is not None
        tline.set_visible(has_t)
        ttext.set_visible(has_t)
        if has_t:
            tline.set_xdata([m["target"], m["target"]])
            ttext.set_x(m["target"])
        ax.set_title(SHORT[m["key"]], fontsize=8, color=INK, loc="left")
    if not getattr(fig, "_laid_out", False):
        fig.tight_layout()
        fig._laid_out = True
    fig.savefig(path, pil_kwargs={"compress_level": 1})     # fast; the note is zipped anyway
    return path


def _trend_fig(n: int, weeks: tuple):
    """Build the reusable figure for the trend chart: one panel per measure with the chain median, the branch's
    line and the target. Every week is labelled with its date, slanted so eight dates fit. Built once per shape
    and refilled for each branch, for speed.
    """
    plt = _plt()
    fig, axes = plt.subplots(1, n, figsize=(6.7, 2.3), dpi=150)
    axes = list(axes) if n > 1 else [axes]
    xs = list(range(len(weeks)))
    labels = [f"{w:%d %b}" for w in weeks]
    parts = []
    for ax in axes:
        chain, = ax.plot(xs, [float("nan")] * len(xs), color=CHAIN, lw=1.2, label="Chain median")
        mine, = ax.plot(xs, [float("nan")] * len(xs), color=OUTLET, lw=1.8, marker="o", ms=3)
        target = ax.axhline(0, color=TARGET, ls="--", lw=1.1, label="Target")
        ax.set_xticks(xs)                               # every week dated, slanted so 8 dates fit
        ax.set_xticklabels(labels, fontsize=6, rotation=45, ha="right", rotation_mode="anchor")
        ax.set_xlim(-0.4, len(xs) - 0.6)
        ax.tick_params(axis="y", labelsize=6.5)
        ax.grid(axis="y", color="#EEEEEE", lw=0.6)
        parts.append((ax, chain, mine, target))
    return fig, parts


def chart_trend(view: list[dict], weeks: list[dt.date], code: str, path: Path) -> Path | None:
    """Last 8 weeks: the branch (gaps where its file didn't count), the chain median and HQ's target.

    Why gaps: weeks when the branch's file was missing or blocked are left blank rather than joined up, so the
    line never shows figures the branch didn't report.
    """
    key = ("trend", len(view), tuple(weeks))
    if key not in _FIGS:
        _FIGS[key] = _trend_fig(len(view), tuple(weeks))
    fig, parts = _FIGS[key]
    nan = float("nan")
    for (ax, chain, mine, target), m in zip(parts, view):
        chain.set_ydata([c if c is not None else nan for c in m["chain_series"]])
        mine.set_ydata([y if y is not None else nan for y in m["series"]])
        mine.set_label(code)
        has_t = m["target"] is not None
        target.set_visible(has_t)
        if has_t:
            target.set_ydata([m["target"], m["target"]])
        ys = [y for y in m["series"] + m["chain_series"] + ([m["target"]] if has_t else []) if y is not None]
        if ys:
            lo, hi = min(ys), max(ys)
            pad = (hi - lo) * 0.15 or abs(hi) * 0.05 or 1
            ax.set_ylim(lo - pad, hi + pad)
        ax.set_title(SHORT[m["key"]], fontsize=8, color=INK, loc="left")
    ax0, chain0, mine0, target0 = parts[0]
    ax0.legend(handles=[mine0, chain0] + ([target0] if target0.get_visible() else []), fontsize=6.5,
               frameon=False, loc="best")
    if not getattr(fig, "_laid_out", False):
        fig.tight_layout()
        fig._laid_out = True
    fig.savefig(path, pil_kwargs={"compress_level": 1})     # fast; the note is zipped anyway
    return path


def context(v) -> tuple[dict, dict]:
    """(history, HQ targets) for this run, worked out once and shared by the notes and the emails.

    Why share it: history and targets are worked out once per run and stored on the run, so all 40 notes and all
    40 emails use identical figures, and the history isn't read 80 times.
    """
    ctx = getattr(v, "_insights", None)
    if ctx is None:
        ctx = (history(v), load_targets(v))
        v._insights = ctx
    return ctx
