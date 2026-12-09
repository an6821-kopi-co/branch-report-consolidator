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
    return [m for m in MEASURES if v.tier2 or not m[5]]


def fmt(x, unit: str) -> str:
    if x is None:
        return "-"
    return f"S${x:,.2f}" if unit == "S$" else f"{x:.2f}%"


# ---------- history (cached, fingerprinted) ----------
def _week_fingerprint(folder: Path, week: dt.date) -> str:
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
    """Every branch's figures for one earlier week (as checked then, no HQ decisions), from the cache if valid."""
    import outputs
    folder = Path(folder)
    cache = folder / CACHE_DIR / f"kpis_{week:%Y%m%d}.json"
    fp = _week_fingerprint(folder, week)
    try:
        saved = json.loads(cache.read_text(encoding="utf-8"))
        if saved.get("fingerprint") == fp:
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
    try:
        cache.parent.mkdir(exist_ok=True)
        cache.write_text(json.dumps({"fingerprint": fp, "week": f"{week:%Y-%m-%d}", "rows": rows}, default=str),
                         encoding="utf-8")
    except OSError:
        pass                                            # read-only folder: just slower next time
    return rows


def earlier_weeks(folder: Path, week: dt.date, weeks: int) -> list[dt.date]:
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
    out = []
    for rows in hist["rows"]:
        k = next((r for r in rows if r["code"] == code), None)
        out.append(k.get(key) if k and k.get("live") else None)
    return out


def chain_median(rows: list[dict], key: str) -> float | None:
    vals = [r[key] for r in rows if r.get("live") and r.get(key) is not None]
    return round(statistics.median(vals), 2) if vals else None


def quarter(rows: list[dict], code: str, key: str, better: str) -> str:
    """Which quarter of this week's branches the branch is in (top = best). No ranks are shown."""
    vals = sorted(((r[key], r["code"]) for r in rows if r.get("live") and r.get(key) is not None),
                  reverse=(better == "high"))
    codes = [c for _, c in vals]
    if code not in codes or len(codes) < 8:
        return "-"
    q = math.ceil(4 * (codes.index(code) + 1) / len(codes))
    return ["Top quarter", "Second quarter", "Third quarter", "Bottom quarter"][q - 1]


def direction(values: list[float | None], better: str) -> str:
    """Plain-words trend over the usable weeks (least-squares slope), or why none is claimed."""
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
    if value is None or target is None:
        return None
    return value <= target if better == "low" else value >= target


# ---------- targets: suggested by the app, set by HQ ----------
def _headers(ms):
    head = ["Outlet code", "Outlet name"]
    for _, label, unit, better, *_ in ms:
        head += [f"Suggested: {label}", f"HQ target: {label}"]
    return head + ["Set by", "Set on", "HQ note"]


def suggestions(v, hist: dict | None = None) -> dict:
    """Each branch's average over the last 8 weeks (usable weeks only): HQ's starting point, never applied."""
    hist = hist or history(v)
    out = {}
    for code in v.outlets:
        out[code] = {}
        for key, *_ in measures(v):
            vals = [x for x in series(hist, code, key) if x is not None]
            out[code][key] = round(sum(vals) / len(vals), 2) if vals else None
    return out


def make_targets_sheet(v, hist: dict | None = None) -> Path:
    """Write or refresh targets.xlsx in the data folder: suggestions in grey, HQ's columns kept as they are."""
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
    raw=True (refreshing the sheet): HQ's entries exactly as typed, valid or not, plus who set them."""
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
    """Read HQ's targets for this run, log any problems and every change since the last run (traceability)."""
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
    """One entry per measure: this week, chain, quarter, target, met, 8-week series and direction."""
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
    """One line for the email: each figure, with its target where HQ has set one."""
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
    import matplotlib
    matplotlib.use("Agg")                                # no window: draw straight to a file
    import matplotlib.pyplot as plt
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 8, "axes.edgecolor": "#BBBBBB",
                         "axes.spines.top": False, "axes.spines.right": False})
    return plt


def chart_week(view: list[dict], code: str, path: Path) -> Path | None:
    """This week: the branch against the chain median, with HQ's target as a line."""
    view = [m for m in view if m["value"] is not None]
    if not view:
        return None
    plt = _plt()
    fig, axes = plt.subplots(1, len(view), figsize=(6.7, 1.7), dpi=150)
    axes = axes if len(view) > 1 else [axes]
    for ax, m in zip(axes, view):
        vals = [m["value"], m["chain"] or 0]
        bars = ax.barh([code, "Chain"], vals, color=[OUTLET, CHAIN], height=0.55)
        ax.invert_yaxis()
        top = max(vals + [m["target"] or 0]) * 1.3 or 1
        ax.set_xlim(0, top)
        for b, x in zip(bars, vals):
            ax.text(x + top * 0.02, b.get_y() + b.get_height() / 2, fmt(x, m["unit"]), va="center", fontsize=7.5)
        if m["target"] is not None:
            ax.axvline(m["target"], color=TARGET, ls="--", lw=1.2)
            ax.text(m["target"], 0.5, " target", color=TARGET, fontsize=6.5, ha="left", va="center",
                    transform=ax.get_xaxis_transform())
        ax.set_title(SHORT[m["key"]], fontsize=8, color=INK, loc="left")
        ax.tick_params(axis="x", labelsize=6.5)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
    return path


def chart_trend(view: list[dict], weeks: list[dt.date], code: str, path: Path) -> Path | None:
    """Last 8 weeks: the branch (gaps where its file didn't count), the chain median and HQ's target."""
    plt = _plt()
    fig, axes = plt.subplots(1, len(view), figsize=(6.7, 2.0), dpi=150)
    axes = axes if len(view) > 1 else [axes]
    xs = list(range(len(weeks)))
    labels = [f"{w:%d %b}" for w in weeks]
    for ax, m in zip(axes, view):
        ax.plot(xs, [c if c is not None else float("nan") for c in m["chain_series"]], color=CHAIN, lw=1.2,
                ls="-", label="Chain median")
        ys = [y if y is not None else float("nan") for y in m["series"]]
        ax.plot(xs, ys, color=OUTLET, lw=1.8, marker="o", ms=3, label=code)
        if m["target"] is not None:
            ax.axhline(m["target"], color=TARGET, ls="--", lw=1.1, label="Target")
        ax.set_title(SHORT[m["key"]], fontsize=8, color=INK, loc="left")
        ax.set_xticks(xs[::2] if len(xs) > 4 else xs)
        ax.set_xticklabels(labels[::2] if len(xs) > 4 else labels, fontsize=6.5)
        ax.tick_params(axis="y", labelsize=6.5)
        ax.grid(axis="y", color="#EEEEEE", lw=0.6)
    axes[0].legend(fontsize=6.5, frameon=False, loc="best")
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
    return path


def context(v) -> tuple[dict, dict]:
    """(history, HQ targets) for this run, worked out once and shared by the notes and the emails."""
    ctx = getattr(v, "_insights", None)
    if ctx is None:
        ctx = (history(v), load_targets(v))
        v._insights = ctx
    return ctx
