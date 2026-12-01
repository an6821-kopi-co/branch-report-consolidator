"""
anomaly.py - unusual-pattern detection (statistics, no AI model).

The 26 rules catch what is wrong with a file. This module looks for figures that are valid but unusual: a branch
whose wastage, labour productivity or stock result stands out from the other branches this week, or from its own
recent weeks. It never changes a status or a count. Each finding is a question for HQ to ask, not an error.

Two lenses, both robust to outliers (median and MAD rather than mean and standard deviation, so one extreme
branch can't hide another by inflating the spread):

  vs other branches this week   modified z = 0.6745 x (value - median) / MAD          (Iglewicz and Hoaglin, 1993)
  vs its own recent weeks       change = value - the branch's own median of its earlier CLEAN weeks (weeks with no
                                exception at all; at least two needed); the same modified z,
                                taken over all branches' changes, so a chain-wide shift (a public holiday, a price
                                rise) moves everyone and flags no one

A finding needs |z| above the threshold (anomaly: z_threshold in config.yaml, default 3.5, the usual cut-off for the
modified z-score) and at least `min_branches` branches with a usable figure. Figures from blocked files or with
open holds never take part. A metric that a rule already flagged for that branch (e.g. wastage with error #11) is
not repeated.

Libraries
---------
  statistics (standard library) : median. No pandas or scikit-learn needed for 40 to a few hundred branches.
"""

from __future__ import annotations

import datetime as dt
import logging
import statistics
from dataclasses import dataclass
from pathlib import Path

import outputs
import validate

log = logging.getLogger("kopi")

# metric key -> (label, unit, rule error that already covers it, question if high, question if low)
METRICS = {
    "wastage_pct": ("Wastage, % of sales", "%", 11,
                    "Wastage is unusually high: a delivery problem, over-ordering, or entries in the wrong unit?",
                    None),
    "splh": ("Sales per labour hour", "S$", 15,
             "Few staff hours for the sales: shifts missing from the hours sheet, or short-staffed?",
             "Many staff hours for the sales: a training week, extra cover, or hours entered twice?"),
    "act_fc": ("Food cost, % of sales", "%", None,
               "Food cost is unusually high: portion sizes, supplier prices, or the stock count?",
               "Food cost is unusually low: a delivery left out, or a closing count too high?"),
    "unexplained_pct": ("Unexplained stock use, % of sales", "%", 23,
                        "Stock used beyond sales and wastage: unlogged wastage, a count error, or loss?",
                        "Less stock used than sales need: a delivery counted twice, or a closing count too high?"),
}
DEFAULTS = {"enabled": True, "z_threshold": 3.5, "min_branches": 8, "history_weeks": 4, "min_spread_pct": 3.0}


@dataclass
class Finding:
    outlet: str
    name: str
    metric: str
    label: str
    value: float
    typical: float          # peer median (peers lens) or the branch's own median (history lens)
    lens: str               # "peers" | "history"
    z: float
    direction: str          # "high" | "low"
    question: str

    def describe(self) -> str:
        unit = METRICS[self.metric][1]
        fmt = (lambda x: f"S${x:,.0f}") if unit == "S$" else (lambda x: f"{x:.2f}%")
        where = "other branches' median" if self.lens == "peers" else "its own usual"
        return f"{self.label} {fmt(self.value)} vs {where} {fmt(self.typical)}"


def settings(cfg: dict) -> dict:
    return {**DEFAULTS, **(cfg.get("anomaly") or {})}


def modified_z(values: list[float], floor: float = 0.0) -> list[float | None]:
    """Modified z-scores. `floor` is the smallest spread (MAD) used: when branches happen to move almost in step,
    the MAD is tiny and a trivial difference would score as extreme. None for every value if the spread is zero."""
    if len(values) < 2:
        return [None] * len(values)
    med = statistics.median(values)
    mad = max(statistics.median(abs(v - med) for v in values), floor)
    if mad == 0:
        return [None] * len(values)
    return [0.6745 * (v - med) / mad for v in values]


def usable(k: dict) -> bool:
    """A branch's figures take part only if its file counted and nothing is waiting for HQ."""
    return bool(k.get("live")) and not k.get("open_holds")


def _rules_fired(v, code: str) -> set[int]:
    return {e.error for e in v.exceptions if e.outlet == code}


def earlier_kpis(folder: Path, week: dt.date, weeks: int) -> list[list[dict]]:
    """Outlet KPIs for up to `weeks` earlier weeks found in the folder (oldest first)."""
    import gui_logic                                   # here, not at the top: gui_logic imports this module
    found = [w for w in gui_logic.available_weeks(folder) if w < week][:weeks]
    out = []
    level = log.level
    log.setLevel(logging.WARNING)
    try:
        for w in sorted(found):
            past = validate.Validator(Path(folder), w).run()
            flagged = {e.outlet for e in past.exceptions}
            rows = outputs.outlet_kpis(past)
            for k in rows:                       # a week any rule flagged is no guide to the branch's usual level
                k["clean"] = k["code"] not in flagged
            out.append(rows)
    finally:
        log.setLevel(level)
    return out


def detect(v, folder: Path | None = None, history: list[list[dict]] | None = None) -> list[Finding]:
    """Findings for this week. `history` (earlier weeks' outlet KPIs) is read from the folder if not given."""
    st = settings(v.cfg)
    if not st["enabled"]:
        return []
    th, need = float(st["z_threshold"]), int(st["min_branches"])
    now = [k for k in outputs.outlet_kpis(v) if usable(k)]
    if history is None and folder is not None and int(st["history_weeks"]) > 0:
        history = earlier_kpis(folder, v.week_end, int(st["history_weeks"]))
    history = history or []
    findings: dict[tuple, Finding] = {}

    def add(k, metric, value, typical, lens, z):
        label, _, rule, q_high, q_low = METRICS[metric]
        direction = "high" if z > 0 else "low"
        question = q_high if direction == "high" else q_low
        if question is None or (rule and rule in _rules_fired(v, k["code"])):
            return
        key = (k["code"], metric)
        if key not in findings or abs(z) > abs(findings[key].z):           # one finding per branch and metric
            findings[key] = Finding(k["code"], k.get("name") or k["code"], metric, label, value,
                                    round(typical, 2), lens, round(z, 1), direction, question)

    for metric in METRICS:
        rows = [k for k in now if k.get(metric) is not None]
        if len(rows) < need:
            continue
        values = [float(k[metric]) for k in rows]
        med = statistics.median(values)
        floor = float(st["min_spread_pct"]) / 100 * abs(med)         # e.g. 3% of the typical level
        for k, z in zip(rows, modified_z(values, floor)):                          # lens 1: other branches this week
            if z is not None and abs(z) > th:
                add(k, metric, float(k[metric]), med, "peers", z)
        past: dict[str, list[float]] = {}                                    # lens 2: the branch's own weeks
        for week in history:
            for k in week:
                if usable(k) and k.get("clean", True) and k.get(metric) is not None:
                    past.setdefault(k["code"], []).append(float(k[metric]))
        changes = [(k, float(k[metric]) - statistics.median(past[k["code"]]), statistics.median(past[k["code"]]))
                   for k in rows if len(past.get(k["code"], [])) >= 2]
        if len(changes) >= need:
            for (k, _, own), z in zip(changes, modified_z([c for _, c, _ in changes], floor)):
                if z is not None and abs(z) > th:
                    add(k, metric, float(k[metric]), own, "history", z)
    out = sorted(findings.values(), key=lambda f: (-abs(f.z), f.outlet))
    log.info("Unusual patterns: %d finding(s) (|z| > %.1f, %d earlier week(s) of history)", len(out), th, len(history))
    return out
