"""Unusual-pattern detection (option D: statistics, no AI model).

What has to hold:
  * the maths: modified z-scores, a zero or tiny spread never produces a finding;
  * quiet on normal data: clean weeks give (almost) no findings;
  * it finds what the rules can't: staff hours inflated by 30% (no single shift breaks a rule) is caught from the
    branch's own history;
  * it never touches the rules' results: exceptions and statuses are identical with it on or off;
  * it stays out of the way: held or blocked figures don't take part, and a metric a rule already flagged isn't repeated.
"""
import datetime as dt
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import anomaly  # noqa: E402
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import outputs  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture(scope="module")
def clean(tmp_path_factory):
    """Five clean weeks shared by the tests in this module (generated once, because generation is the slow part).
    With no faults, any finding comes from the change a test makes.
    """
    d = tmp_path_factory.mktemp("an") / "d"
    generate_data.run("full", d, 5, 0.0, 3, WEEK, answer_key=False)
    return d


def scale(path: Path, sheet: str, col: str, factor: float) -> None:
    """Multiply every number in one column of one sheet: a quiet, realistic distortion (e.g. all shifts 30% longer)
    that no single-row rule would catch.
    """
    wb = load_workbook(path)
    ws = wb[sheet]
    i = [c.value for c in ws[1]].index(col) + 1
    for r in range(2, ws.max_row + 1):
        c = ws.cell(r, i)
        if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
            c.value = round(c.value * factor, 2)
    wb.save(path)


def untouched_outlet(v) -> "validate.OutletFile":
    """An outlet with no findings at all, so a test's change is the only thing unusual about it."""
    return next(f for f in v.files if f.status == "OK" and not any(e.outlet == f.outlet for e in v.exceptions))


def test_modified_z():
    """The statistic itself: one clear outlier scores above 3.5 and the rest don't, identical values give no
    scores, and the spread floor stops tiny differences looking extreme.
    """
    z = anomaly.modified_z([10, 11, 9, 10, 10, 30])
    assert z[-1] > 3.5 and all(abs(x) < 3.5 for x in z[:-1])
    assert anomaly.modified_z([5, 5, 5, 5]) == [None] * 4                  # no spread: nothing is unusual
    assert all(x is None or abs(x) < 3.5 for x in anomaly.modified_z([100, 100.1, 99.9, 100, 100.2], floor=3.0))


def test_quiet_on_normal_weeks(clean):
    """Clean data raises at most one finding. A detector that cries wolf every week would be ignored."""
    v = validate.Validator(clean, WEEK).run()
    assert len(anomaly.detect(v, clean)) <= 1


def test_finds_inflated_hours_that_no_rule_catches(clean, tmp_path):
    """The reason the feature exists: hours inflated by 30%, with every shift still under the 16-hour limit, pass
    every rule but are caught as unusual productivity.
    """
    d = tmp_path / "d"
    shutil.copytree(clean, d)
    v0 = validate.Validator(d, WEEK).run()
    f = untouched_outlet(v0)
    scale(f.path, v0.cfg["sheets"]["manpower"], "Actual hours", 1.3)        # every shift 30% longer, none over 16 h
    v = validate.Validator(d, WEEK).run()
    assert not any(e.outlet == f.outlet for e in v.exceptions), "a rule caught it; pick a subtler change"
    hits = [x for x in anomaly.detect(v, d) if x.outlet == f.outlet]
    assert any(x.metric == "splh" and x.direction == "low" and x.lens == "history" for x in hits)
    assert "hours" in next(x.question for x in hits if x.metric == "splh")


def test_rules_unchanged_with_it_on_or_off(clean, tmp_path):
    """Turning the detector on or off changes no finding, status or figure, so it can never alter the week's
    results, only add questions.
    """
    d = tmp_path / "d"
    shutil.copytree(clean, d)
    on, _ = gui_logic.run_validation(d, WEEK, tmp_path / "r1")
    cfg = d / "config.yaml"
    text = (validate.HERE / "config.yaml").read_text(encoding="utf-8").replace("  enabled: true\n  z_threshold",
                                                                              "  enabled: false\n  z_threshold")
    cfg.write_text(text, encoding="utf-8")                                   # this folder's own rules: switched off
    off, _ = gui_logic.run_validation(d, WEEK, tmp_path / "r2")
    key = lambda v: sorted((e.outlet, e.error, e.sheet, e.row) for e in v.exceptions)  # noqa: E731
    assert key(on) == key(off)
    assert {f.outlet: f.status for f in on.files} == {f.outlet: f.status for f in off.files}
    assert off.findings == []


def test_held_and_blocked_figures_take_no_part(tmp_path):
    """Outlets with held or blocked data are never reported as unusual, because their figures are incomplete."""
    d = tmp_path / "d"
    generate_data.run("full", d, 3, 0.5, 11, WEEK, answer_key=False)
    v = validate.Validator(d, WEEK).run()
    excluded = {k["code"] for k in outputs.outlet_kpis(v) if not anomaly.usable(k)}
    assert excluded, "the faulty data should have held or blocked outlets"
    assert not {x.outlet for x in anomaly.detect(v, d)} & excluded


def test_metric_a_rule_flagged_is_not_repeated(clean, tmp_path):
    """When a rule already flags a metric (here wastage, #11), the detector doesn't report it again."""
    d = tmp_path / "d"
    shutil.copytree(clean, d)
    v0 = validate.Validator(d, WEEK).run()
    f = untouched_outlet(v0)
    scale(f.path, v0.cfg["sheets"]["wastage"], "Quantity", 4.0)            # far over the wastage threshold
    v = validate.Validator(d, WEEK).run()
    assert any(e.outlet == f.outlet and e.error == 11 for e in v.exceptions)
    assert not any(x.outlet == f.outlet and x.metric == "wastage_pct" for x in anomaly.detect(v, d))


def test_outputs_show_the_findings(clean, tmp_path):
    """Findings reach the outputs: the workbook's Unusual patterns sheet and the deck's actions."""
    d = tmp_path / "d"
    shutil.copytree(clean, d)
    v0 = validate.Validator(d, WEEK).run()
    scale(untouched_outlet(v0).path, v0.cfg["sheets"]["manpower"], "Actual hours", 1.3)
    v, _ = gui_logic.run_validation(d, WEEK, tmp_path / "out")
    assert v.findings
    wb = load_workbook(gui_logic.build_output("workbook", v, d, tmp_path / "out"))
    ws = wb["Unusual patterns"]
    assert ws.max_row == len(v.findings) + 1 and ws["A2"].value == v.findings[0].outlet
    assert gui_logic.build_output("deck", v, d, tmp_path / "out").exists()


def test_setup_without_stock_take(tmp_path):
    """A chain with no stock take is only checked on the metrics it has (wastage and productivity), and clean data
    stays quiet.
    """
    d = tmp_path / "mm"
    generate_data.run("full", d, 4, 0.0, 5, WEEK, answer_key=False, setup="minimart")
    v = validate.Validator(d, WEEK).run()
    found = anomaly.detect(v, d)
    assert len(found) <= 1 and all(x.metric in ("wastage_pct", "splh") for x in found)
