"""Tests for the app's logic (no window needed): input checks, week detection, threshold editing, summary."""
import datetime as dt
import shutil
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture(scope="module")
def data(tmp_path_factory):
    """Two generated weeks shared by the module."""
    d = tmp_path_factory.mktemp("full")
    generate_data.run("full", d, 2, 0.15, 6821, WEEK)
    return d


@pytest.fixture
def config_copy(tmp_path, monkeypatch):
    """Point the validator at a scratch copy of config.yaml so tests never change the real one."""
    here = tmp_path / "app"
    here.mkdir()
    shutil.copy(validate.HERE / "config.yaml", here / "config.yaml")
    monkeypatch.setattr(validate, "HERE", here)
    monkeypatch.setattr(gui_logic, "CONFIG", here / "config.yaml")
    return here / "config.yaml"


def test_check_inputs_names_what_is_missing(tmp_path, data):
    """An empty folder lists exactly which required inputs are missing; a full folder is ready."""
    checks = gui_logic.check_inputs(tmp_path)
    assert not gui_logic.ready(checks)
    assert {c.label for c in checks if c.required and not c.ok} == {"Outlet master", "Item master", "POS export",
                                                                    "Outlet files"}
    full = gui_logic.check_inputs(data)
    assert gui_logic.ready(full) and all(c.ok for c in full)


def test_available_weeks_newest_first(data):
    """The week picker offers the folder's weeks, newest first."""
    assert gui_logic.available_weeks(data) == [WEEK, WEEK - dt.timedelta(days=7)]


@pytest.mark.parametrize("text, ok", [("2026-11-22", True), ("22/11/2026", True), (" 2026-11-22 ", True),
                                      ("2026-11-21", False), ("22 Nov", False), ("", False)])
def test_parse_week(text, ok):
    """Week dates are accepted in ISO and Singapore formats, and anything that isn't a Sunday is refused."""
    if ok:
        assert gui_logic.parse_week(text) == WEEK
    else:
        with pytest.raises(ValueError):
            gui_logic.parse_week(text)


def test_check_thresholds_rejects_bad_input():
    """Valid thresholds pass; text, out-of-range values and an inverted food-cost band are each refused with a
    message.
    """
    good = {k: str(v) for k, v in gui_logic.read_thresholds().items()}
    vals, problems = gui_logic.check_thresholds(good)
    assert not problems and vals["max_daily_hours"] == 16
    bad = dict(good, wastage_pct_of_sales_warn="three", max_daily_hours="30", food_cost_low="40")
    _, problems = gui_logic.check_thresholds(bad)
    assert len(problems) == 3                      # not a number; out of range; band low >= high
    assert any("between 1 and 24" in p for p in problems)


def test_save_thresholds_keeps_comments_and_applies(config_copy, data):
    """Saving thresholds keeps every comment in config.yaml, and the new limits take effect on the next run."""
    before = config_copy.read_text(encoding="utf-8")
    vals = gui_logic.read_thresholds()
    vals["wastage_pct_of_sales_warn"] = 1.0         # much stricter: more #11 warnings
    vals["food_cost_low"], vals["food_cost_high"] = 10, 40
    gui_logic.save_thresholds(vals)
    after = config_copy.read_text(encoding="utf-8")
    assert after.count("#") == before.count("#")    # every comment survived
    assert len(after.splitlines()) == len(before.splitlines())
    assert config_copy.with_suffix(".yaml.bak").read_text(encoding="utf-8") == before
    t = validate.load_config()["thresholds"]
    assert t["wastage_pct_of_sales_warn"] == 1.0 and t["food_cost_band"] == [10, 40]
    strict = validate.Validator(data, WEEK).run()
    assert sum(e.error == 11 for e in strict.exceptions) > 5


def test_run_validation_writes_report_and_summary(tmp_path, data):
    """A run writes the report, and the summary counts outlets, never more than expected, with every file accounted
    for.
    """
    v, path = gui_logic.run_validation(data, WEEK, tmp_path / "reports")
    assert path.exists() and path.name == "exceptions_20261122.xlsx"
    s = gui_logic.summarise(v)
    assert s["reported"] <= s["expected"] == 40       # outlets, never more than expected
    assert sum(s["status"].values()) == s["files"]
    assert s["tier2"] and s["app_failures"] == 0
    assert 0 < s["wastage_pct"] < 5


def test_report_open_in_excel_gives_a_clear_message(tmp_path, data, monkeypatch):
    """If the report is open in Excel, the user gets a plain 'open in Excel' message rather than a stack trace."""
    def locked(self, path):
        """Simulate Windows refusing to overwrite an open workbook."""
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(validate.Validator, "write_report", locked)
    with pytest.raises(PermissionError, match="open in Excel"):
        gui_logic.run_validation(data, WEEK, tmp_path)


def test_progress_reaches_the_end(data):
    """The progress bar starts at zero, never goes backwards and reaches the end."""
    seen = []
    validate.Validator(data, WEEK).run(lambda d, n, msg: seen.append((d, n)))
    assert seen[0][0] == 0 and seen[-1][0] == seen[-1][1]
    assert all(a[0] <= b[0] for a, b in zip(seen, seen[1:]))     # never goes backwards


def test_sample_data_for_users_has_no_answer_key(tmp_path):
    """The app's Generate button makes data to try the app with: no _facilitator_only folder."""
    generate_data.run("full", tmp_path, 1, 0.15, 6821, WEEK, answer_key=False)
    assert not (tmp_path / "_facilitator_only").exists()
    assert gui_logic.ready(gui_logic.check_inputs(tmp_path))
