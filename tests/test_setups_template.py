"""The second ready-made setup (GreenBasket mini-mart) and the blank-template builder.

* The mini-mart runs on the same code with only its own config.yaml: every planted error is caught,
  nothing else is flagged, and the outputs build.
* A blank template, filled with a real outlet's figures, validates exactly like the original file:
  same status and the same exceptions. So the template can't drift from the rules it is checked against.
"""
import datetime as dt
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import evaluate  # noqa: E402
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import outputs  # noqa: E402
import template  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture(scope="module")
def minimart(tmp_path_factory):
    """Generated mini-mart data shared by the module."""
    d = tmp_path_factory.mktemp("minimart")
    generate_data.run("full", d, 2, 0.5, 11, WEEK, setup="minimart")
    return d


@pytest.fixture(scope="module")
def cafe(tmp_path_factory):
    """Generated café data shared by the module."""
    d = tmp_path_factory.mktemp("cafe")
    generate_data.run("full", d, 2, 0.3, 6821, WEEK)
    return d


def test_setup_is_listed_and_carries_its_rules(minimart):
    """The mini-mart setup is listed and its data folder carries its own settings, while the main café settings are
    untouched.
    """
    assert "minimart" in generate_data.setups()
    assert (minimart / "config.yaml").exists()
    assert validate.load_config(minimart)["company"] == "GreenBasket Mini-Mart"
    assert validate.load_config(None)["company"] == "Kopi & Co"          # the main config is untouched
    names = [p.name for p in (minimart / "outlet_files").glob("*.xlsx")]
    assert names and all(n.startswith("STR-GB") or not n.startswith("OPS") for n in names)
    assert gui_logic.available_weeks(minimart)[0] == WEEK                # STR- names are understood


@pytest.mark.parametrize("seed", [1, 2, 3])
def test_minimart_every_planted_error_caught_nothing_else(tmp_path, seed):
    """On the second chain, every planted error is caught and nothing else is flagged, which shows the rules aren't
    tied to one company.
    """
    generate_data.run("full", tmp_path, 3, 0.5, seed, WEEK, setup="minimart")
    assert evaluate.evaluate(tmp_path, None)


def test_minimart_has_no_stock_take_and_outputs_build(minimart, tmp_path):
    """A chain without a stock take runs only the rules it can, and every output still builds."""
    v = validate.Validator(minimart, WEEK).run()
    assert not v.tier2
    assert {e.error for e in v.exceptions} <= set(range(1, 16)) | {22, 25, 26}
    for kind in ("workbook", "notes", "deck"):
        assert gui_logic.build_output(kind, v, minimart, tmp_path).exists()
    th = gui_logic.read_thresholds(minimart)
    assert th["wastage_pct_of_sales_warn"] == 2.0 and "food_cost_low" not in th


def test_thresholds_save_to_the_setup_file(minimart, tmp_path):
    """Thresholds edited for the mini-mart are saved to its own settings file, not the café's."""
    d = tmp_path / "mm"
    shutil.copytree(minimart, d)
    vals = gui_logic.read_thresholds(d)
    vals["wastage_pct_of_sales_warn"] = 2.5
    clean, problems = gui_logic.check_thresholds({k: str(v) for k, v in vals.items()})
    assert not problems
    gui_logic.save_thresholds(clean, validate.config_path(d))
    assert validate.load_config(d)["thresholds"]["wastage_pct_of_sales_warn"] == 2.5
    assert validate.load_config(None)["thresholds"]["wastage_pct_of_sales_warn"] == 3.0


def _fill(template_path: Path, original: Path, cfg: dict, out: Path) -> None:
    """Copy an outlet's Cover answers and rows into the blank template, as a branch would."""
    t, o = load_workbook(template_path), load_workbook(original)
    cov_t, cov_o = t[cfg["sheets"]["cover"]], o[cfg["sheets"]["cover"]]
    answers = {a: b for a, b in cov_o.iter_rows(min_col=1, max_col=2, values_only=True) if a}
    for row in cov_t.iter_rows(min_col=1, max_col=2):
        if row[0].value in answers:
            row[1].value = answers[row[0].value]
    for key in ("wastage", "manpower", "stock_take", "incidents"):
        name = cfg["sheets"].get(key)
        if not name or name not in o.sheetnames:
            continue
        ws = t[name]
        assert [c.value for c in ws[1]] == [c.value for c in o[name][1]], f"{name}: headers differ"
        ws.delete_rows(2, ws.max_row)                          # drop the pre-filled stock items
        for r in o[name].iter_rows(min_row=2, values_only=True):
            ws.append(list(r))
    t.save(out)


@pytest.mark.parametrize("which", ["cafe", "minimart"])
def test_filled_template_validates_like_the_original(which, request, tmp_path):
    """A blank template filled with a real file's data validates the same as the original, so the template matches
    the rules exactly.
    """
    src = request.getfixturevalue(which)
    d = tmp_path / which
    shutil.copytree(src, d)
    cfg = validate.load_config(d)
    blank = template.build_template(d, tmp_path / "blank.xlsx")
    wb = load_workbook(blank)
    assert cfg["sheets"]["cover"] in wb.sheetnames and wb["Lists"].sheet_state == "hidden"

    before = validate.Validator(d, WEEK).run()
    checked = 0
    for f in before.files:
        if f.status == "Blocking" or not f.path.exists():
            continue                                           # structurally broken files can't be re-typed
        _fill(blank, f.path, cfg, f.path)                      # replace the file with the filled template
        checked += 1
        if checked == 6:
            break
    after = validate.Validator(d, WEEK).run()
    key = lambda v: sorted((e.outlet, e.error, e.sheet, e.row) for e in v.exceptions)  # noqa: E731
    assert checked >= 3
    assert key(after) == key(before)
    assert {f.outlet: f.status for f in after.files} == {f.outlet: f.status for f in before.files}


def test_blank_template_for_cafe_lists_every_stock_item(cafe, tmp_path):
    """The café template's stock-take sheet lists every item in the master, with dropdowns."""
    p = template.build_template(cafe, tmp_path / "t.xlsx")
    cfg = validate.load_config(cafe)
    ws = load_workbook(p)[cfg["sheets"]["stock_take"]]
    n_items = load_workbook(cafe / "item_master.xlsx").active.max_row - 1
    assert ws.max_row - 1 == n_items
    assert load_workbook(p)[cfg["sheets"]["cover"]]["B8"].value == cfg["template_version"]


def test_template_without_masters_still_builds(tmp_path):
    """A template can be made before any master exists."""
    p = template.build_template(None, tmp_path / "t.xlsx")
    assert "Item list" not in load_workbook(p).sheetnames
