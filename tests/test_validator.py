"""pytest: the validator must catch every planted error and raise nothing extra.

Runs the generator into a temporary folder (kit + a 50%-faulty full run), then scores
the validator with evaluate.py. Run from the code folder:  python -m pytest -q
"""
import datetime as dt
import random
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
from evaluate import evaluate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


def test_kit_all_six_errors(tmp_path):
    """The small kit used in the manual test: all its planted errors are caught."""
    generate_data.run("kit", tmp_path, 1, 0.15, 6821, WEEK)
    assert evaluate(tmp_path, {"KC03", "KC11", "KC18", "KC22", "KC27"})


def test_full_run_high_fault_rate(tmp_path):
    """A random seed with half the files faulty: every planted error is caught and nothing extra is raised. The
    seed is printed on failure so it can be reproduced.
    """
    seed = random.randint(1, 10_000)
    generate_data.run("full", tmp_path, 3, 0.5, seed, WEEK)
    assert evaluate(tmp_path, None), f"re-run with seed {seed} to reproduce"


def test_tier2_food_cost_matches_key(tmp_path):
    """Tier 2: the validator's theoretical / actual food cost and unexplained variance must equal the key."""
    from openpyxl import load_workbook
    from validate import Validator
    generate_data.run("full", tmp_path, 2, 0.3, 6821, WEEK)
    key = list(load_workbook(tmp_path / "_facilitator_only" / "answer_key.xlsx")["Correct KPIs"].values)[1:]
    v = Validator(tmp_path, WEEK).run()
    assert v.tier2
    checked = 0
    for f in v.files:
        fc = v.food_cost(f)
        if f.skip_content or not fc or " - Copy" in f.path.name:
            continue
        k = next(r for r in key if r[0] == f.outlet and r[1] == f"{WEEK:%d/%m/%Y}")
        s = v.sales(f.outlet)
        assert abs(100 * fc["actual"] / s - k[10]) < 0.01
        assert abs(fc["unexplained"] - k[11]) < 0.5
        checked += 1
    assert checked >= 30


def test_tier1_kit_unchanged_by_tier2(tmp_path):
    """Switching Tier 2 on must not move a single Tier 1 kit value (it runs on its own random stream)."""
    generate_data.run("kit", tmp_path, 1, 0.15, 6821, WEEK)
    assert not (tmp_path / "recipes.xlsx").exists()
    from openpyxl import load_workbook
    ws = load_workbook(tmp_path / "_facilitator_only" / "answer_key.xlsx")["Correct KPIs"]
    kc22 = next(r for r in ws.values if r[0] == "KC22")
    assert kc22[3] == 1358.31 and kc22[8] == "Provisional"
