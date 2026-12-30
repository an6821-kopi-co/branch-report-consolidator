"""Boundary tests: every threshold is tested exactly ON the line and just past it.

The business rules say "MORE than 3%", "MORE than 35%" etc., so exactly-on-the-line must NOT flag.
Percentages are compared at 2 decimal places (as reported), so float noise can't flip a result.
Small hand-made folders (tests/helpers.py) keep the arithmetic exact.
"""
import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from helpers import (DAYS, TIER2_RECIPES, WEEK, clean_incident, clean_manpower, clean_stock,  # noqa: E402
                     clean_wastage, tier2_mix, write_masters, write_outlet)
from validate import Validator  # noqa: E402


def run(folder, scope=None):
    """Validate the test folder for the test week."""
    return Validator(folder, WEEK, scope).run()


def errors(v, outlet="KC01"):
    """The (rule, Excel row) pairs raised for one outlet, so tests can assert on the exact row."""
    return {(e.error, e.row) for e in v.exceptions if e.outlet == outlet}


def codes(v, outlet="KC01"):
    """The rule numbers raised for one outlet."""
    return {e for e, _ in errors(v, outlet)}


def one_outlet(tmp, daily=1500, **files):
    """Build a one-outlet folder with the given sales and sheets, and validate it."""
    write_masters(tmp, ["KC01"], {"KC01": daily})
    write_outlet(tmp, "KC01", **files)
    return run(tmp)


# ---------- #11 wastage % of sales: threshold 3.0%, weekly sales S$10,500 ----------
@pytest.mark.parametrize("kg, flagged", [(126, False),      # 126 x 2.50 = 315.00 = exactly 3.00%
                                         (126.42, True)])   # 316.05 = 3.01%
def test_11_wastage_threshold(tmp_path, kg, flagged):
    """Wastage exactly at 3.00% of sales is not flagged; one cent over is. Tests the line itself, not just values
    far from it.
    """
    w = clean_wastage(); w["Quantity"] = kg
    assert (11 in codes(one_outlet(tmp_path, wastage=[w]))) == flagged


# ---------- #12 impossible hours: 0..16 allowed ----------
@pytest.mark.parametrize("hours, flagged", [(16.0, False), (16.01, True), (-0.01, True), (0.01, False)])
def test_12_hours_limits(tmp_path, hours, flagged):
    """16 hours is allowed, 16.01 and any negative value are not, and a tiny positive shift is fine."""
    m = clean_manpower(); m[3]["Actual hours"] = hours
    assert ((12, 5) in errors(one_outlet(tmp_path, manpower=m))) == flagged


# ---------- #13 no hours and no reason ----------
@pytest.mark.parametrize("hours, rostered, code, flagged", [
    (None, 8.0, None, True),       # blank hours, no reason
    (None, 8.0, "MC", False),      # blank hours, on medical leave
    (0, 8.0, None, True),          # 0 hours on a rostered shift, no reason = unexplained no-show
    (0, 8.0, "AL", False),
    (0, 0, None, False),           # not rostered that day
])
def test_13_no_show(tmp_path, hours, rostered, code, flagged):
    """Rostered with no actual hours is flagged only when there is no absence code to explain it."""
    m = clean_manpower()
    m[3].update({"Actual hours": hours, "Rostered hours": rostered, "Absence code": code})
    assert ((13, 5) in errors(one_outlet(tmp_path, manpower=m))) == flagged


# ---------- #8 quantity must be a positive number ----------
@pytest.mark.parametrize("qty, flagged", [(0, True), (0.001, False), (-1, True), ("2kg", True), (True, True),
                                          (None, True)])
def test_08_quantity(tmp_path, qty, flagged):
    """Quantities that are zero, negative or text are held; any positive number passes."""
    w = clean_wastage(); w["Quantity"] = qty
    assert ((8, 2) in errors(one_outlet(tmp_path, wastage=[w]))) == flagged


# ---------- #10 / #25 dates: Mon..Sun of the reporting week ----------
@pytest.mark.parametrize("day, expect", [(WEEK, None), (WEEK - dt.timedelta(days=6), None),
                                         (WEEK - dt.timedelta(days=7), 10), (WEEK + dt.timedelta(days=1), 10),
                                         ("22/11/2026", 25), (46348, 25)])   # text, and an Excel serial number
def test_10_dates(tmp_path, day, expect):
    """Wastage dated outside the week, or not a real date, is caught; the week's first and last days are inside."""
    found = {e for e, r in errors(one_outlet(tmp_path, wastage=[clean_wastage(day)])) if r == 2}
    assert found == ({expect} if expect else set())


@pytest.mark.parametrize("day, flagged", [(WEEK, False), (WEEK - dt.timedelta(days=7), True)])
def test_10_manpower_dates(tmp_path, day, flagged):
    """The same date rule applies to the manpower sheet."""
    m = clean_manpower(); m[3]["Date"] = day
    assert ((10, 5) in errors(one_outlet(tmp_path, manpower=m))) == flagged


# ---------- #5 Cover week ----------
def test_05_cover_week(tmp_path):
    """A correct Cover passes; a Cover dated the Saturday is blocked."""
    assert 5 not in codes(one_outlet(tmp_path))
    assert 5 in codes(one_outlet(tmp_path / "b", cover_week=WEEK - dt.timedelta(days=1)))


# ---------- escalation: MORE than 10% of a sheet's rows held -> Blocking ----------
@pytest.mark.parametrize("rows, status", [(10, "Provisional"),     # 1 of 10 held = exactly 10%
                                          (9, "Blocking")])        # 1 of 9 = 11.1%
def test_held_escalation(tmp_path, rows, status):
    """Held rows above 10% of a sheet block the file; at or below the line, the file is only provisional."""
    w = [clean_wastage() for _ in range(rows)]
    w[0]["Item code"] = "IT999"                                      # #7: held
    v = one_outlet(tmp_path, wastage=w)
    assert v.files[0].status == status


# ---------- #14 a trading day with no hours ----------
def test_14_only_on_trading_days(tmp_path):
    """A day with no sales and no hours (outlet closed) is not a missing-hours day."""
    sales = [1500] * 7
    sales[2] = 0                                                     # outlet closed on day 3
    m = [r for r in clean_manpower() if r["Date"] != DAYS[2]]
    write_masters(tmp_path, ["KC01"], {"KC01": sales})
    write_outlet(tmp_path, "KC01", manpower=m)
    assert 14 not in codes(run(tmp_path))
    write_masters(tmp_path / "b", ["KC01"], {"KC01": 1500})          # same hours, but day 3 traded
    write_outlet(tmp_path / "b", "KC01", manpower=m)
    assert 14 in codes(run(tmp_path / "b"))


# ---------- #15 SPLH more than 35% from the chain median ----------
@pytest.mark.parametrize("daily_c, flagged", [(1080, False),     # 7,560 / 56 h = 135 = exactly +35%
                                              (1081, True)])     # 135.125 = +35.13%
def test_15_splh(tmp_path, daily_c, flagged):
    """Productivity is flagged only beyond the configured distance from the chain median: exactly 35% above is
    not flagged, 35.13% is.
    """
    write_masters(tmp_path, ["KC01", "KC02", "KC03"], {"KC01": 800, "KC02": 800, "KC03": daily_c})
    for o in ("KC01", "KC02", "KC03"):
        write_outlet(tmp_path, o)
    assert (15 in codes(run(tmp_path), "KC03")) == flagged


# ---------- Tier 2 ----------
def tier2(tmp, stock, mix_qty=0, weeks=1, prev_stock=None, prev_name=None):
    """Build a one-outlet folder with stock-take sheets (and optionally last week's), and validate it."""
    write_masters(tmp, ["KC01"], {"KC01": 1500}, weeks=weeks, recipes=TIER2_RECIPES, mix=tier2_mix("KC01", mix_qty))
    if prev_stock is not None:
        pw = WEEK - dt.timedelta(days=7)
        write_outlet(tmp, "KC01", week_end=pw, stock=prev_stock, name=prev_name)
    write_outlet(tmp, "KC01", stock=stock)
    return run(tmp)


@pytest.mark.parametrize("closing, flagged", [(10, False), (10.01, True)])
def test_17_closing_vs_available(tmp_path, closing, flagged):
    """A closing count above opening plus received is held; equal to it is fine."""
    s = clean_stock(); s[0]["Closing counted qty"] = closing            # opening 10 + received 0
    assert ((17, 2) in errors(tier2(tmp_path, s))) == flagged


@pytest.mark.parametrize("opening, flagged", [(10, False), (10.01, True)])
def test_16_opening_vs_last_week(tmp_path, opening, flagged):
    """This week's opening must equal last week's closing; any difference is held."""
    s = clean_stock(); s[0]["Opening qty"] = opening; s[0]["Closing counted qty"] = opening
    assert ((16, 2) in errors(tier2(tmp_path, s, weeks=2, prev_stock=clean_stock()))) == flagged


def test_16_finds_last_week_even_if_misnamed(tmp_path):
    """Last week's closing is found even if last week's file was misnamed, so the check isn't lost to a naming
    slip.
    """
    s = clean_stock(); s[0]["Opening qty"] = 12; s[0]["Closing counted qty"] = 12
    v = tier2(tmp_path, s, weeks=2, prev_stock=clean_stock(), prev_name="KC01 ops report.xlsx")
    assert (16, 2) in errors(v)


def test_18_not_counted(tmp_path):
    """An item left uncounted (blank closing) is held."""
    s = clean_stock(); s[1]["Closing counted qty"] = None
    assert (18, 3) in errors(tier2(tmp_path, s))


@pytest.mark.parametrize("change, row", [
    ({"Opening qty": "ten"}, 2), ({"Received qty": None}, 2), ({"Closing counted qty": -1}, 2),
    ({"Item code": "IT999"}, 2), ({"Item code": "IT002"}, 3),          # unknown item; duplicate (2nd copy)
])
def test_25_stock_values(tmp_path, change, row):
    """Stock values that can't be read (text, negative, blank) are held by the safety net, on the right row."""
    s = clean_stock(); s[0].update(change)
    assert (25, row) in errors(tier2(tmp_path, s))


def test_25_missing_stock_row(tmp_path):
    """An item missing from the stock take altogether is reported."""
    assert (25, None) in errors(tier2(tmp_path, clean_stock()[1:]))


def usage(pcs=0, kg=0.0):
    """Stock take where actual usage = pcs x S$1 (croissant) + kg x S$2.50 (beans)."""
    s = clean_stock()
    s[0].update({"Opening qty": 1000, "Closing counted qty": round(1000 - kg, 2)})
    s[2].update({"Opening qty": 5000, "Closing counted qty": 5000 - pcs})
    return s


# Weekly sales S$10,500. Food cost band 15-35%: 15% = S$1,575, 35% = S$3,675.
@pytest.mark.parametrize("pcs, kg, flagged", [(1575, 0, False), (1573, 0.38, True),   # 15.00% / 14.99%
                                              (3675, 0, False), (3676, 0.02, True)])   # 35.00% / 35.01%
def test_19_food_cost_band(tmp_path, pcs, kg, flagged):
    """Food cost outside the band is flagged, inside it is not, at the band's edges."""
    assert (19 in codes(tier2(tmp_path, usage(pcs, kg)))) == flagged


# Unexplained = actual - theoretical - logged wastage (S$5). 2% of sales = S$210.
@pytest.mark.parametrize("pcs, kg, flagged", [(215, 0, False),       # 215 - 5 = 210 = exactly 2.00%
                                              (216, 0.02, True)])    # 211.05 = 2.01%
def test_23_unexplained(tmp_path, pcs, kg, flagged):
    """Unexplained usage beyond the threshold is flagged, at the threshold it is not."""
    assert (23 in codes(tier2(tmp_path, usage(pcs, kg)))) == flagged


def test_23_negative_variance_also_flags(tmp_path):
    """Usage far below what sales need (a negative variance) is flagged too, since it usually means a counting
    error.
    """
    # 30 drinks/day x 7 x 0.5 L x S$2 = S$210 theoretical, nothing actually used: -S$215 = -2.05%
    assert 23 in codes(tier2(tmp_path, clean_stock(), mix_qty=30))


def test_24_menu_item_without_recipe(tmp_path):
    """A menu item sold with no recipe is reported, because the stock maths can't account for it."""
    mix = tier2_mix("KC01", 5) + [{"Outlet code": "KC01", "Date": DAYS[0], "Menu code": "M99",
                                   "Menu item": "Mystery", "Quantity sold": 3, "Revenue (S$)": 15}]
    write_masters(tmp_path, ["KC01"], {"KC01": 1500}, recipes=TIER2_RECIPES, mix=mix)
    write_outlet(tmp_path, "KC01", stock=clean_stock())
    assert 24 in codes(run(tmp_path))


# ---------- #25 manpower values the validator can't interpret ----------
@pytest.mark.parametrize("col, value", [("Actual hours", "8h"), ("Actual hours", True), ("Date", "Mon"),
                                        ("Rostered hours", -8), ("Absence code", "Sick")])
def test_25_manpower_values(tmp_path, col, value):
    """Manpower values that can't be read are held by the safety net, with the column named."""
    m = clean_manpower(); m[3][col] = value
    assert (25, 5) in errors(one_outlet(tmp_path, manpower=m))


# ---------- #26 the validator's own failures never pass a file ----------
def test_26_crash_blocks_only_that_file(tmp_path, monkeypatch):
    """A crash in one file's checks blocks that file only; the other outlet is checked normally."""
    write_masters(tmp_path, ["KC01", "KC02"], {"KC01": 1500, "KC02": 1500})
    write_outlet(tmp_path, "KC01")
    write_outlet(tmp_path, "KC02")
    original = Validator._check_wastage

    def boom(self, f):
        """Simulated bug: the wastage check crashes on KC01 only."""
        if f.outlet == "KC01":
            raise ValueError("simulated bug")
        return original(self, f)
    monkeypatch.setattr(Validator, "_check_wastage", boom)
    v = run(tmp_path)
    status = {f.outlet: f.status for f in v.files}
    assert 26 in codes(v, "KC01") and status["KC01"] == "Blocking"
    assert status["KC02"] == "OK"                                       # the run carries on


def test_26_self_check_catches_silent_hold(tmp_path, monkeypatch):
    """The self-check catches a bug that holds a row without giving a reason, so a row can never be held invisibly.
    """
    original = Validator._check_manpower

    def sloppy(self, f):                                                 # a "bug": holds a row, gives no reason
        """Simulated bug: runs the real check, then holds a row without any finding."""
        original(self, f)
        f.manpower[0]["_held"] = True
    monkeypatch.setattr(Validator, "_check_manpower", sloppy)
    v = one_outlet(tmp_path)
    assert 26 in codes(v) and v.files[0].status == "Blocking"


# ---------- Tier 3 incidents: #20 serious with no action, #21 food safety (always escalated) ----------
def incidents_case(tmp, rows):
    """Build a one-outlet folder with the given incident rows (and a clean stock take), and validate it."""
    write_masters(tmp, ["KC01"], {"KC01": 1500}, recipes=TIER2_RECIPES, mix=tier2_mix("KC01", 5))
    write_outlet(tmp, "KC01", stock=clean_stock(), incidents=rows)
    return run(tmp)


@pytest.mark.parametrize("change, expect", [
    ({}, set()),                                                         # minor, handled
    ({"Severity": 3}, set()),                                            # serious but acted on
    ({"Severity": 3, "Action taken": None}, {20}),
    ({"Severity": 3, "Action taken": "   "}, {20}),                      # spaces only = no action
    ({"Severity": 2, "Action taken": None}, set()),                      # not serious: no escalation
    ({"Type": "Food safety"}, {21}),                                     # always, even minor and handled
    ({"Type": "Food Safety "}, {21, 25}),                                # typo: still escalated, and held
    ({"Severity": "3", "Action taken": None}, {20, 25}),                 # 3 typed as text: still escalated
    ({"Severity": 4}, {25}), ({"Closed (Y/N)": "maybe"}, {25}), ({"Type": "Fire"}, {25}),
    ({"Date": WEEK - dt.timedelta(days=7)}, {10}),
])
def test_incident_rules(tmp_path, change, expect):
    """Each incident case gets exactly the expected escalation (#20, #21) or none."""
    v = incidents_case(tmp_path, [clean_incident(**change)])
    assert {e for e, r in errors(v) if r == 2} == expect


def test_incident_counts_and_escalate_column(tmp_path):
    """Incident counts (logged, open, escalated) are right, and the report shows who each escalation goes to."""
    from openpyxl import load_workbook
    rows = [clean_incident(), clean_incident(Type="Food safety", **{"Closed (Y/N)": "N"}),
            clean_incident(Severity=3, **{"Action taken": None, "Closed (Y/N)": "N"})]
    v = incidents_case(tmp_path, rows)
    assert v.incident_counts(v.files[0]) == {"incidents": 3, "open": 2, "escalations": 2}
    v.write_report(tmp_path / "report.xlsx")
    ex = list(load_workbook(tmp_path / "report.xlsx")["Exceptions"].values)
    head = ex[0]
    escal = {r[head.index("Error #")]: r[head.index("Escalate to")] for r in ex[1:]}
    assert escal[20] == escal[21] == "Area manager"


def test_missing_incidents_sheet_blocks(tmp_path):
    """A file without its Incidents sheet is blocked as structurally incomplete (#6)."""
    write_masters(tmp_path, ["KC01"], {"KC01": 1500}, recipes=TIER2_RECIPES, mix=tier2_mix("KC01", 5))
    path = write_outlet(tmp_path, "KC01", stock=clean_stock())
    from openpyxl import load_workbook
    wb = load_workbook(path); del wb["Incidents"]; wb.save(path)
    v = run(tmp_path)
    assert 6 in codes(v) and v.files[0].status == "Blocking"
