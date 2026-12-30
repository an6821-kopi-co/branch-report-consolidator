"""v1.1: targets (suggested by the app, set by HQ), 8-week trends, quarters and the charts in each branch's note."""
import datetime as dt
import json
import shutil
import sys
from pathlib import Path

import pytest
from docx import Document
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
import insights  # noqa: E402
import mailer  # noqa: E402
import outputs  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture(scope="module")
def base(tmp_path_factory):
    """Five generated weeks shared by the module, enough history for trends."""
    d = tmp_path_factory.mktemp("ins")
    generate_data.run("full", d, 5, 0.1, 6821, WEEK, answer_key=False)
    return d


@pytest.fixture
def data(base, tmp_path):
    """A private copy of the shared data, so each test can save targets safely."""
    d = tmp_path / "data"
    shutil.copytree(base, d)
    return d


def set_targets(path: Path, values: dict):
    """values: {(code, header): value}: what HQ would type into targets.xlsx."""
    wb = load_workbook(path)
    ws = wb["Targets"]
    head = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        for (code, header), x in values.items():
            if row[0].value == code:
                row[head.index(header)].value = x
    wb.save(path)


def test_suggestions_are_the_branchs_own_average_and_never_used(data):
    """Suggested targets are the branch's own average, shown in grey, and never used as targets until HQ types one.
    """
    v = validate.Validator(data, WEEK).run()
    hist, _ = insights.context(v)
    path = insights.make_targets_sheet(v, hist)
    ws = load_workbook(path)["Targets"]
    head = [c.value for c in ws[1]]
    row = next(r for r in ws.iter_rows(min_row=2) if r[0].value == "KC01")
    vals = [x for x in insights.series(hist, "KC01", "wastage_pct") if x is not None]
    assert row[head.index("Suggested: Wastage, % of sales")].value == pytest.approx(sum(vals) / len(vals), abs=0.01)
    assert row[head.index("Suggested: Wastage, % of sales")].font.color.rgb.endswith("8A8A8A")     # grey
    assert row[head.index("HQ target: Wastage, % of sales")].value is None
    assert insights.read_targets(path, v.outlets)[0] == {}                  # suggestions alone set nothing


def test_hq_targets_are_kept_when_suggestions_refresh_and_bad_ones_refused(data):
    """Refreshing the suggestions keeps HQ's targets, and targets that aren't numbers or are implausible are
    refused and reported.
    """
    v = validate.Validator(data, WEEK).run()
    path = insights.make_targets_sheet(v)
    set_targets(path, {("KC01", "HQ target: Wastage, % of sales"): 1.5, ("KC01", "Set by"): "Ops lead",
                       ("KC02", "HQ target: Sales per labour hour"): "fifty",
                       ("KC03", "HQ target: Wastage, % of sales"): 75})
    insights.make_targets_sheet(v)                                          # refresh: HQ's entries stay
    targets, problems = insights.read_targets(path, v.outlets)
    assert targets == {"KC01": {"wastage_pct": 1.5}}
    assert any("isn't a number" in p for p in problems) and any("outside" in p for p in problems)
    ws = load_workbook(path)["Targets"]
    head = [c.value for c in ws[1]]
    row = next(r for r in ws.iter_rows(min_row=2) if r[0].value == "KC01")
    assert row[head.index("Set by")].value == "Ops lead"


def test_target_changes_are_logged_and_the_file_fingerprinted(data, caplog):
    """Every change to a target is logged (old and new value), and the targets file's fingerprint is recorded."""
    v = validate.Validator(data, WEEK).run()
    path = insights.make_targets_sheet(v)
    set_targets(path, {("KC05", "HQ target: Wastage, % of sales"): 1.4})
    insights.load_targets(validate.Validator(data, WEEK).run())
    set_targets(path, {("KC05", "HQ target: Wastage, % of sales"): 1.2})
    with caplog.at_level("INFO", logger="kopi"):
        insights.load_targets(validate.Validator(data, WEEK).run())
    assert "KC05 Wastage, % of sales: 1.4 -> 1.2" in caplog.text
    v2 = validate.Validator(data, WEEK).run()
    assert any(i["File"] == "targets.xlsx" for i in v2.inputs)            # in Run details, with its SHA-256


def test_history_cache_is_reused_only_while_files_are_unchanged(data):
    """Cached figures for an earlier week are reused only while that week's files are unchanged; a changed file is
    recomputed.
    """
    earlier = insights.earlier_weeks(data, WEEK, 7)
    assert len(earlier) == 4
    w = earlier[-1]
    first = insights.week_kpis(data, w)
    cache = data / insights.CACHE_DIR / f"kpis_{w:%Y%m%d}.json"
    saved = json.loads(cache.read_text())
    saved["rows"][0]["wastage_pct"] = -99                                   # prove the next read uses the cache
    cache.write_text(json.dumps(saved))
    assert insights.week_kpis(data, w)[0]["wastage_pct"] == -99
    f = next((data / "outlet_files").glob(f"*-KC01-{w:%Y%m%d}.xlsx"))
    wb = load_workbook(f)
    wb.save(f)                                                              # any change to an input file...
    assert insights.week_kpis(data, w)[0]["wastage_pct"] == first[0]["wastage_pct"]   # ...means a fresh check


@pytest.mark.parametrize("values,better,word", [
    ([2.0, 1.9, 1.8, 1.7, 1.6], "low", "improving"),
    ([2.0, 1.9, 1.8, 1.7, 1.6], "high", "getting worse"),
    ([50, 50.2, 49.9, 50.1, 50], "high", "steady"),
    ([2.0, None, None, 1.7], "low", "not enough history"),
])
def test_direction_in_plain_words(values, better, word):
    """Trends are described in plain words (improving, steady, worsening), or not claimed without enough weeks."""
    assert insights.direction(values, better).startswith(word)


def test_quarter_never_ranks_and_needs_enough_branches():
    """Quarters are given the right way round for 'lower is better' and 'higher is better', never as ranks, and not
    at all for small groups.
    """
    rows = [{"code": f"K{i}", "live": True, "x": float(i)} for i in range(1, 13)]
    assert insights.quarter(rows, "K1", "x", "low") == "Top quarter"
    assert insights.quarter(rows, "K12", "x", "low") == "Bottom quarter"
    assert insights.quarter(rows, "K12", "x", "high") == "Top quarter"
    assert insights.quarter(rows[:5], "K1", "x", "low") == "-"


def test_note_has_targets_quarter_charts_and_trend(data):
    """A branch note shows its targets, quarter, both charts and the trend lines."""
    v = validate.Validator(data, WEEK).run()
    path = insights.make_targets_sheet(v)
    set_targets(path, {("KC01", "HQ target: Wastage, % of sales"): 9.9})
    v = validate.Validator(data, WEEK).run()
    notes = outputs.build_notes(v, data / "reports")
    doc = Document(next(p for p in notes if p.name.startswith("KC01")))
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "Your last 5 weeks" in text and "at or better than your target" in text
    assert len(doc.inline_shapes) == 2                                      # this week + trend charts
    cells = [c.text for t in doc.tables for row in t.rows for c in row.cells]
    assert "9.90%" in cells and "Met" in cells and any("quarter" in c for c in cells)
    assert not (data / "reports" / f"notes_{WEEK:%Y%m%d}" / "_charts").exists()


def test_clean_branch_email_carries_the_headline(data):
    """A clean branch's email includes the one-line headline with its targets."""
    v = validate.Validator(data, WEEK).run()
    path = insights.make_targets_sheet(v)
    set_targets(path, {(c, "HQ target: Wastage, % of sales"): 9.9 for c in v.outlets})
    v = validate.Validator(data, WEEK).run()
    drafts = mailer.plan(v, data / "reports", now=dt.datetime(2026, 11, 23, 13))
    ok = next(d for d in drafts if d.kind == "ok")
    assert "This week: Wastage, % of sales" in ok.body and "target 9.90%: met" in ok.body


def test_reused_charts_show_every_week_and_each_branchs_own_data(data, tmp_path):
    """Reusing one chart figure for speed never leaks one branch's data into the next, and every week is labelled.
    """
    v = validate.Validator(data, WEEK).run()
    hist, targets = insights.context(v)
    a = insights.chart_trend(insights.outlet_view(v, hist, targets, "KC01"), hist["weeks"], "KC01", tmp_path / "a.png")
    fig, parts = insights._FIGS[("trend", len(insights.measures(v)), tuple(hist["weeks"]))]
    ax, chain, mine, _ = parts[0]
    assert ax.get_xlim()[1] >= len(hist["weeks"]) - 1                  # the latest week is on the chart
    assert ax.get_xticklabels()[-1].get_text() == f"{WEEK:%d %b}"
    b = insights.chart_trend(insights.outlet_view(v, hist, targets, "KC02"), hist["weeks"], "KC02", tmp_path / "b.png")
    want = [x for x in insights.series(hist, "KC02", "wastage_pct")]
    got = [None if y != y else round(y, 2) for y in mine.get_ydata()]  # NaN -> None
    assert got == want and a.read_bytes() != b.read_bytes()
