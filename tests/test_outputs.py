"""Outputs: consolidated workbook, HQ decisions round trip, outlet notes, flash deck."""
import datetime as dt
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import generate_data  # noqa: E402
import outputs  # noqa: E402
from deck import build_deck  # noqa: E402
from helpers import DAYS, WEEK, clean_wastage, write_masters, write_outlet  # noqa: E402
from validate import Validator  # noqa: E402


@pytest.fixture(scope="module")
def full(tmp_path_factory):
    """Three generated weeks with faults, validated once and shared by the module."""
    d = tmp_path_factory.mktemp("full")
    generate_data.run("full", d, 3, 0.3, 6821, WEEK)
    v = Validator(d, WEEK).run()
    return d, v


def sheet_rows(ws):
    """Header and data rows of a worksheet."""
    rows = list(ws.values)
    return rows[0], rows[1:]


# ---------- consolidated workbook ----------
def test_workbook_structure_and_rules(full, tmp_path):
    """The workbook has its sheets in order, blocked files appear only in Not consolidated, and each row shows its
    status and issue.
    """
    folder, v = full
    path = outputs.build_workbook(v, tmp_path / "c.xlsx")
    wb = load_workbook(path)
    assert wb.sheetnames[:3] == ["Read me", "Outlet summary", "Exceptions"]
    assert {"Wastage", "Manpower", "Stock take", "Incidents", "Not consolidated"} <= set(wb.sheetnames)
    blocked = {f.path.name for f in v.files if f.status == "Blocking"}
    head, rows = sheet_rows(wb["Wastage"])
    files_in = {r[head.index("Source file")] for r in rows}
    assert blocked and not (files_in & blocked)                           # blocked files never consolidated
    # held rows: amber, not in KPIs, and the counted total matches the validator exactly
    st, inkpi, cost = head.index("Status"), head.index("In KPIs"), head.index("Cost (S$)")
    held = [i for i, r in enumerate(rows, 2) if r[st] == "Held for review"]
    assert held and all(wb["Wastage"].cell(i, 1).fill.fgColor.rgb.endswith("FCE5B4") for i in held)
    assert all(rows[i - 2][inkpi] == "No" for i in held)
    counted = sum(r[cost] for r in rows if r[inkpi] == "Yes")
    live = [f for f in v.files if not f.skip_content and f.status != "Blocking"]
    assert counted == pytest.approx(sum(v.wastage_cost(f) for f in live), abs=0.05)
    # the HQ decision column offers Accept/Reject
    assert any('"Accept,Reject"' in dv.formula1 for dv in wb["Wastage"].data_validations.dataValidation)


def test_every_exception_links_to_its_cell(full, tmp_path):
    """Every exception links to its row (or to the outlet or Not consolidated for file-level issues), so evidence
    is one click away.
    """
    folder, v = full
    wb = load_workbook(outputs.build_workbook(v, tmp_path / "c.xlsx"))
    ws = wb["Exceptions"]
    head = [c.value for c in ws[1]]
    linked = 0
    in_master = set(v.outlets)
    for r in range(2, ws.max_row + 1):
        cell = ws.cell(r, head.index("Go to") + 1)
        if ws.cell(r, 1).value not in in_master:            # e.g. #22: a POS outlet with no row anywhere
            continue
        assert cell.hyperlink, f"exception on row {r} has no link"
        target = cell.hyperlink.location or cell.hyperlink.target
        sheet, ref = target.lstrip("#").rsplit("!", 1)
        sheet = sheet.strip("'")
        row_no = int(ref[1:])
        row_head = [c.value for c in wb[sheet][1]]
        if sheet in ("Wastage", "Manpower", "Stock take", "Incidents"):
            src = wb[sheet].cell(row_no, row_head.index("Source row") + 1).value
            assert src == ws.cell(r, head.index("Row") + 1).value             # lands on the right row
            linked += 1
        else:
            assert wb[sheet].cell(row_no, 1).value == ws.cell(r, 1).value     # the right outlet
    assert linked > 0


def test_outlet_summary_totals_are_formulas(full, tmp_path):
    """Chain totals are live Excel formulas, so HQ can check them and they update if a cell is corrected."""
    _, v = full
    ws = load_workbook(outputs.build_workbook(v, tmp_path / "c.xlsx"))["Outlet summary"]
    last = [c.value for c in ws[ws.max_row]]
    assert last[0] == "Chain" and str(last[4]).startswith("=SUM(")
    assert ws.max_row == len(v.outlets) + 2                                  # header + outlets + chain row


def test_previous_workbook_is_kept(full, tmp_path):
    """Rebuilding the workbook keeps the previous copy, so decisions typed into it are never lost."""
    _, v = full
    p = tmp_path / "c.xlsx"
    outputs.build_workbook(v, p)
    outputs.build_workbook(v, p)
    assert p.with_suffix(".prev.xlsx").exists()


# ---------- HQ decisions: Accept / Reject round trip ----------
CLEAN = 21          # clean rows first, so 2 held rows stay under the 10% escalation (2 of 23 = 8.7%)
LATE, TEXT = CLEAN + 2, CLEAN + 3                       # Excel rows of the two held rows


def decision_case(tmp, late_qty=2):
    """One outlet: 21 clean wastage rows (S$5 each), then an out-of-week date (#10, countable) and a
    '2kg' quantity (#8, not countable)."""
    write_masters(tmp, ["KC01"], {"KC01": 1500})
    late = clean_wastage(WEEK - dt.timedelta(days=8)); late["Quantity"] = late_qty
    text = clean_wastage(DAYS[2]); text["Quantity"] = "2kg"
    write_outlet(tmp, "KC01", wastage=[clean_wastage() for _ in range(CLEAN)] + [late, text])
    return tmp


def decide(book: Path, choices: dict):
    """Type HQ decisions into the workbook's decision column, as HQ would in Excel."""
    wb = load_workbook(book)
    ws = wb["Wastage"]
    head = [c.value for c in ws[1]]
    for r in range(2, ws.max_row + 1):
        src = ws.cell(r, head.index("Source row") + 1).value
        if src in choices:
            ws.cell(r, head.index("HQ decision") + 1, choices[src])
    wb.save(book)


def test_accept_counts_a_countable_row_only(tmp_path):
    """Accepting a row counts it only if its value can be counted: a late-dated row joins the totals, a text
    quantity can't.
    """
    folder = decision_case(tmp_path / "in")
    v0 = Validator(folder, WEEK).run()
    f0 = v0.files[0]
    assert f0.status == "Provisional" and v0.wastage_cost(f0) == 105.0
    book = outputs.build_workbook(v0, tmp_path / "c.xlsx")
    decide(book, {LATE: "Accept", TEXT: "Accept"})
    v1 = Validator(folder, WEEK, decisions=outputs.read_decisions(book)).run()
    f1 = v1.files[0]
    assert v1.wastage_cost(f1) == 110.0                          # the late row now counts (2 x S$2.50)
    res = {e.row: e.resolution for e in v1.exceptions}
    assert res[LATE] == "Accepted by HQ" and "can't be counted" in res[TEXT]
    assert f1.status == "Provisional"                            # "2kg" still needs the outlet to fix it
    assert not [e for e in v1.exceptions if e.error == 26]       # self-check still passes


def test_reject_resolves_and_decisions_carry_forward(tmp_path):
    """A rejected row stays out, the file's status updates, and decisions carry into the next run."""
    folder = decision_case(tmp_path / "in")
    book = outputs.build_workbook(Validator(folder, WEEK).run(), tmp_path / "c.xlsx")
    decide(book, {LATE: "Accept", TEXT: "Reject"})
    v = Validator(folder, WEEK, decisions=outputs.read_decisions(book)).run()
    assert v.files[0].status == "OK" and v.wastage_cost(v.files[0]) == 110.0
    # rebuilding the workbook keeps HQ's decisions in the column
    outputs.build_workbook(v, book)
    assert outputs.read_decisions(book) == outputs.read_decisions(book.with_suffix(".prev.xlsx"))


def test_decision_ignored_if_the_outlet_changed_the_row(tmp_path):
    """If the outlet resubmits with a different value on a decided row, the old decision is not applied to the new
    number.
    """
    folder = decision_case(tmp_path / "in")
    book = outputs.build_workbook(Validator(folder, WEEK).run(), tmp_path / "c.xlsx")
    decide(book, {LATE: "Accept"})
    decision_case(folder, late_qty=40)                           # the outlet resubmits with 40 kg on that row
    v = Validator(folder, WEEK, decisions=outputs.read_decisions(book)).run()
    assert v.wastage_cost(v.files[0]) == 105.0                   # the 40 kg row is NOT counted on an old Accept
    assert all(e.resolution == "" for e in v.exceptions)


# ---------- outlet notes ----------
def test_one_note_per_outlet_with_its_fixes(full, tmp_path):
    """One note per outlet, missing outlets included, each listing its fixes, with HQ-only issues left out."""
    from docx import Document
    _, v = full
    paths = outputs.build_notes(v, tmp_path)
    assert len(paths) == len(v.outlets)
    kpis = {k["code"]: k for k in outputs.outlet_kpis(v)}
    missing = [c for c, k in kpis.items() if k["status"] == "Missing"]
    for p in paths:
        code = p.name.split("_")[0]
        text = "\n".join(par.text for par in Document(p).paragraphs)
        cells = " ".join(c.text for t in Document(p).tables for row in t.rows for c in row.cells)
        assert code in text
        mine = [e for e in v.exceptions if e.outlet == code and e.error not in (22, 24)]
        if code in missing:
            assert "haven't received" in text
        elif mine:
            assert "What to do" in cells and all(str(e.row) in cells for e in mine if e.row)
        else:
            assert "Nothing this week" in text


# ---------- flash deck ----------
def test_deck_builds_with_sane_numbers(full, tmp_path):
    """The deck builds with figures in sensible ranges, which caught a real bug: food cost multiplied by 100 twice.
    """
    from pptx import Presentation
    folder, v = full
    hist = outputs.history(folder, WEEK, v)
    assert [h["week"] for h in hist] == sorted(h["week"] for h in hist) and hist[-1]["week"] == WEEK
    chain = outputs.chain_kpis(v)
    assert 10 < chain["act_fc"] < 40                       # a percentage, not x100 (bug caught in review)
    path = build_deck(v, tmp_path / "d.pptx", hist)
    prs = Presentation(path)
    assert len(prs.slides) >= 8
    text = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
    assert f"{WEEK:%d %b %Y}" in text and "This week's actions" in text
    charts = [sh.chart for s in prs.slides for sh in s.shapes if sh.has_chart]
    assert len(charts) >= 5
    blocked_or_missing = {k["code"] for k in outputs.outlet_kpis(v) if not k["live"]}
    for c in charts:                                       # blocked or missing outlets never appear in a chart
        cats = {str(x).rstrip(" *") for x in c.plots[0].categories}
        assert not (cats & blocked_or_missing)
