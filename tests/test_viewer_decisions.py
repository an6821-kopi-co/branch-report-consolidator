"""v1.2.0: the in-app issue viewer, HQ decisions made in the app, and the build fingerprint.
No window needed: this tests the logic the window shows (gui_logic.issue_view / record_decision)."""
import csv
import datetime as dt
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import outputs  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture(scope="module")
def run(tmp_path_factory):
    """A generated, validated week shared by the module."""
    d = tmp_path_factory.mktemp("viewer")
    generate_data.run("full", d, 2, 0.3, 6821, WEEK)
    out = d / "reports"
    v, _ = gui_logic.run_validation(d, WEEK, out)
    return d, out, v


def held_rows(v):
    """Held findings on a row that HQ can decide in the app."""
    return [e for e in v.exceptions if e.severity == "Held for review" and e.row is not None
            and gui_logic.issue_view(v, e).decidable]


def test_viewer_shows_the_rows_around_the_mistake_and_marks_the_cell(run):
    """For each row-level finding, the viewer shows the surrounding rows from the file and marks the right cells."""
    _, _, v = run
    row_level = [e for e in v.exceptions if e.row is not None and e.error in gui_logic.PROBLEM_COLUMNS]
    assert row_level, "sample data should have row-level issues"
    for e in row_level:
        iv = gui_logic.issue_view(v, e, context=2)
        rows = [r for r, _ in iv.rows]
        assert e.row in rows and len(rows) <= 5                    # the row itself, two either side
        assert iv.problem_cols, (e.error, iv.header)             # the cell the rule is about is marked
        assert iv.header[iv.problem_cols[0]] in gui_logic.PROBLEM_COLUMNS[e.error]
        assert iv.cell and iv.cell.endswith(str(e.row))          # "Open in Excel at this cell" target
        assert iv.fix == v.cfg["error_fixes"].get(e.error, "")


def test_viewer_reads_the_outlets_own_file_unchanged(run):
    """The viewer shows exactly what is in the outlet's file, and the file is unchanged afterwards (same SHA-256).
    """
    _, _, v = run
    e = held_rows(v)[0]
    f = next(f for f in v.files if f.path.name == e.file)
    before = validate.file_sha256(f.path)
    iv = gui_logic.issue_view(v, e)
    ws = load_workbook(f.path, read_only=True, data_only=True)[e.sheet]
    raw = [c for c in next(ws.iter_rows(min_row=e.row, max_row=e.row, values_only=True))]
    shown = dict(iv.rows)[e.row]
    assert shown == [gui_logic._show(x) for x in raw[:len(iv.header)]]
    assert validate.file_sha256(f.path) == before                 # read-only: outlet data never changes


def test_file_level_and_blocking_issues_take_no_row_decision(run):
    """File-level and blocking findings can't be accepted or rejected, and the viewer says why."""
    _, _, v = run
    for e in v.exceptions:
        iv = gui_logic.issue_view(v, e)
        if e.row is None or e.severity != "Held for review":
            assert not iv.decidable and iv.why_not


def test_unreadable_value_marks_the_named_column():
    """For #25, the columns named in the detail are the ones marked."""
    class E:
        """A minimal stand-in for a #25 finding."""
        error, detail = 25, "E01: Date 'tomorrow' is not a date; Absence code 'XX' is not in the allowed list"
    head = ["Date", "Employee ID", "Role", "Rostered hours", "Actual hours", "Overtime hours", "Absence code"]
    assert gui_logic.problem_columns(E, head) == [0, 6]
    E.detail = "Closed 'maybe' is not Y or N"
    assert gui_logic.problem_columns(E, ["Date", "Closed (Y/N)"]) == [1]


def test_accept_in_the_app_is_saved_logged_and_reversible(run, tmp_path):
    """An Accept in the app is saved to the workbook, logged with who and when, and can be cleared again."""
    d, out, v = run
    e = held_rows(v)[0]
    key = (e.file, e.sheet, e.row, e.error)
    v2, report, book = gui_logic.record_decision(v, out, e, "Accept")
    e2 = next(x for x in v2.exceptions if (x.file, x.sheet, x.row, x.error) == key)
    assert e2.resolution in ("Accepted by HQ", "Accept noted, but the value can't be counted: fix it at source")
    # one record whichever way HQ works: the decision is in the workbook's HQ decision column...
    assert outputs.read_decisions(book, d)[(e.file, e.sheet, e.row)][0] == "Accept"
    # ...the run's Decisions log says what happened to it...
    assert any(x["Row"] == e.row and x["File"] == e.file and x["Outcome"].startswith(("Applied", "Not applied"))
               for x in v2.decision_log)
    # ...and the app's own log says who made it, when, and on which row values
    with open(out / gui_logic.DECISIONS_LOG, newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    last = rows[-1]
    assert (last["File"], last["Sheet"], int(last["Excel row"]), last["Decision"], last["Made in"]) == \
        (e.file, e.sheet, e.row, "Accept", "App")
    assert last["Run by"] == validate.run_user() and len(last["Row check"]) == 12

    v3, _, book = gui_logic.record_decision(v2, out, e2, "")        # clear it again
    e3 = next(x for x in v3.exceptions if (x.file, x.sheet, x.row, x.error) == key)
    assert e3.resolution == "" and (e.file, e.sheet, e.row) not in outputs.read_decisions(book, d)
    with open(out / gui_logic.DECISIONS_LOG, newline="", encoding="utf-8") as fh:
        last = list(csv.DictReader(fh))[-1]
    assert last["Decision"] == "Cleared" and last["Previous decision"] == "Accept"


def test_reject_leaves_the_row_out(run):
    """A Reject keeps the row out of the totals and can be cleared."""
    _, out, v = run
    e = held_rows(v)[-1]
    v2, _, _ = gui_logic.record_decision(v, out, e, "Reject")
    e2 = next(x for x in v2.exceptions if (x.file, x.sheet, x.row, x.error) == (e.file, e.sheet, e.row, e.error))
    assert e2.resolution == "Rejected by HQ"
    gui_logic.record_decision(v2, out, e2, "")


def test_refuses_while_the_workbook_is_open_in_excel(run):
    """With the workbook open in Excel, a decision is refused and nothing is recorded."""
    _, out, v = run
    e = held_rows(v)[0]
    book = outputs.consolidated_path(out, v.week_end)
    lock = book.parent / ("~$" + book.name)                       # what Excel leaves beside an open workbook
    lock.write_text("x")
    before = (out / gui_logic.DECISIONS_LOG).read_text() if (out / gui_logic.DECISIONS_LOG).exists() else ""
    try:
        with pytest.raises(PermissionError, match="open in Excel"):
            gui_logic.record_decision(v, out, e, "Accept")
    finally:
        lock.unlink()
    after = (out / gui_logic.DECISIONS_LOG).read_text() if (out / gui_logic.DECISIONS_LOG).exists() else ""
    assert after == before                                         # nothing recorded


def test_only_held_rows_can_be_decided(run):
    """Only held rows can be decided; trying to accept a blocking finding is an error."""
    _, out, v = run
    other = next(e for e in v.exceptions if e.severity == "Blocking")
    with pytest.raises(ValueError):
        gui_logic.record_decision(v, out, other, "Accept")


def test_build_fingerprint_is_recorded(run, tmp_path, monkeypatch):
    """The build's SHA-256 (or 'not a packaged build' from source) is recorded in the workbook's Run details."""
    _, out, v = run
    assert "not a packaged build" in validate.build_hash()          # from source
    book = outputs.build_workbook(v, tmp_path / "c.xlsx")
    meta = {r[0]: r[1] for r in load_workbook(book)["Run details"].iter_rows(values_only=True) if r and r[0]}
    assert meta["App build (SHA-256)"] == validate.build_hash()
    exe = tmp_path / "BranchReportConsolidator.exe"                  # packaged: the .exe's own SHA-256
    exe.write_bytes(b"pretend exe")
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(exe))
    monkeypatch.setattr(validate, "_BUILD", {})
    assert validate.build_hash() == validate.file_sha256(exe)


def test_release_checksums(tmp_path, monkeypatch):
    """The release packaging writes SHA256SUMS.txt with correct hashes of the zip and the .exe."""
    root = Path(__file__).resolve().parents[1]                       # repository: packaging/; submission: lib/packaging/
    sys.path.insert(0, str(root / "packaging" if (root / "packaging").is_dir() else root / "lib" / "packaging"))
    import build_app
    monkeypatch.setattr(build_app, "DIST", tmp_path)
    monkeypatch.setattr(build_app, "APP_DIR", tmp_path / build_app.NAME)
    build_app.APP_DIR.mkdir()
    exe = build_app.APP_DIR / f"{build_app.NAME}.exe"
    exe.write_bytes(b"exe bytes")
    z = tmp_path / f"{build_app.NAME}-v1.2.0-windows.zip"
    z.write_bytes(b"zip bytes")
    sums = build_app.write_checksums(z, "v1.2.0")
    lines = sums.read_text().splitlines()
    assert lines == [f"{validate.file_sha256(z)}  {z.name}", f"{validate.file_sha256(exe)}  {exe.name}"]
    notes = (tmp_path / "release_hashes.md").read_text()
    assert validate.file_sha256(exe) in notes and "Get-FileHash" in notes and "gh attestation verify" in notes


def test_the_apps_own_reads_dont_count_as_open_in_excel(run):
    """On Windows a file the app itself still has open would look 'open in Excel' and block every decision
    (found by the Windows CI run): reading decisions must release the workbook."""
    d, out, v = run
    book = outputs.build_workbook(v, outputs.consolidated_path(out, v.week_end))
    outputs.read_decisions(book, d)
    gui_logic.run_validation(d, v.week_end, out)
    assert not gui_logic.locked(book)
