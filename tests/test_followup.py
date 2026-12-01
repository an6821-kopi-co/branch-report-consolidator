"""Follow-up tracker, email drafts and the deadline settings.

The tracker is checked as a sequence of days, the way HQ would use it: validate before the deadline, after it,
after HQ drafts the emails, after a branch resends a clean file, and after the resend date passes.
"""
import datetime as dt
import email
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import mailer  # noqa: E402
import tracker  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)
DUE = dt.datetime(2026, 11, 23, 12, 0)                 # Monday 12:00, the default deadline


@pytest.fixture(scope="module")
def base(tmp_path_factory):
    d = tmp_path_factory.mktemp("fu")
    generate_data.run("full", d, 2, 0.2, 6821, WEEK, answer_key=False)
    return d


@pytest.fixture
def data(base, tmp_path):
    d = tmp_path / "data"
    shutil.copytree(base, d)
    return d


def run(d, now):
    v = validate.Validator(d, WEEK).run()
    return v, tracker.update(v, d / "reports", d, now=now)


def test_deadline_from_config():
    cfg = validate.load_config(None)
    assert validate.deadline(cfg, WEEK) == DUE
    cfg["submission"].update(deadline_day="Tuesday", deadline_time="09:30")
    assert validate.deadline(cfg, WEEK) == dt.datetime(2026, 11, 24, 9, 30)


def test_late_files_measured_against_the_deadline(data):
    v, fu = run(data, DUE + dt.timedelta(days=1))
    rows = {r["Outlet"]: r for r in fu.rows if r["Week ending"] == WEEK}
    late = [r for r in rows.values() if (r["Hours late"] or 0) > 0]
    assert late, "the example data should have some late branches"
    for r in late:
        assert r["Received"] > DUE and r["Hours late"] == round((r["Received"] - DUE).total_seconds() / 3600, 1)
    on_time = [r for r in rows.values() if r["Received"] and r["Received"] <= DUE]
    assert all(r["Hours late"] == 0 for r in on_time)


def test_missing_is_only_chased_after_the_deadline(data):
    victim = sorted((data / "outlet_files").glob(f"*-{WEEK:%Y%m%d}.xlsx"))[0]
    code = victim.name.split("-")[1]
    victim.unlink()
    _, before = run(data, DUE - dt.timedelta(hours=2))
    r = next(x for x in before.rows if x["Outlet"] == code and x["Week ending"] == WEEK)
    assert r["Status"] == "Missing" and r["Next step"] == "Not due yet"
    assert all(x["Outlet"] != code or x["Week ending"] != WEEK for x in before.open_items)
    _, after = run(data, DUE + dt.timedelta(days=2))
    r = next(x for x in after.open_items if x["Outlet"] == code and x["Week ending"] == WEEK)
    assert r["Next step"].startswith("Chase") and r["Overdue (days)"] == 2.0


def test_resend_is_counted_and_cleared(data):
    v, fu = run(data, DUE + dt.timedelta(hours=1))
    # A branch whose problems are all held rows: its resend simply drops those rows (as if corrected)
    held = {}
    for e in v.exceptions:
        if e.row:
            held.setdefault(e.outlet, []).append(e)
    files = {f.outlet: f for f in v.files}
    code = next(o for o, es in held.items() if files[o].status == "Provisional" and all(
        e.severity in ("Held for review", "Warning") for e in v.exceptions if e.outlet == o)
        and not any(e.row is None for e in v.exceptions if e.outlet == o))
    bad = next(r for r in fu.rows if r["Outlet"] == code and r["Week ending"] == WEEK)
    assert bad["Versions"] == 1 and bad["First flagged"] and not bad["Cleared on"]
    path = files[code].path
    wb = load_workbook(path)
    for sheet, row in sorted({(e.sheet, e.row) for e in held[code]}, key=lambda t: -t[1]):
        wb[sheet].delete_rows(row)
    wb.save(path)
    later = DUE + dt.timedelta(days=1)
    _, fu2 = run(data, later)
    r = next(x for x in fu2.rows if x["Outlet"] == code and x["Week ending"] == WEEK)
    assert r["Status"] == "OK" and r["Versions"] == 2 and r["First status"] == "Provisional"
    assert r["Cleared on"] == later and r["Next step"] in ("", "Received late: no action this week")
    assert all(x["Outlet"] != code or x["Week ending"] != WEEK for x in fu2.open_items)


def test_resend_overdue_after_the_resend_window(data):
    _, fu = run(data, DUE + dt.timedelta(hours=1))
    code = next(r["Outlet"] for r in fu.open_items if r["Status"] in ("Provisional", "Blocking"))
    _, fu2 = run(data, DUE + dt.timedelta(days=5))       # resend_within_days = 2
    r = next(x for x in fu2.open_items if x["Outlet"] == code and x["Week ending"] == WEEK)
    assert r["Next step"].startswith("Chase") and r["Overdue (days)"] > 0
    assert fu2.open_items[0]["Overdue (days)"] >= r["Overdue (days)"]     # most overdue first


def test_earlier_weeks_are_history_not_chased(data):
    _, fu = run(data, DUE + dt.timedelta(hours=1))
    weeks = {r["Week ending"] for r in fu.rows}
    assert WEEK - dt.timedelta(days=7) in weeks
    assert all(r["Week ending"] == WEEK for r in fu.open_items)
    wb = load_workbook(fu.path)
    assert {"Read me", "Open items", "All weeks", "Repeat branches"} <= set(wb.sheetnames)


def test_tracker_open_in_excel_does_not_stop_the_run(data, monkeypatch):
    def locked(*a, **k):
        raise PermissionError
    monkeypatch.setattr(tracker, "_write", locked)
    _, fu = run(data, DUE)
    assert fu.saved is False


def test_email_drafts_are_eml_with_the_note(data):
    now = DUE + dt.timedelta(hours=3)
    v, _ = run(data, now)
    mode, drafts, folder = mailer.make_drafts(v, data / "reports", mode="eml", now=now)
    assert mode == "eml" and drafts and folder.is_dir()
    statuses = {f.outlet: f.status for f in v.files}
    for d in drafts:
        assert d.to.endswith("@kopi-co.example")
        assert "{" not in d.subject and "{" not in d.body          # every placeholder filled
        assert d.kind in ("blocking", "provisional", "missing")
        if d.kind != "missing":
            assert d.attachment.exists()
            assert statuses.get(d.outlet) != "OK" or d.kind == "provisional"
    msg = email.message_from_bytes(sorted(folder.glob("*.eml"))[0].read_bytes())
    assert msg["X-Unsent"] == "1"
    assert any(part.get_filename() for part in msg.walk())
    _, fu = run(data, now + dt.timedelta(minutes=5))
    drafted = {r["Outlet"] for r in fu.rows if r["Week ending"] == WEEK and r["Email drafted"]}
    assert drafted == {d.outlet for d in drafts}
    assert all(r["Next step"].startswith("Await") for r in fu.open_items if r["Outlet"] in drafted)


def test_missing_branch_gets_a_reminder_only_after_the_deadline(data):
    victim = sorted((data / "outlet_files").glob(f"*-{WEEK:%Y%m%d}.xlsx"))[3]
    code = victim.name.split("-")[1]
    victim.unlink()
    v = validate.Validator(data, WEEK).run()
    early = mailer.plan(v, data / "reports", now=DUE - dt.timedelta(hours=1))
    assert code not in {d.outlet for d in early}
    late = mailer.plan(v, data / "reports", now=DUE + dt.timedelta(hours=1))
    d = next(d for d in late if d.outlet == code)
    assert d.kind == "missing" and d.attachment is None and f"OPS-{code}-20261122.xlsx" in d.body


def test_outlook_mode_without_outlook_says_so(data, monkeypatch):
    monkeypatch.setattr(mailer, "outlook_available", lambda: False)
    v = validate.Validator(data, WEEK).run()
    with pytest.raises(RuntimeError, match="Outlook"):
        mailer.make_drafts(v, data / "reports", mode="outlook", now=DUE + dt.timedelta(hours=1))
    mode, _, _ = mailer.make_drafts(v, data / "reports", mode="auto", now=DUE + dt.timedelta(hours=1))
    assert mode == "eml"


def test_submission_settings_round_trip(tmp_path):
    shutil.copy(validate.HERE / "config.yaml", tmp_path / "config.yaml")
    vals, problems = gui_logic.check_submission({"deadline_day": "tuesday", "deadline_time": "9:30",
                                                 "resend_within_days": "3", "received_time": "file",
                                                 "email_mode": "eml", "hq_name": 'Ops "A" team',
                                                 "draft_for_ok": "True"})
    assert not problems
    gui_logic.save_submission(vals, tmp_path / "config.yaml")
    assert gui_logic.read_submission(tmp_path) == vals
    cfg = validate.load_config(tmp_path)
    assert validate.deadline(cfg, WEEK) == dt.datetime(2026, 11, 24, 9, 30)
    assert "# 24-hour clock" in (tmp_path / "config.yaml").read_text()         # comments kept


@pytest.mark.parametrize("raw,word", [({"deadline_day": "Funday"}, "day of the week"),
                                      ({"deadline_time": "25:00"}, "not a time"),
                                      ({"resend_within_days": "-1"}, "whole number"),
                                      ({"email_mode": "smtp"}, "one of")])
def test_bad_settings_are_refused(raw, word):
    _, problems = gui_logic.check_submission(raw)
    assert problems and word in problems[0]
