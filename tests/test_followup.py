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
    """Two generated weeks with some faults, shared by the module (generation is slow)."""
    d = tmp_path_factory.mktemp("fu")
    generate_data.run("full", d, 2, 0.2, 6821, WEEK, answer_key=False)
    return d


@pytest.fixture
def data(base, tmp_path):
    """A private copy of the shared data, so each test can delete or change files safely."""
    d = tmp_path / "data"
    shutil.copytree(base, d)
    return d


def run(d, now):
    """Validate and update the tracker as if it were the given time, so deadlines can be tested without waiting."""
    v = validate.Validator(d, WEEK).run()
    return v, tracker.update(v, d / "reports", d, now=now)


def test_deadline_from_config():
    """The deadline comes from the settings (Monday 12:00 by default) and moves when HQ changes it."""
    cfg = validate.load_config(None)
    assert validate.deadline(cfg, WEEK) == DUE
    cfg["submission"].update(deadline_day="Tuesday", deadline_time="09:30")
    assert validate.deadline(cfg, WEEK) == dt.datetime(2026, 11, 24, 9, 30)


def test_late_files_measured_against_the_deadline(data):
    """Late files are measured against the deadline, with hours late correct to the minute."""
    v, fu = run(data, DUE + dt.timedelta(days=1))
    rows = {r["Outlet"]: r for r in fu.rows if r["Week ending"] == WEEK}
    late = [r for r in rows.values() if (r["Hours late"] or 0) > 0]
    assert late, "the example data should have some late branches"
    for r in late:
        assert r["Received"] > DUE and r["Hours late"] == round((r["Received"] - DUE).total_seconds() / 3600, 1)
    on_time = [r for r in rows.values() if r["Received"] and r["Received"] <= DUE]
    assert all(r["Hours late"] == 0 for r in on_time)


def test_missing_is_only_chased_after_the_deadline(data):
    """A missing file is 'Not due yet' before the deadline and chased after it."""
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
    """A resent, fixed file is recorded as a resend and the branch is cleared, while the tracker remembers it was
    provisional first.
    """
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
    """A branch that hasn't resent within the allowed days is chased again."""
    _, fu = run(data, DUE + dt.timedelta(hours=1))
    code = next(r["Outlet"] for r in fu.open_items if r["Status"] in ("Provisional", "Blocking"))
    _, fu2 = run(data, DUE + dt.timedelta(days=5))       # resend_within_days = 2
    r = next(x for x in fu2.open_items if x["Outlet"] == code and x["Week ending"] == WEEK)
    assert r["Next step"].startswith("Chase") and r["Overdue (days)"] > 0
    assert fu2.open_items[0]["Overdue (days)"] >= r["Overdue (days)"]     # most overdue first


def test_earlier_weeks_are_history_not_chased(data):
    """Earlier weeks are kept as history for repeat branches but never chased again, and the tracker has all its
    tabs.
    """
    _, fu = run(data, DUE + dt.timedelta(hours=1))
    weeks = {r["Week ending"] for r in fu.rows}
    assert WEEK - dt.timedelta(days=7) in weeks
    assert all(r["Week ending"] == WEEK for r in fu.open_items)
    wb = load_workbook(fu.path)
    assert {"Read me", "Open items", "All weeks", "Repeat branches"} <= set(wb.sheetnames)


def test_tracker_open_in_excel_does_not_stop_the_run(data, monkeypatch):
    """If the tracker is open in Excel, the run still finishes and reports the tracker as not saved."""
    def locked(*a, **k):
        """Simulate Excel holding the tracker open."""
        raise PermissionError
    monkeypatch.setattr(tracker, "_write", locked)
    _, fu = run(data, DUE)
    assert fu.saved is False


def test_email_drafts_are_eml_with_the_note(data):
    """Without Outlook, drafts are .eml files with the right recipient, subject and attached note for each status.
    """
    now = DUE + dt.timedelta(hours=3)
    v, _ = run(data, now)
    mode, drafts, folder = mailer.make_drafts(v, data / "reports", mode="eml", now=now)
    assert mode == "eml" and drafts and folder.is_dir()
    statuses = {f.outlet: f.status for f in v.files}
    for d in drafts:
        assert d.to.endswith("@kopi-co.example")
        assert "{" not in d.subject and "{" not in d.body          # every placeholder filled
        assert d.kind in ("blocking", "provisional", "missing", "ok")
        if d.kind != "missing":
            assert d.attachment.exists()
            assert statuses.get(d.outlet) != "OK" or d.kind in ("provisional", "ok")
        if d.kind == "ok":
            assert statuses.get(d.outlet) == "OK" and "nothing to fix" in d.body
    msg = email.message_from_bytes(sorted(folder.glob("*.eml"))[0].read_bytes())
    assert msg["X-Unsent"] == "1"
    assert any(part.get_filename() for part in msg.walk())
    _, fu = run(data, now + dt.timedelta(minutes=5))
    drafted = {r["Outlet"] for r in fu.rows if r["Week ending"] == WEEK and r["Email drafted"]}
    assert drafted == {d.outlet for d in drafts}
    assert all(r["Next step"].startswith("Await") for r in fu.open_items
               if r["Outlet"] in drafted and r["Status"] != "Missing")     # a missing file is always chased


def test_every_outlet_gets_a_draft_after_the_deadline(data):
    """After the deadline every outlet gets exactly one email, clean outlets included."""
    v = validate.Validator(data, WEEK).run()
    drafts = mailer.plan(v, data / "reports", now=DUE + dt.timedelta(hours=1))
    assert sorted(d.outlet for d in drafts) == sorted(v.outlets)          # one each, clean outlets included
    assert any(d.kind == "ok" for d in drafts)


def test_clean_outlet_drafts_can_be_switched_off(data):
    """HQ can switch off emails to clean outlets."""
    v = validate.Validator(data, WEEK).run()
    v.cfg["email"]["draft_for_ok"] = False
    drafts = mailer.plan(v, data / "reports", now=DUE + dt.timedelta(hours=1))
    assert drafts and all(d.kind != "ok" for d in drafts)


def test_missing_branch_gets_a_reminder_only_after_the_deadline(data):
    """A missing branch is reminded only after the deadline, never before."""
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
    """Asking for Outlook where it isn't installed gives a clear error, while 'auto' falls back to .eml files."""
    monkeypatch.setattr(mailer, "outlook_available", lambda: False)
    v = validate.Validator(data, WEEK).run()
    with pytest.raises(RuntimeError, match="Outlook"):
        mailer.make_drafts(v, data / "reports", mode="outlook", now=DUE + dt.timedelta(hours=1))
    mode, _, _ = mailer.make_drafts(v, data / "reports", mode="auto", now=DUE + dt.timedelta(hours=1))
    assert mode == "eml"


def test_submission_settings_round_trip(tmp_path):
    """Deadline and email settings are checked, saved without losing comments, and read back the same, including
    text with quotes.
    """
    shutil.copy(validate.HERE / "config.yaml", tmp_path / "config.yaml")
    vals, problems = gui_logic.check_submission({"deadline_day": "tuesday", "deadline_time": "9:30",
                                                 "resend_within_days": "3", "received_time": "file",
                                                 "email_mode": "eml", "hq_name": 'Ops "A" team',
                                                 "draft_for_ok": "True", "auto_send_ok": "False"})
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
    """Invalid settings (not a day, a bad time, negative days) are refused with a message naming the problem."""
    _, problems = gui_logic.check_submission(raw)
    assert problems and word in problems[0]


# ---------- automatic sending for clean branches (Outlook faked) ----------
class FakeOutlook:
    """A stand-in for Outlook's COM library that records which emails were sent and which were saved as drafts, so
    sending can be tested without Outlook or a network.
    """
    def __init__(self):
        """Start with nothing sent and nothing saved."""
        self.sent, self.saved = [], []

    def Dispatch(self, _):
        """Return a fake Outlook application whose mail items record Send and Save."""
        outer = self

        class Mail:
            """A fake mail item with the attributes the mailer sets."""
            def __init__(self):
                """Give the item an Attachments collection that accepts files."""
                self.Attachments = type("A", (), {"Add": lambda *_: None})()

            def Send(self):
                """Record that this email was sent."""
                outer.sent.append(self.To)

            def Save(self):
                """Record that this email was saved as a draft."""
                outer.saved.append(self.To)

        return type("App", (), {"CreateItem": lambda *_: Mail()})()


@pytest.fixture
def outlook(monkeypatch):
    """Install the fake Outlook for one test."""
    fake = FakeOutlook()
    monkeypatch.setattr(mailer, "outlook_available", lambda: True)
    win32 = type(sys)("win32com")
    win32.client = fake
    monkeypatch.setitem(sys.modules, "win32com", win32)
    monkeypatch.setitem(sys.modules, "win32com.client", fake)
    return fake


def real_addresses(data):
    """The example data uses .example addresses, which are never sent; give the branches real-looking ones."""
    wb = load_workbook(data / "outlet_master.xlsx")
    ws = wb.active
    col = [c.value for c in ws[1]].index("Manager email")
    for row in ws.iter_rows(min_row=2):
        if row[col].value:
            row[col].value = row[col].value.replace("kopi-co.example", "kopico.com.sg")
    wb.save(data / "outlet_master.xlsx")


def test_clean_branches_are_sent_and_the_rest_drafted(data, outlook):
    """With real addresses and sending on, only clean branches' emails are sent; every other email is a draft, and
    the log records each result.
    """
    real_addresses(data)
    now = DUE + dt.timedelta(hours=1)
    v = validate.Validator(data, WEEK).run()
    mode, drafts, _ = mailer.make_drafts(v, data / "reports", mode="outlook", now=now)
    sent = [d for d in drafts if d.sent]
    assert mode == "outlook" and sent and all(d.kind == "ok" for d in sent)
    assert all(not d.sent for d in drafts if d.kind != "ok")              # anything to fix: a draft for HQ
    assert len(outlook.sent) == len(sent) and len(outlook.saved) == len(drafts) - len(sent)
    rows = list(__import__("csv").DictReader(open(mailer.email_log_path(data / "reports"), encoding="utf-8-sig")))
    assert {r["Outlet"] for r in rows if r["Result"] == "Sent"} == {d.outlet for d in sent}
    assert all(r["Run ID"] == v.run_id for r in rows)
    # running again never sends twice
    outlook.sent.clear()
    v2 = validate.Validator(data, WEEK).run()
    _, again, _ = mailer.make_drafts(v2, data / "reports", mode="outlook", now=now + dt.timedelta(minutes=5))
    assert not outlook.sent and not any(d.kind == "ok" for d in again)


def test_placeholder_addresses_are_never_sent(data, outlook):
    """Example data uses placeholder domains, and nothing is ever sent to them: the guardrail that keeps test data
    from emailing anyone.
    """
    v = validate.Validator(data, WEEK).run()                           # example data: @kopi-co.example
    _, drafts, _ = mailer.make_drafts(v, data / "reports", mode="outlook", now=DUE + dt.timedelta(hours=1))
    assert not outlook.sent and not any(d.sent for d in drafts)
    assert all("placeholder" in d.note for d in drafts if d.kind == "ok")


def test_hq_can_decline_sending_or_switch_it_off(data, outlook):
    """HQ can decline sending for one run or switch it off in settings; either way, nothing is sent."""
    real_addresses(data)
    v = validate.Validator(data, WEEK).run()
    mailer.make_drafts(v, data / "reports", mode="outlook", now=DUE + dt.timedelta(hours=1), send=False)
    assert not outlook.sent
    v.cfg["email"]["auto_send_ok"] = False
    drafts = mailer.plan(v, data / "reports", now=DUE + dt.timedelta(hours=2))
    assert mailer.to_send(v, data / "reports", drafts, "outlook") == []
