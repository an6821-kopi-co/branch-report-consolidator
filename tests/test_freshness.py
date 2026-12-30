"""v1.2.2: nothing downstream can lag the results. Every change that can alter the week's results (a decision
in the app or saved in the workbook, a resent outlet file, new targets, new settings) leaves the outputs marked
out of date, and a full run rebuilds all of them; emails never attach a note older than the latest run."""
import datetime as dt
import os
import sys
import time
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
import gui_logic  # noqa: E402
import mailer  # noqa: E402
import outputs  # noqa: E402

WEEK = dt.date(2026, 11, 22)


@pytest.fixture()
def week(tmp_path):
    """A generated week, fully built, as the starting point for each test."""
    generate_data.run("full", tmp_path, 2, 0.3, 6821, WEEK)
    out = tmp_path / "reports"
    v, report, fu = gui_logic.full_run(tmp_path, WEEK, out)
    return tmp_path, out, v


def touch(p: Path):
    """Move a file's modified time forward, as saving it in Excel would."""
    st = p.stat()
    os.utime(p, (st.st_atime, st.st_mtime + 5))


def note_text(out, code):
    """All the text in an outlet's note, tables included, so a test can see what the branch would read."""
    p = out / f"notes_{WEEK:%Y%m%d}" / f"{code}_{WEEK:%Y%m%d}.docx"
    doc = Document(p)
    cells = [c.text for t in doc.tables for r in t.rows for c in r.cells]
    return "\n".join([par.text for par in doc.paragraphs] + cells)


def test_full_run_builds_everything_and_is_current(week):
    """One full run builds every output and marks them up to date."""
    folder, out, v = week
    assert gui_logic.report_path(out, WEEK).exists() and outputs.consolidated_path(out, WEEK).exists()
    assert (out / f"flash_deck_{WEEK:%Y%m%d}.pptx").exists()
    assert len(list((out / f"notes_{WEEK:%Y%m%d}").glob("*.docx"))) == len(v.outlets)
    assert (out / "follow_up_tracker.xlsx").exists()
    assert gui_logic.outputs_current(v, folder, out) == (True, "")
    assert outputs.notes_current(v, out)


@pytest.mark.parametrize("what", ["targets", "settings", "outlet file", "workbook decision", "POS export"])
def test_any_upstream_change_marks_outputs_out_of_date(week, what):
    """Each kind of upstream change (targets, settings, an outlet file, a decision saved in the workbook, a POS
    export) marks the outputs out of date.
    """
    folder, out, v = week
    if what == "targets":
        import insights
        insights.make_targets_sheet(v)
        p = folder / "targets.xlsx"
    elif what == "settings":
        import validate
        p = validate.config_path(folder)
    elif what == "outlet file":
        p = sorted((folder / "outlet_files").glob("OPS-*.xlsx"))[0]
    elif what == "POS export":
        p = sorted(folder.glob("POS_export_*.xlsx"))[0]
    else:
        p = outputs.consolidated_path(out, WEEK)
    st = p.stat()
    touch(p)
    try:
        ok, why = gui_logic.outputs_current(v, folder, out)
        assert not ok and p.name in why
    finally:
        os.utime(p, (st.st_atime, st.st_mtime))                       # leave the app's own settings as they were


def test_own_outputs_in_the_data_folder_dont_count_as_changes(tmp_path):
    """The app's own outputs written into the data folder don't count as input changes, otherwise the outputs would
    never stay current.
    """
    generate_data.run("full", tmp_path, 1, 0.3, 6821, WEEK)
    v, _, _ = gui_logic.full_run(tmp_path, WEEK, tmp_path)            # reports written next to the data
    gui_logic.follow_up(v, tmp_path, tmp_path)                        # e.g. after emails
    assert gui_logic.outputs_current(v, tmp_path, tmp_path)[0]


def test_decision_in_the_app_rebuilds_notes_deck_and_tracker(tmp_path):
    """A decision in the app rebuilds the notes, deck and tracker, and the outlet's note shows the decision."""
    import shutil
    import validate
    folder = tmp_path / "data"                                        # the example week: KC34's held stock row
    shutil.copytree(validate.HERE / "examples" / "sample_input", folder, ignore=shutil.ignore_patterns("reports"))
    out = tmp_path / "reports"
    v, _, _ = gui_logic.full_run(folder, WEEK, out)
    countable = (13, 14, 16, 17, 18, 24)                              # rules where an Accept makes the row count
    e = next((x for x in v.exceptions if x.severity == "Held for review" and x.row and x.error in countable
              and gui_logic.issue_view(v, x).decidable), None)
    if e is None:
        pytest.skip("no countable held row in this sample")
    deck = out / f"flash_deck_{WEEK:%Y%m%d}.pptx"
    before = deck.stat().st_mtime
    note_before = note_text(out, e.outlet)
    time.sleep(0.05)
    v2, _, _ = gui_logic.record_decision(v, out, e, "Accept")
    assert gui_logic.outputs_current(v2, folder, out)[0] and outputs.notes_current(v2, out)
    assert deck.stat().st_mtime > before
    e2 = next(x for x in v2.exceptions if (x.file, x.row, x.error) == (e.file, e.row, e.error))
    assert e2.resolution == "Accepted by HQ"
    assert note_text(out, e.outlet) != note_before                   # the outlet's note shows the decision
    assert "Accepted by HQ" in note_text(out, e.outlet)
    assert v2.follow_up is not None


def test_emails_never_attach_a_note_older_than_the_latest_run(week):
    """Emails never attach a note older than the latest run: the email step rebuilds stale notes first."""
    folder, out, v = week
    # results move on (here: a new run) but nobody rebuilt the notes
    v2, _ = gui_logic.run_validation(folder, WEEK, out)
    assert not outputs.notes_current(v2, out)
    mailer.plan(v2, out)                                              # what the email step does first
    assert outputs.notes_current(v2, out)


def test_new_targets_reach_the_notes_before_any_email(week):
    """New targets reach the notes before any email goes out."""
    folder, out, v = week
    import insights
    insights.make_targets_sheet(v)                                    # HQ's targets sheet saved
    assert not outputs.notes_current(v, out)
    mailer.plan(v, out)
    assert outputs.notes_current(v, out)


def test_full_run_refuses_and_changes_nothing_while_an_output_is_open(week):
    """With a note open in Word, the full run refuses and changes nothing, so the outputs never disagree."""
    folder, out, v = week
    note = sorted((out / f"notes_{WEEK:%Y%m%d}").glob("*.docx"))[0]
    owner = note.parent / ("~$" + note.name[2:])                      # how Word marks a document it has open
    owner.write_text("x")
    stamp = gui_logic.stamp_path(out, WEEK).read_text()
    try:
        with pytest.raises(PermissionError, match="open in Excel, Word or PowerPoint"):
            gui_logic.full_run(folder, WEEK, out)
    finally:
        owner.unlink()
    assert gui_logic.stamp_path(out, WEEK).read_text() == stamp


def test_a_new_eml_draft_replaces_the_earlier_one_for_that_outlet(tmp_path):
    """KC34_provisional.eml must not sit next to KC34_ok.eml after HQ accepts the held row: it is moved to
    superseded/, so it can't be sent by mistake and the earlier draft is still on record."""
    folder = tmp_path / "email_drafts"
    folder.mkdir()
    (folder / "KC34_provisional.eml").write_text("old")
    (folder / "KC13_provisional.eml").write_text("other outlet")
    d = mailer.Draft("KC34", "ok", "kc34@kopi.example", "s", "b", None, ref="KC34|2026-11-22")
    mailer._write_eml([d], folder)
    assert sorted(p.name for p in folder.glob("*.eml")) == ["KC13_provisional.eml", "KC34_ok.eml"]
    old = list((folder / "superseded").glob("KC34_provisional_replaced-*.eml"))
    assert len(old) == 1 and old[0].read_text() == "old"


def test_outlook_replaces_only_its_own_earlier_draft_for_that_outlet():
    """In Outlook, only the app's own earlier draft for that outlet and week is replaced; other weeks, other
    outlets and HQ's own emails are untouched.
    """
    class Prop:
        """Fake Outlook user property."""
        def __init__(self, value):
            """Hold the property's value."""
            self.Value = value

    class Props:
        """Fake UserProperties collection with an optional app reference."""
        def __init__(self, ref=None):
            """Hold the reference, if any."""
            self.ref = ref

        def Find(self, name):
            """Return the app's reference property, or None for an email the app didn't make."""
            return Prop(self.ref) if self.ref and name == mailer.REF_PROPERTY else None

    class Mail:
        """Fake draft email that records whether it was deleted."""
        def __init__(self, subject, ref=None):
            """Set the subject and properties, not yet deleted."""
            self.Subject, self.UserProperties, self.deleted = subject, Props(ref), False

        def Delete(self):
            """Record the deletion (in Outlook it moves to Deleted Items)."""
            self.deleted = True

    class Items:
        """Fake Outlook Items collection, 1-indexed like the real one."""
        def __init__(self, mails):
            """Hold the emails and their count."""
            self.mails, self.Count = mails, len(mails)

        def Item(self, i):
            """Return the i-th email (1-based, as Outlook does)."""
            return self.mails[i - 1]

    mails = [Mail("KC34 old draft", "KC34|2026-11-22"), Mail("KC34 last week", "KC34|2026-11-15"),
             Mail("KC13 draft", "KC13|2026-11-22"), Mail("HQ's own email")]

    class App:
        """Fake Outlook application exposing only the Drafts folder."""
        def GetNamespace(self, _):
            """Outlook's MAPI namespace (the fake is its own namespace)."""
            return self

        def GetDefaultFolder(self, n):
            """Return the Drafts folder, and fail if any other folder is asked for, so the clean-up can only ever
            look at Drafts.
            """
            assert n == 16
            return type("F", (), {"Items": Items(mails)})()

    assert mailer._retire_old_outlook(App(), {"KC34|2026-11-22"}) == 1
    assert [m.deleted for m in mails] == [True, False, False, False]
