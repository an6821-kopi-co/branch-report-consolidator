"""Opens the real window, validates a data set and checks every tab is filled.
Needs a screen, so it runs only when RUN_GUI_TESTS=1 (e.g. xvfb-run on Linux, or on a desktop)."""
import datetime as dt
import os
import sys
import time
from pathlib import Path

import pytest

if os.environ.get("RUN_GUI_TESTS") != "1":
    pytest.skip("GUI smoke test: set RUN_GUI_TESTS=1 to run", allow_module_level=True)
tk = pytest.importorskip("tkinter")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402

WEEK = dt.date(2026, 11, 22)


def test_window_runs_a_validation(tmp_path, monkeypatch):
    """Drive the real window end to end: validate a generated week, check every tab is filled, open outputs without
    rebuilding, decide a held row from the Excel side and from the app, and check that every output is marked
    fresh or stale at the right moments. This is the only test that exercises the GUI wiring itself, so it runs
    only where a screen is available.
    """
    import tkinter.messagebox as mb
    errors = []
    monkeypatch.setattr(mb, "showerror", lambda *a, **k: errors.append(a))
    monkeypatch.setattr(mb, "showinfo", lambda *a, **k: None)
    import app
    generate_data.run("full", tmp_path, 2, 0.3, 6821, WEEK)
    a = app.App(tmp_path)
    try:
        def pump(sec):
            """Let the window process events for `sec` seconds, as it would while a person waits, so background
            runs can finish and widgets update."""
            end = time.time() + sec
            while time.time() < end:
                a.update()
                time.sleep(0.02)
        pump(0.5)
        assert a.week.get() == "2026-11-22"                       # newest week picked automatically
        a.week.set("2026-11-21")
        a.run_validation()
        assert errors and "not a Sunday" in errors[-1][1]          # bad input is refused, not run
        a.week.set("2026-11-22")
        a.run_validation()
        t = time.time()
        while (a.busy or a.validator is None) and time.time() - t < 120:
            pump(0.2)
        assert a.validator is not None and a.report.exists()
        assert a.tiles["files"].cget("text").endswith("/ 40")
        assert len(a.status_tree.get_children()) == len(a.validator.files)
        assert len(a.ex_tree.get_children()) == len(a.validator.exceptions)
        a.ex_sev.set("Blocking")
        a.fill_exceptions()
        assert all(a.ex_tree.item(i, "values")[5] == "Blocking" for i in a.ex_tree.get_children())

        # Validate builds every output in the same step; the buttons only open them
        out = Path(a.out_dir.get())
        assert (out / "consolidated_20261122.xlsx").exists() and (out / "flash_deck_20261122.pptx").exists()
        assert len(list((out / "notes_20261122").glob("*.docx"))) == 40
        assert app.gui_logic.outputs_current(a.validator, tmp_path, out)[0]
        assert "up to date" in a.fresh_var.get()
        opened = []
        monkeypatch.setattr(app, "open_path", lambda p: opened.append(p))
        assert str(a.out_btns["notes"]["state"]) == "normal"
        run_id = a.validator.run_id
        a.build("notes")                                        # current: opens, no rebuild
        pump(0.3)
        assert opened == [out / "notes_20261122"] and a.validator.run_id == run_id
        assert not errors[1:], errors

        # an HQ decision in the workbook changes the next run
        from openpyxl import load_workbook
        book = out / "consolidated_20261122.xlsx"
        wb = load_workbook(book)
        held = None
        for name in ("Wastage", "Manpower", "Stock take", "Incidents"):
            ws = wb[name]
            head = [c.value for c in ws[1]]
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, head.index("Status") + 1).value == "Held for review":
                    ws.cell(r, head.index("HQ decision") + 1, "Reject")
                    held = (name, r)
                    break
            if held:
                break
        assert held, "sample data should have at least one held row"
        wb.save(book)
        before = sum(e.resolution == "Rejected by HQ" for e in a.validator.exceptions)
        # the app notices the saved workbook: out of date, and opening an output refreshes everything first
        assert not app.gui_logic.outputs_current(a.validator, tmp_path, out)[0]
        a._watch_inputs()
        assert "Out of date" in a.fresh_var.get()
        opened.clear()
        a.build("deck")
        t = time.time()
        while a.busy and time.time() - t < 180:
            pump(0.2)
        pump(0.3)
        assert sum(e.resolution == "Rejected by HQ" for e in a.validator.exceptions) == before + 1
        assert a.validator.run_id != run_id and opened == [out / "flash_deck_20261122.pptx"]
        assert app.gui_logic.outputs_current(a.validator, tmp_path, out)[0]
        assert app.outputs.notes_current(a.validator, out)              # notes rebuilt with the decision

        # v1.2.0: open an outlet's issues from Outlet status; the viewer shows the row with the cell marked
        monkeypatch.setattr(mb, "askyesno", lambda *x, **k: True)
        held_e = next(e for e in a.validator.exceptions if e.severity == "Held for review" and e.row
                      and not e.resolution and app.gui_logic.issue_view(a.validator, e).decidable)
        a.tabs.select(1)
        a.status_text.set(held_e.outlet)
        pump(0.2)
        a.status_tree.selection_set(a.status_tree.get_children()[0])
        a.show_outlet_exceptions()
        pump(0.5)
        assert a.tabs.index("current") == 2 and a.iv_current is not None
        assert all(e.outlet == held_e.outlet for e in a._ex_items.values())
        a.select_issue((held_e.file, held_e.sheet, held_e.row, held_e.error))
        pump(0.3)
        e, iv = a.iv_current
        assert e.row == held_e.row and iv.cell and str(a.iv_accept["state"]) == "normal"
        assert any(w.cget("background") == app.MARK_CELL for w in a.iv_grid.winfo_children())
        # this outlet already had an email this week: after the decision the app offers the updated one
        import csv
        with (out / "email_log.csv").open("w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=app.mailer.LOG_FIELDS)
            w.writeheader()
            w.writerow({"Week ending": "2026-11-22", "Outlet": held_e.outlet, "Kind": "provisional",
                        "Result": "Drafted for HQ review"})
        asked = []
        monkeypatch.setattr(mb, "askyesno", lambda *x, **k: asked.append(x) or x[0] == "Confirm HQ decision")
        a.decide("Accept")                                            # Accept from the app
        t = time.time()
        while a.busy and time.time() - t < 120:
            pump(0.2)
        pump(0.3)
        assert any("Update this outlet's email" in x[0] for x in asked)
        assert "earlier email draft is out of date" in a.status.get()
        e, iv = a.iv_current
        assert (e.file, e.row) == (held_e.file, held_e.row) and iv.decision == "Accept"
        assert (out / "hq_decisions_log.csv").exists()
        assert app.gui_logic.outputs_current(a.validator, tmp_path, out)[0]   # the decision rebuilt everything
        assert app.outputs.notes_current(a.validator, out)
        a.step_issue(1)
        pump(0.2)
        a.show_about()
        pump(0.2)
    finally:
        a.destroy()
