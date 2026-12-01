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
    import tkinter.messagebox as mb
    errors = []
    monkeypatch.setattr(mb, "showerror", lambda *a, **k: errors.append(a))
    monkeypatch.setattr(mb, "showinfo", lambda *a, **k: None)
    import app
    generate_data.run("full", tmp_path, 2, 0.3, 6821, WEEK)
    a = app.App(tmp_path)
    try:
        def pump(sec):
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

        # outputs: all three from the button, opened with the default program (stubbed here)
        opened = []
        monkeypatch.setattr(app, "open_path", lambda p: opened.append(p))
        assert str(a.out_btns["all"]["state"]) == "normal"
        a.build("all")
        t = time.time()
        while a.busy and time.time() - t < 180:
            pump(0.2)
        out = Path(a.out_dir.get())
        assert (out / "consolidated_20261122.xlsx").exists() and (out / "flash_deck_20261122.pptx").exists()
        assert len(list((out / "notes_20261122").glob("*.docx"))) == 40
        assert opened == [out]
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
        a.run_validation()
        t = time.time()
        while a.busy and time.time() - t < 120:
            pump(0.2)
        assert sum(e.resolution == "Rejected by HQ" for e in a.validator.exceptions) == before + 1
    finally:
        a.destroy()
