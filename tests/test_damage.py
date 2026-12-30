"""Damage test (fuzzing): put junk into real outlet files, cell by cell, and check the safety net.

This tests the catch-all rule rather than any one error number. For every damaged cell:
  1. the validator never fails (no #26 - a #26 here means input we never anticipated), and
  2. the damaged row is flagged (some exception points at that sheet and row), so it can never be
     counted silently.
Each junk value below is invalid for its column, so a flag is always the correct answer.
(An Incidents "Type" of None is flagged #25; 0 or True as a severity likewise.)
"""
import datetime as dt
import random
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
from validate import Validator, load_config  # noqa: E402

WEEK = dt.date(2026, 11, 22)
NUMBER_JUNK = ["abc", "8h", "1,5", True, -1, "", dt.datetime(2026, 11, 20)]
DATE_JUNK = ["yesterday", "22/11/2026", 45000, None, -5]   # whole numbers in a date cell become dates (2023, 1899)
CODE_JUNK = ["XX999", None, 12345]


def targets(cfg):
    """The (sheet, column, junk values) to try: numbers, dates, codes and free text across every sheet, including
    values Excel can hold but a person shouldn't type there (TRUE, -1, 99, '', 'abc').
    """
    w, m, s, i = (cfg["sheets"][k] for k in ("wastage", "manpower", "stock_take", "incidents"))
    return [(w, "Quantity", NUMBER_JUNK), (w, "Date", DATE_JUNK), (w, "Item code", CODE_JUNK),
            (m, "Actual hours", [v for v in NUMBER_JUNK if v != ""]),   # blank hours = #13, also a flag
            (m, "Rostered hours", ["abc", True, -1, 99]), (m, "Date", DATE_JUNK),
            (s, "Opening qty", NUMBER_JUNK), (s, "Received qty", NUMBER_JUNK),
            (s, "Closing counted qty", NUMBER_JUNK), (s, "Item code", CODE_JUNK),
            (i, "Severity", ["high", 4, 0, True, None]), (i, "Type", ["Fire", None, 3]),
            (i, "Date", DATE_JUNK), (i, "Closed (Y/N)", ["maybe", None, "Yes"])]


@pytest.mark.parametrize("seed", [1, 2, 3])
def test_junk_is_always_flagged_never_crashes(tmp_path, seed):
    """Put random junk into random cells of real files: every damaged cell must be flagged on its own row, and the
    run must never crash. This is the safety net tested against input nobody planned for.
    """
    generate_data.run("full", tmp_path, 1, 0.0, seed, WEEK)          # clean files, Tier 2 on
    cfg, rng = load_config(), random.Random(seed)
    files = sorted((tmp_path / "outlet_files").glob("OPS-*.xlsx"))
    i_sheet = cfg["sheets"]["incidents"]
    has_rows = {p for p in files if load_workbook(p, read_only=True)[i_sheet].max_row > 1}
    damaged = []                                                      # (outlet, sheet, row, column, junk)
    jobs = [t for t in targets(cfg) for _ in range(3)]                  # 14 targets x 3 = 42 cells
    # An incident target needs a file that has incidents. A file may take two damaged cells, but never the
    # same row twice: pick from the (file, row) cells still free, so this can't loop.
    rows_in = {p: {sh: load_workbook(p, read_only=True)[sh].max_row for sh in {t[0] for t in jobs}} for p in files}
    used = set()
    for sheet, col, junk in jobs:
        free = [(p, r) for p in (sorted(has_rows) if sheet == i_sheet else files)
                for r in range(2, rows_in[p][sheet] + 1) if (p, sheet, r) not in used]
        path, row = rng.choice(free)
        used.add((path, sheet, row))
        wb = load_workbook(path)
        ws = wb[sheet]
        headers = [c.value for c in ws[1]]
        value = rng.choice(junk)
        ws.cell(row=row, column=headers.index(col) + 1).value = value   # (ws.cell(value=None) is a no-op)
        wb.save(path)
        damaged.append((path.name.split("-")[1], sheet, row, col, value))

    v = Validator(tmp_path, WEEK).run()
    crashes = [e for e in v.exceptions if e.error == 26]
    assert not crashes, f"validator failed on input it never anticipated: {crashes}"
    flagged = {(e.outlet, e.sheet, e.row) for e in v.exceptions}
    silent = [d for d in damaged if d[:3] not in flagged]
    assert not silent, f"damaged rows that were NOT flagged: {silent}"
    status = {f.outlet: f.status for f in v.files}
    assert all(status[o] != "OK" for o, *_ in damaged)
    assert len(damaged) == 42
