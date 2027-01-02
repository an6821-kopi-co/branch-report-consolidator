"""
evaluate.py - score the validator against the generator's answer key.

For each reporting week in the answer key it runs the validator and compares
(outlet, error #, Excel row) between what was planted and what was flagged.

  recall    = planted errors the validator caught / all planted errors   (target 100%)
  false +ve = errors the validator raised that were never planted       (target 0)
  status    = file status (OK / Provisional / Blocking) vs the key's expected status

Usage:
  python evaluate.py --in timing_test_kit --outlets KC03,KC11,KC18,KC22,KC27
  python evaluate.py --in sample_data
"""

from __future__ import annotations

import argparse
import datetime as dt
import sys
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

# In the course submission layout this file sits in test/ and the code in src/: make the code importable.
if (Path(__file__).resolve().parents[1] / "src" / "validate.py").exists():
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from validate import Validator

STRUCTURAL = {4, 6}                       # old template / missing sheet: rows can't be trusted
CONTENT = {7, 8, 9, 10, 11, 12, 13, 14, 15,  # errors only visible by reading the rows
           16, 17, 18, 19, 23,             # Tier 2 stock take (#24 comes from POS, so never masked)
           20, 21}                         # Tier 3 incidents


def load_key(folder: Path):
    """Read the generator's answer key: every planted error (week, outlet, sheet, row, rule) and the correct KPIs
    and status per outlet. The key is written by generate_data.py at the same time as the data, so the app can
    be scored against ground truth rather than against our own expectations.
    """
    wb = load_workbook(folder / "_facilitator_only" / "answer_key.xlsx", read_only=True)
    planted = [r for r in wb["Planted errors"].iter_rows(min_row=2, values_only=True)]
    kpis = [r for r in wb["Correct KPIs"].iter_rows(min_row=2, values_only=True)]
    return planted, kpis


def week(s: str) -> dt.date:
    """Parse a week-ending date as written in the answer key (dd/mm/yyyy, the Singapore convention used in the
    generated files).
    """
    return dt.datetime.strptime(s, "%d/%m/%Y").date()


def evaluate(folder: Path, scope: set[str] | None) -> bool:
    """Run the validator on every week in the key and score it: recall (planted errors caught), false positives
    (flags with nothing planted) and outlet status agreement. Errors hidden by design are counted separately
    as masked rather than missed: a structurally broken file is returned whole, and productivity is not judged
    when days are missing. Scoring those as misses would reward the app for reading data it should not trust.
    Returns True only with full recall, no false positives and every status matching, so it can gate a
    release.
    """
    planted, kpis = load_key(folder)
    weeks = sorted({week(r[2]) for r in planted} | {week(r[1]) for r in kpis})
    caught = missed = false_pos = status_ok = status_n = 0
    miss_by, fp_by = Counter(), Counter()
    for we in weeks:
        v = Validator(folder, we, scope).run()
        rows = [r for r in planted if week(r[2]) == we and (scope is None or r[1] in scope)]
        # A structurally broken file (#4 old template, #6 missing sheet) is sent back whole, so the
        # validator deliberately stops reading its rows. Content errors planted in the same file are
        # "masked": they get caught when the outlet resubmits. Count them separately.
        broken = {r[1] for r in rows if r[5] in STRUCTURAL}
        masked = [r for r in rows if r[1] in broken and r[5] in CONTENT]
        for r in masked:
            print(f"  masked  {we} {r[1]} #{r[5]} (file already blocked by a structural error)")
        # A missing day (#14) makes the week's hours incomplete, so the validator deliberately does
        # not judge productivity (#15) for that outlet: the outlier is masked until hours are fixed.
        no_hours = {r[1] for r in rows if r[5] == 14}
        masked += [r for r in rows if r[1] in no_hours and r[5] == 15 and r not in masked]
        for r in masked[len(masked) - sum(1 for r in rows if r[1] in no_hours and r[5] == 15):]:
            print(f"  masked  {we} {r[1]} #15 (hours incomplete because of #14)")
        exp = {(r[1], r[5], r[4] if r[3] != "(file)" else None) for r in rows if r not in masked}
        got = {(e.outlet, e.error, e.row) for e in v.exceptions}
        caught += len(exp & got)
        for m in exp - got:
            missed += 1
            miss_by[m[1]] += 1
            print(f"  MISSED  {we} {m}")
        for fp in got - exp:
            false_pos += 1
            fp_by[fp[1]] += 1
            print(f"  EXTRA   {we} {fp}")
        status = {f.outlet: f.status for f in v.files}
        for r in kpis:
            if week(r[1]) == we and r[0] in status:
                status_n += 1
                if status[r[0]] == r[8]:
                    status_ok += 1
                else:
                    print(f"  STATUS  {we} {r[0]}: validator {status[r[0]]}, key {r[8]}")
    total = caught + missed
    print(f"\nRecall {caught}/{total} = {100 * caught / max(1, total):.1f}% | "
          f"false positives {false_pos} | status match {status_ok}/{status_n}")
    if miss_by or fp_by:
        print(f"Missed by error #: {dict(miss_by)} | extra by error #: {dict(fp_by)}")
    return missed == 0 and false_pos == 0 and status_ok == status_n


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="folder", type=Path, required=True)
    ap.add_argument("--outlets")
    a = ap.parse_args()
    ok = evaluate(a.folder, set(a.outlets.split(",")) if a.outlets else None)
    raise SystemExit(0 if ok else 1)
