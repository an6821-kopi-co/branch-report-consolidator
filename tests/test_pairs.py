"""Pair tests: every combination of two fault types is planted on purpose, not left to a random seed.

1. Same file: every pair of the 22 file-level fault types (231 pairs) planted together in one
   outlet-week. This is where the #12 + #13 same-row bug lived.
2. Across weeks: every fault type last week (23, including a missing file) followed by each of the
   six stock-take states this week (clean, #16, #17, #18, #19, #23) - 138 sequences. Only the stock
   take carries information from one week to the next, so this is where carry-over bugs live.

Each test also checks COVERAGE: every fault we asked for really was planted (it is in the answer key).
Without that check, a fault the generator quietly skipped would make the test pass for nothing.
"""
import datetime as dt
import io
import contextlib
import itertools
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import generate_data  # noqa: E402
from evaluate import evaluate, load_key, week  # noqa: E402

WEEK = dt.date(2026, 11, 22)
FILE_FAULTS = [1] + list(range(3, 16)) + [16, 17, 18, 19, 23, 24, 20, 21]  # 22 types (#2 = no file; #22 = POS)
N_PAIRS = len(FILE_FAULTS) * (len(FILE_FAULTS) - 1) // 2                      # 231
N_WEEKS = -(-N_PAIRS // 20)                                                   # 20 faulty outlets a week
OUTLETS = [f"KC{i:02d}" for i in range(1, 41)]


def week_ends(n):
    """The last n week-ending dates, oldest first."""
    return [WEEK - dt.timedelta(weeks=w) for w in range(n)][::-1]


def generate_and_score(folder, n_weeks, plan, seed=6821):
    """Generate data with a fixed fault plan and score the app against its answer key."""
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        generate_data.run("full", folder, n_weeks, 0.0, seed, WEEK, plan_override=plan)
        ok = evaluate(folder, None)
    return ok, buf.getvalue()


def assert_planted(folder, plan, allowed_skips=()):
    """Coverage: each requested fault appears in the answer key for that outlet-week."""
    planted, _ = load_key(folder)
    got = {(r[1], week(r[2]), r[5]) for r in planted}
    missing = [(o, w, e) for (o, w), errs in plan.items() for e in errs
               if (o, w, e) not in got and (e, w, o) not in allowed_skips]
    assert not missing, f"requested but never planted: {missing[:10]}"


def same_file_plan():
    """231 pairs over 12 weeks. Faulty outlets alternate halves (KC01-20, KC21-40) week by week, so every
    faulty outlet-week follows a clean week: #16 then always has trustworthy history. No #16 pair goes in
    week 1 (no history yet), and #15 pairs are spread out so the chain median stays a fair yardstick."""
    weeks = week_ends(N_WEEKS)
    slots = {i: [] for i in range(N_WEEKS)}
    for pair in itertools.combinations(FILE_FAULTS, 2):
        allowed = range(1, N_WEEKS) if 16 in pair else range(N_WEEKS)
        i = min(allowed, key=lambda i: (len(slots[i]) >= 20,
                                        sum(15 in p for p in slots[i]) if 15 in pair else 0, len(slots[i]), i))
        slots[i].append(pair)
    plan = {}
    for i, pairs in slots.items():
        assert len(pairs) <= 20
        half = OUTLETS[:20] if i % 2 == 0 else OUTLETS[20:]
        for o, pair in zip(half, pairs):
            plan[(o, weeks[i])] = list(pair)
    return plan


def test_every_pair_in_one_file(tmp_path):
    """Every combination of two fault types planted in the same file, on purpose rather than by chance: each must
    still be caught, apart from combinations that are impossible by construction (e.g. #6 removes the sheet a
    #12 would be on).
    """
    plan = same_file_plan()
    assert sum(len(v) == 2 for v in plan.values()) == N_PAIRS
    ok, log = generate_and_score(tmp_path, N_WEEKS, plan)
    # #6 removes the Manpower sheet, so a manpower row fault (#12, #13) in the same file can't exist:
    # the only combinations that are impossible by construction.
    skips = [(e, w, o) for (o, w), errs in plan.items() if 6 in errs for e in (12, 13) if e in errs]
    assert len(skips) == 2
    assert_planted(tmp_path, plan, skips)
    assert ok, log[-3000:]


def cross_week_runs():
    """138 sequences (last week's fault -> this week's stock-take state), 40 outlets per 3-week run:
    week 1 clean (so last week's file has history of its own), week 2 = fault A, week 3 = state B."""
    seqs = [(a, b) for a in [2] + FILE_FAULTS for b in (None, 16, 17, 18, 19, 23)]
    seqs.sort(key=lambda s: s[0] == 15)                   # spread the six #15 sequences across runs
    runs = [seqs[i::4] for i in range(4)]
    w1, w2, w3 = week_ends(3)
    plans = []
    for r in runs:
        plan = {}
        for o, (a, b) in zip(OUTLETS, r):
            plan[(o, w2)] = [a]
            plan[(o, w3)] = [b] if b else []
        plans.append(plan)
    return plans, w3


def test_every_fault_then_stock_take_next_week(tmp_path):
    """Every file fault followed by a stock-take fault the next week: checks that the cross-week stock rules still
    work after a bad week.
    """
    plans, w3 = cross_week_runs()
    assert sum(len([k for k in p if k[1] == w3]) for p in plans) == 6 * (len(FILE_FAULTS) + 1)
    for i, plan in enumerate(plans):
        folder = tmp_path / f"run{i}"
        ok, log = generate_and_score(folder, 3, plan, seed=6821 + i)
        # By design #16 can't be planted without a usable file last week: none sent (#2) or
        # misnamed (#1). The generator skips it there, so these are the only allowed skips.
        skips = [(16, w3, o) for (o, w), errs in plan.items()
                 if w != w3 and errs and errs[0] in (1, 2)]
        assert_planted(folder, plan, skips)
        assert ok, f"run {i}:\n" + log[-3000:]
