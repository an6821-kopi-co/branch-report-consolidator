"""Observability and traceability: every run is identified (app version, settings, who), every input is
fingerprinted, every outlet's result and every HQ decision is logged, settings changes say what changed, and
the safety net (#26) tells HQ what to do next."""
import datetime as dt
import hashlib
import logging
import re
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import gui_logic  # noqa: E402
import outputs  # noqa: E402
import validate  # noqa: E402

WEEK = dt.date(2026, 11, 22)
EXAMPLE = Path(__file__).resolve().parents[1] / "examples" / "sample_input"


@pytest.fixture
def folder(tmp_path):
    """A private copy of the example week, so a test can change files without affecting the others."""
    d = tmp_path / "in"
    shutil.copytree(EXAMPLE, d)
    return d


@pytest.fixture
def info_log(caplog):
    """Capture the app's log at INFO level, where the audit lines are written."""
    caplog.set_level(logging.INFO, logger="kopi")
    return caplog


def _messages(caplog):
    """The plain text of every captured log line."""
    return [r.getMessage() for r in caplog.records]


def test_run_header_identifies_version_settings_and_user(folder, info_log):
    """Every run starts with a header naming its run ID, app version, settings file fingerprint and user, so any
    result can be traced to what produced it.
    """
    v = validate.Validator(folder, WEEK).run()
    assert re.fullmatch(r"\d{8}-\d{6}", v.run_id)
    cfg = validate.config_path(folder)
    assert v.config_hash == hashlib.sha256(cfg.read_bytes()).hexdigest()[:12]
    header = [m for m in _messages(info_log) if m.startswith(f"Run {v.run_id} |")]
    assert header and f"app v{validate.APP_VERSION}" in header[0] and v.config_hash in header[0] \
        and f"run by {v.user}" in header[0]
    assert any(m.startswith(f"Run {v.run_id} finished in") for m in _messages(info_log))
    assert v.duration is not None and v.duration >= 0


def test_every_input_is_fingerprinted(folder):
    """Every file read (outlet files and HQ's inputs) is recorded with its size, time and a SHA-256 that matches
    the file on disk.
    """
    v = validate.Validator(folder, WEEK).run()
    names = {i["File"] for i in v.inputs}
    assert {f.path.name for f in v.files} <= names                       # every outlet file
    assert {"item_master.xlsx", "outlet_master.xlsx", "recipes.xlsx"} <= names    # and HQ's inputs
    for i in v.inputs:
        p = folder / ("outlet_files" if i["Role"] == "Outlet file" else "") / i["File"]
        assert i["SHA-256"] == hashlib.sha256(p.read_bytes()).hexdigest()


def test_one_log_line_per_outlet_with_its_rules(folder, info_log):
    """Exactly one log line per outlet with its status and the rules it raised, so the log alone answers 'why is
    KC34 provisional?'.
    """
    v = validate.Validator(folder, WEEK).run()
    msgs = _messages(info_log)
    for f in v.files:
        line = [m for m in msgs if m.startswith(f"{f.outlet} {f.path.name}: {f.status}")]
        assert len(line) == 1, f.path.name
        for e in {e.error for e in v.exceptions if e.file == f.path.name}:
            assert f"#{e}" in line[0]
    for e in (e for e in v.exceptions if e.error == 2):
        assert f"{e.outlet}: Missing (#2)" in msgs


def test_quiet_reruns_of_earlier_weeks_dont_flood_the_log(folder, info_log):
    """Re-checking earlier weeks for the trends doesn't fill the log with old weeks' lines."""
    log = logging.getLogger("kopi")
    log.setLevel(logging.WARNING)            # what the trend and pattern checks do for earlier weeks
    try:
        validate.Validator(folder, WEEK).run()
    finally:
        log.setLevel(logging.INFO)
    assert not [m for m in _messages(info_log) if ": Missing (#2)" in m or ".xlsx: " in m]


def _decide(path: Path, picks: list[str]) -> list[tuple]:
    """Set HQ decisions (in order) on the first held rows found on the data sheets; returns (sheet, row)."""
    wb, chosen = load_workbook(path), []
    for ws in wb.worksheets:
        head = [c.value for c in ws[1]]
        if "HQ decision" not in head or "Status" not in head:
            continue
        i, s = head.index("HQ decision"), head.index("Status")
        for row in ws.iter_rows(min_row=2):
            if row[s].value == "Held for review" and len(chosen) < len(picks):
                row[i].value = picks[len(chosen)]
                chosen.append((ws.title, row))
    wb.save(path)
    return chosen


def test_every_hq_decision_is_logged_and_listed(folder, tmp_path, info_log):
    """Every HQ decision is logged and listed in the workbook's Decisions log with its outcome."""
    out = tmp_path / "out"
    v, _ = gui_logic.run_validation(folder, WEEK, out)
    book = outputs.build_workbook(v, outputs.consolidated_path(out, WEEK))
    assert len(_decide(book, ["Reject", "Accept"])) == 2
    v2, _ = gui_logic.run_validation(folder, WEEK, out)
    assert len(v2.decision_log) == 2
    outcomes = {d["Decision"]: d["Outcome"] for d in v2.decision_log}
    assert outcomes["Reject"] == "Applied: rejected by HQ"
    assert outcomes["Accept"].startswith(("Applied: accepted by HQ", "Not applied:"))
    assert sum(m.startswith("HQ decision: ") for m in _messages(info_log)) == 2
    book2 = outputs.build_workbook(v2, outputs.consolidated_path(out, WEEK))
    rows = list(load_workbook(book2, read_only=True)["Decisions log"].iter_rows(values_only=True))
    assert rows[0][:3] == ("Run ID", "Read at", "Run by") and len(rows) == 3
    assert all(r[0] == v2.run_id and r[2] == v2.user for r in rows[1:])


def test_decision_on_a_changed_row_is_logged_as_ignored(folder, tmp_path, info_log):
    """A decision on a row the outlet has since changed is not applied, and the log says so with a warning, so HQ
    never unknowingly approves different numbers.
    """
    v = validate.Validator(folder, WEEK).run()
    e = next(e for e in v.exceptions if e.severity == "Held for review" and e.row)
    stale = {(e.file, e.sheet, e.row): ("Accept", "0" * 12)}           # fingerprint of an older version
    v2 = validate.Validator(folder, WEEK, decisions=stale).run()
    assert v2.decision_log[0]["Outcome"].startswith("Ignored: the outlet has changed this row")
    assert any(rec.levelno == logging.WARNING and "Ignored" in rec.getMessage() for rec in info_log.records)


def test_decision_for_a_row_that_no_longer_exists_is_listed(folder):
    """A decision for a row that no longer exists is listed as not applied rather than silently dropped."""
    gone = {("OPS-KC01-20261122.xlsx", "Wastage log", 999): ("Reject", "abc")}
    v = validate.Validator(folder, WEEK, decisions=gone).run()
    assert v.decision_log[0]["Outcome"].startswith("Not applied: row not found")


def test_safety_net_tells_hq_what_to_do(folder, monkeypatch):
    """If a check crashes on one outlet, only that file is blocked (#26), the others are unaffected, and the
    finding says what HQ should do.
    """
    blocked = {f.outlet for f in validate.Validator(folder, WEEK).run().files if f.status == "Blocking"}
    real = validate.Validator.check_file

    def crash_on_kc05(self, f):
        """Simulated bug: the file check crashes on KC05 only."""
        if f.outlet == "KC05":
            raise KeyError("Quantity")
        return real(self, f)

    monkeypatch.setattr(validate.Validator, "check_file", crash_on_kc05)
    v = validate.Validator(folder, WEEK).run()
    e26 = [e for e in v.exceptions if e.error == 26]
    assert len(e26) == 1 and e26[0].outlet == "KC05"
    assert "KeyError" in e26[0].detail                                 # for the maintainer
    assert "Next step for HQ" in e26[0].detail and v.run_id in e26[0].detail   # for HQ
    assert all(f.status != "Blocking" or f.outlet in blocked | {"KC05"} for f in v.files)  # others unaffected


def test_workbook_carries_run_details_and_keeps_previous(folder, tmp_path, info_log):
    """The workbook records the run details and inputs, and a rebuild keeps the previous copy."""
    out = tmp_path / "out"
    v, _ = gui_logic.run_validation(folder, WEEK, out)
    path = outputs.consolidated_path(out, WEEK)
    outputs.build_workbook(v, path)
    outputs.build_workbook(v, path)                                     # rebuilding keeps the old copy
    assert path.with_suffix(".prev.xlsx").exists()
    assert any(m.startswith("Previous consolidated workbook kept as") for m in _messages(info_log))
    wb = load_workbook(path, read_only=True)
    readme = {r[0]: r[1] for r in wb["Read me"].iter_rows(values_only=True) if r[0]}
    assert v.run_id in readme["Run"] and v.config_hash in readme["Settings used"]
    meta = {r[0]: r[1] for r in wb["Run details"].iter_rows(values_only=True) if r and r[0]}
    assert meta["App version"] == validate.APP_VERSION and meta["Settings fingerprint"] == v.config_hash
    assert "No HQ decisions were read in this run." in \
        [c for r in wb["Decisions log"].iter_rows(values_only=True) for c in r]


def test_settings_save_logs_what_changed_and_who(tmp_path, monkeypatch, info_log):
    """Saving thresholds logs each changed value (old and new) and who changed it, and keeps a backup of the
    settings file.
    """
    here = tmp_path / "app"
    here.mkdir()
    shutil.copy(validate.HERE / "config.yaml", here / "config.yaml")
    monkeypatch.setattr(validate, "HERE", here)
    monkeypatch.setattr(gui_logic, "CONFIG", here / "config.yaml")
    vals = gui_logic.read_thresholds()
    old = vals["wastage_pct_of_sales_warn"]
    vals["wastage_pct_of_sales_warn"] = 4.5
    gui_logic.save_thresholds(vals)
    line = [m for m in _messages(info_log) if m.startswith("Thresholds saved to")]
    assert line and f"by {validate.run_user()}" in line[0]
    assert f"wastage_pct_of_sales_warn: {old} -> 4.5" in line[0]
    assert "food_cost_band" not in line[0]                              # unchanged values aren't listed
    gui_logic.save_thresholds(gui_logic.read_thresholds())              # save again with nothing changed
    assert [m for m in _messages(info_log) if m.startswith("Thresholds saved to")][-1].endswith("no values changed")
