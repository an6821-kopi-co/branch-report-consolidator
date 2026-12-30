"""
tracker.py - the follow-up tracker: which branches haven't sent their file, sent it late, or must resend it.

The validator looks at one week at a time. HQ's chasing spans weeks: a file blocked on Monday should come back
by Wednesday, a branch that is late every week needs a conversation. So every Validate adds this week's position
to a tracker workbook in the reports folder (follow_up_tracker.xlsx) and keeps what it knew before:

  * Received / Hours late  - against the deadline in config.yaml (submission: deadline_day, deadline_time)
  * Versions               - how many different files the branch has sent for that week (a resend adds one)
  * First flagged / Cleared on - when the problem was first seen and when a clean file replaced it
  * Next step              - what HQ does now: chase, wait for the resend (and until when), or nothing

The workbook has an Open items sheet (what to chase today, most overdue first), All weeks (the full log, which
the app reads back) and Repeat branches (late, missing or blocked in two or more of the last four weeks).

Libraries
---------
  openpyxl : reads the previous tracker back and writes the new one (formatting, filters, frozen headers).
"""

from __future__ import annotations

import datetime as dt
import logging
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import outputs
import validate

log = logging.getLogger("kopi")
NAME = "follow_up_tracker.xlsx"
HQ_ONLY = {22, 24, 26}                 # nothing the branch can fix
COLUMNS = ["Week ending", "Outlet", "Outlet name", "Area", "Manager", "Manager email", "Deadline", "Received",
           "Hours late", "Status", "First status", "Versions", "Issues for the branch", "First flagged",
           "Cleared on", "Email drafted", "Next step", "Overdue (days)", "Last checked", "Source", "File check"]
HEAD = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
FILLS = {"Missing": "FBEBEB", "Blocking": "FBEBEB", "Provisional": "F9EEDA", "OK": "E5F4E4"}
REPEAT_WEEKS = 4


@dataclass
class FollowUp:
    """What the Follow-up tab shows after a run: the tracker's path, the week and its deadline, every row in the
    tracker, what to chase today and the repeat branches. 'saved' is False when the tracker couldn't be
    written (for example, it was open in Excel). The app then still shows the position but warns that the file
    on disk is behind, rather than failing the run.
    """
    path: Path
    week: dt.date
    deadline: dt.datetime
    rows: list[dict]                                   # every row in the tracker
    open_items: list[dict] = field(default_factory=list)
    repeat: list[dict] = field(default_factory=list)
    saved: bool = True

    def counts(self) -> dict:
        """The five numbers on the Follow-up tab and in the deck: branches missing past the deadline, late files,
        files to resend (blocked or held), open items to chase and repeat branches. Counted from this week's
        rows only, so earlier weeks can't inflate the chase list.
        """
        this = [r for r in self.rows if r["Week ending"] == self.week]
        return {"missing_overdue": sum(r["Status"] == "Missing" and (r["Overdue (days)"] or 0) > 0 for r in this),
                "late": sum((r["Hours late"] or 0) > 0 for r in this),
                "resend": sum(r["Status"] in ("Blocking", "Provisional") for r in this),
                "open": len(self.open_items), "repeat": len(self.repeat)}


def tracker_path(out_dir: Path) -> Path:
    """Where the tracker lives: one file in the reports folder, kept across weeks. A single file builds the
    history that the repeat-branch count needs, and HQ always knows where to find it.
    """
    return Path(out_dir) / NAME


def received_time(f, cfg: dict) -> dt.datetime | None:
    """When HQ counts the file as received: the Cover's Submitted on, or the file's saved time (config).

    Why a choice: some chains go by the branch's own Submitted on field, others by when the file was saved into
    the folder, which the branch doesn't type in. HQ chooses in the settings, and the tracker's Read me says
    which rule is in force.
    """
    if cfg["submission"]["received_time"] == "cover":
        s = f.submitted
        if isinstance(s, dt.datetime):
            return s
        if isinstance(s, dt.date):                     # a date without a time: counted as the start of that day
            return dt.datetime.combine(s, dt.time(0, 0))
    try:
        return dt.datetime.fromtimestamp(f.path.stat().st_mtime).replace(microsecond=0)
    except OSError:
        return None


def branch_issues(v, code: str) -> list[str]:
    """What the branch itself must fix: blocking and held entries not yet decided by HQ, by error name.

    Why only these: warnings and HQ-only issues need nothing from the branch, so the email and the tracker list
    just what the branch must do.
    """
    names = v.cfg["error_names"]
    counts: dict[int, int] = {}
    for e in v.exceptions:
        if e.outlet == code and e.error not in HQ_ONLY and e.severity in ("Blocking", "Held for review") \
                and e.resolution not in validate.RESOLVED:
            counts[e.error] = counts.get(e.error, 0) + 1
    return [f"{names.get(n, f'Error {n}')}" + (f" ({c} entries)" if c > 1 else "") for n, c in sorted(counts.items())]


def week_rows(v, now: dt.datetime) -> list[dict]:
    """This week's position for every branch in the master.

    Why every branch: a branch that sent nothing still gets a row (Missing), so it is chased instead of being
    absent from the list.
    """
    due = validate.deadline(v.cfg, v.week_end)
    files = outputs.primary_files(v)
    rows = []
    for code, m in v.outlets.items():
        if v.scope is not None and code not in v.scope:
            continue
        f = files.get(code)
        got = received_time(f, v.cfg) if f else None
        check = ""
        if f and f.path.exists():
            st = f.path.stat()
            check = f"{st.st_size}-{int(st.st_mtime)}"
        rows.append({
            "Week ending": v.week_end, "Outlet": code, "Outlet name": m.get("Outlet name"), "Area": m.get("Area"),
            "Manager": m.get("Manager"), "Manager email": m.get("Manager email"), "Deadline": due,
            "Received": got, "Hours late": round(max(0.0, (got - due).total_seconds() / 3600), 1) if got else None,
            "Status": f.status if f else "Missing", "Issues for the branch": "; ".join(branch_issues(v, code)),
            "File check": check, "Last checked": now, "Source": "Validate"})
    return rows


def _read(path: Path) -> list[dict]:
    """Read the tracker's 'All weeks' sheet back into rows, so a new run keeps what earlier runs knew (first
    status, when a file was received, when HQ emailed). Dates come back from Excel as datetimes and are turned
    back into dates so the keys match. A missing file or sheet gives an empty history rather than an error.
    The workbook is always closed, because Windows won't let the tracker be saved over a file that is still
    open.
    """
    if not path.exists():
        return []
    wb = load_workbook(path, read_only=True)
    try:
        if "All weeks" not in wb.sheetnames:
            return []
        it = wb["All weeks"].iter_rows(values_only=True)
        head = list(next(it, []))
        out = []
        for r in it:
            if not r or r[0] is None:
                continue
            d = dict(zip(head, r))
            for k in ("Week ending",):
                if isinstance(d.get(k), dt.datetime):
                    d[k] = d[k].date()
            out.append(d)
        return out
    finally:
        wb.close()                  # release the file before the tracker is saved over it (Windows)


def merge(old: dict | None, new: dict, now: dt.datetime) -> dict:
    """Carry what the tracker already knew (first status, when flagged, versions, when cleared, emails).

    Why carry these: the tracker must remember that a branch was late or blocked even after it fixed the file,
    otherwise repeat problems would disappear from the record.
    """
    bad = ("Missing", "Blocking", "Provisional")
    if old is None:
        new.update({"First status": new["Status"], "Versions": 1 if new["File check"] else 0,
                    "First flagged": now if new["Status"] in bad else None, "Cleared on": None, "Email drafted": None})
        return new
    new["First status"] = old.get("First status") or new["Status"]
    versions = old.get("Versions") or 0
    if new["File check"] and new["File check"] != old.get("File check"):
        versions += 1                                       # a different file than last time: a resend
    new["Versions"] = versions
    new["First flagged"] = old.get("First flagged") or (now if new["Status"] in bad else None)
    new["Email drafted"] = old.get("Email drafted")
    if old.get("Source") == "Validate":
        new["Source"] = "Validate"
    was_bad = old.get("Status") in bad or old.get("Cleared on")
    new["Cleared on"] = old.get("Cleared on") if new["Status"] not in bad else None
    if new["Status"] not in bad and was_bad and not new["Cleared on"]:
        new["Cleared on"] = now
    return new


def next_step(r: dict, cfg: dict, now: dt.datetime) -> tuple[str, float | None]:
    """(what HQ does next, days overdue) for one row.

    Why: each row tells HQ what to do now (chase, wait for the resend, decide held entries, nothing) and how
    overdue it is, so the Open items list can be worked through from the top.
    """
    days = int(cfg["submission"]["resend_within_days"])
    if r["Status"] == "Missing":
        if now < r["Deadline"]:
            return "Not due yet", None
        return "Chase for the file", round((now - r["Deadline"]).total_seconds() / 86400, 1)
    if r["Status"] in ("Blocking", "Provisional") or r.get("Issues for the branch"):   # OK, but e.g. a duplicate
        since = r.get("Email drafted") or r.get("First flagged") or now
        due = since + dt.timedelta(days=days)
        what = {"Blocking": "resend", "Provisional": "corrections"}.get(r["Status"], "reply")
        if now > due:
            return f"Chase: {what} was due {due:%a %d %b}", round((now - due).total_seconds() / 86400, 1)
        if not r.get("Email drafted"):
            return f"Send note; {what} due {due:%a %d %b}", None
        return f"Await {what} (due {due:%a %d %b})", None
    if (r.get("Hours late") or 0) > 0:
        return "Received late: no action this week", None
    return "", None


def repeat_branches(rows: list[dict], weeks: int = REPEAT_WEEKS) -> list[dict]:
    """Branches with a problem (late, missing, blocked or held) in two or more of the last few weeks
    (REPEAT_WEEKS, 4 by default). Two weeks is the threshold because one bad week happens to anyone, while a
    pattern is worth a phone call rather than another email. Both the first status and the current one count,
    so a branch that fixed its file after a nudge still shows the problem happened. Sorted with the worst
    first.
    """
    recent = sorted({r["Week ending"] for r in rows})[-weeks:]
    out = {}
    for r in rows:
        if r["Week ending"] not in recent:
            continue
        o = out.setdefault(r["Outlet"], {"Outlet": r["Outlet"], "Outlet name": r["Outlet name"], "Weeks": len(recent),
                                         "Late": 0, "Missing": 0, "Blocked": 0, "Held entries": 0})
        o["Late"] += (r.get("Hours late") or 0) > 0
        o["Missing"] += r["Status"] == "Missing" or r.get("First status") == "Missing"
        o["Blocked"] += r.get("First status") == "Blocking" or r["Status"] == "Blocking"
        o["Held entries"] += r.get("First status") == "Provisional" or r["Status"] == "Provisional"
    rep = []
    for o in out.values():
        o["Weeks with a problem"] = sum(1 for w in recent if any(
            r["Outlet"] == o["Outlet"] and r["Week ending"] == w and (
                (r.get("Hours late") or 0) > 0 or r["Status"] in ("Missing", "Blocking", "Provisional")
                or r.get("First status") in ("Missing", "Blocking", "Provisional")) for r in rows))
        if o["Weeks with a problem"] >= 2:
            rep.append(o)
    return sorted(rep, key=lambda o: (-o["Weeks with a problem"], o["Outlet"]))


def _write(path: Path, rows: list[dict], fu: "FollowUp", cfg: dict) -> None:
    """Write the tracker workbook: a Read me sheet explaining every tab and the settings in force, then Open
    items, All weeks and Repeat branches. The tracker is rebuilt in full on every run rather than edited in
    place: this is simpler and can't leave half-updated rows, and _read/merge keep everything earlier runs
    knew. The Read me says plainly that edits made in the file are overwritten, so nobody relies on them.
    """
    wb = Workbook()
    rd = wb.active
    rd.title = "Read me"
    lines = [(f"{cfg['company']} - follow-up tracker", None),
             ("Deadline", f"{cfg['submission']['deadline_day']} {cfg['submission']['deadline_time']} after each "
                          "week ends (Settings tab, or submission: in config.yaml)"),
             ("Resend within", f"{cfg['submission']['resend_within_days']} days of HQ's note"),
             ("Received time", "the Cover's Submitted on" if cfg["submission"]["received_time"] == "cover"
              else "when the file was saved into the folder"),
             ("Updated", f"{dt.datetime.now():%d %b %Y %H:%M} by the report app. Every Validate updates it; edits "
                         "made here are overwritten, except that the app keeps what it already knew."),
             ("Open items", "What to chase today, most overdue first"),
             ("All weeks", "Every branch, every week checked. Source = History: a week before the tracker started, "
                           "read once for the repeat-branch count and not chased"),
             ("Repeat branches", f"Late, missing or blocked in 2+ of the last {REPEAT_WEEKS} weeks: worth a call "
                                 "rather than another email")]
    for a, b in lines:
        rd.append([a, b])
    rd["A1"].font = Font(bold=True, size=14)
    rd.column_dimensions["A"].width, rd.column_dimensions["B"].width = 18, 110

    def table(title, head, data, widths=None):
        """Add one formatted sheet: bold header, status colours that match the app, Singapore date formats,
        sensible column widths, a frozen header row and a filter. Shared by every tab so the tracker looks and
        works the same throughout.
        """
        ws = wb.create_sheet(title)
        ws.append(head)
        for c in ws[1]:
            c.font, c.fill = HEAD, HEAD_FILL
        for d in data:
            ws.append([d.get(h) for h in head])
            fill = FILLS.get(d.get("Status"))
            if fill:
                ws.cell(row=ws.max_row, column=head.index("Status") + 1).fill = PatternFill("solid", fgColor=fill) \
                    if "Status" in head else None
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, dt.datetime):
                    c.number_format = "ddd dd/mm/yyyy hh:mm"
                elif isinstance(c.value, dt.date):
                    c.number_format = "dd/mm/yyyy"
        for i, h in enumerate(head, start=1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = (widths or {}).get(h, max(11, len(h) + 3))
        ws.freeze_panes = "A2"
        if data:
            ws.auto_filter.ref = ws.dimensions
        return ws

    open_head = ["Outlet", "Outlet name", "Week ending", "Status", "Next step", "Overdue (days)", "Issues for the branch",
                 "Manager", "Manager email", "Received", "Hours late", "Versions", "Email drafted"]
    table("Open items", open_head, fu.open_items,
          {"Outlet name": 26, "Next step": 46, "Issues for the branch": 60, "Manager email": 30, "Received": 20,
           "Email drafted": 20})
    table("All weeks", COLUMNS, sorted(rows, key=lambda r: (r["Week ending"], r["Outlet"]), reverse=False),
          {"Outlet name": 26, "Issues for the branch": 50, "Next step": 46, "Manager email": 30, "Deadline": 20,
           "Received": 20, "First flagged": 20, "Cleared on": 20, "Email drafted": 20, "Last checked": 20})
    table("Repeat branches", ["Outlet", "Outlet name", "Weeks with a problem", "Weeks", "Late", "Missing", "Blocked",
                              "Held entries"], fu.repeat, {"Outlet name": 26})
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def update(v, out_dir: Path, folder: Path | None = None, now: dt.datetime | None = None,
           backfill: int = REPEAT_WEEKS - 1) -> FollowUp:
    """Add this week's position to the tracker (and earlier weeks in the folder it hasn't seen yet, so repeat
    branches show from the first run). Returns what the app shows on its Follow-up tab."""
    now = (now or dt.datetime.now()).replace(microsecond=0)
    path = tracker_path(out_dir)
    old = {(r["Week ending"], r["Outlet"]): r for r in _read(path)}
    fresh = week_rows(v, now)
    if folder is not None and backfill:
        import gui_logic
        level = log.level
        log.setLevel(logging.WARNING)
        try:
            for w in gui_logic.available_weeks(folder):
                if w < v.week_end and backfill and not any(k[0] == w for k in old):
                    past = week_rows(validate.Validator(Path(folder), w).run(), now)
                    for r in past:              # weeks before the tracker started: kept for the repeat-branch
                        r["Source"] = "History"   # count, but HQ has presumably dealt with them already
                    fresh += past
                    backfill -= 1
        finally:
            log.setLevel(level)
    for r in fresh:
        key = (r["Week ending"], r["Outlet"])
        old[key] = merge(old.get(key), r, now)
    rows = list(old.values())
    for r in rows:
        if isinstance(r.get("Deadline"), dt.datetime):
            r["Next step"], r["Overdue (days)"] = next_step(r, v.cfg, now)
    fu = FollowUp(path, v.week_end, validate.deadline(v.cfg, v.week_end), rows)
    fu.open_items = sorted((r for r in rows if r.get("Source") != "History" and r.get("Next step") and r["Next step"] not in
                            ("Not due yet", "Received late: no action this week")),
                           key=lambda r: (-(r.get("Overdue (days)") or 0), r["Week ending"], r["Outlet"]))
    fu.repeat = repeat_branches(rows)
    try:
        _write(path, rows, fu, v.cfg)
        log.info("Follow-up tracker updated: %s (%d open items)", path, len(fu.open_items))
    except PermissionError:
        fu.saved = False
        log.warning("Follow-up tracker not saved: %s is open in Excel. Close it and validate again.", path.name)
    return fu


def mark_emailed(out_dir: Path, week: dt.date, outlets: list[str], when: dt.datetime | None = None) -> None:
    """Record that HQ's email drafts were made, so the resend deadline runs from the email.

    Why: the branch can only be expected to resend after it has been told, so the resend clock starts when the
    email went out, not when the week ended.
    """
    path = tracker_path(out_dir)
    rows = _read(path)
    when = (when or dt.datetime.now()).replace(microsecond=0)
    hit = False
    for r in rows:
        if r["Week ending"] == week and r["Outlet"] in outlets:
            r["Email drafted"], hit = when, True
    if not hit:
        return
    try:
        wb = load_workbook(path)
        ws = wb["All weeks"]
        head = [c.value for c in ws[1]]
        i_w, i_o, i_e = head.index("Week ending"), head.index("Outlet"), head.index("Email drafted")
        for row in ws.iter_rows(min_row=2):
            w = row[i_w].value
            w = w.date() if isinstance(w, dt.datetime) else w
            if w == week and row[i_o].value in outlets:
                row[i_e].value = when
                row[i_e].number_format = "ddd dd/mm/yyyy hh:mm"
        wb.save(path)
    except PermissionError:
        log.warning("Couldn't record the emails in %s: it is open in Excel.", path.name)
