"""
mailer.py - emails to branches. Clean branches are emailed automatically; everything else is a draft HQ checks.

Who decides what (human in the loop):
  - A branch with nothing to fix (kind "ok") gets its note sent automatically through HQ's own Outlook, after HQ
    confirms the batch in the app ("Send N, draft M?"). Nothing in it needs a judgement.
  - A branch with anything held, blocked or missing gets a DRAFT. HQ reads it, edits it if needed and presses Send.
Guardrails on automatic sending (any one failing turns the email back into a draft):
  - email: auto_send_ok is true, and the mode is Outlook (HQ's own mailbox: no password stored anywhere);
  - the address looks like an email address and isn't a placeholder (.example, .test, .invalid, .localhost);
  - the branch hasn't already been sent this week's email (re-running never sends twice).
Every email, sent or drafted, is recorded in reports/email_log.csv with the run ID and who ran it.

Which branches get a draft, and which wording (all wording is in config.yaml, email: subjects / bodies):
  missing     - no file and the deadline has passed: a reminder (no attachment)
  blocking    - the file can't be used: please resend, with the branch's note attached
  provisional - held entries the branch must correct, note attached (also used when the file is OK but something
                still needs the branch, e.g. a duplicate copy)
  ok          - nothing to fix: an acknowledgement with the branch's note attached, sent automatically when the
                guardrails above allow (email: draft_for_ok false = no email at all for clean branches)

Two ways to make the drafts (email: email_mode):
  outlook - a draft in HQ's own Outlook Drafts folder (Windows, Outlook installed; uses pywin32)
  eml     - one .eml file per branch in reports/email_drafts_<date>/; double-click opens it in Outlook, Apple Mail or
            Thunderbird as a new message ready to send (the X-Unsent header)
  auto    - Outlook if it is available, otherwise .eml

Libraries
---------
  email (standard library) : builds the .eml messages with the Word note attached.
  win32com (pywin32)        : talks to Outlook on Windows. Optional: without it, auto falls back to .eml.
"""

from __future__ import annotations

import csv
import datetime as dt
import logging
import mimetypes
import string
import sys
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path

import insights
import outputs
import tracker
import validate

log = logging.getLogger("kopi")


@dataclass
class Draft:
    """One email for one branch and week: who it goes to, the subject and body, the note attached, and whether it
    was sent. 'note' records why a clean branch's email was left as a draft rather than sent (for example, a
    placeholder address), so the log can explain every decision. 'ref' tags the draft with outlet and week, so
    a later run can find and replace it instead of leaving an out-of-date draft behind.
    """
    outlet: str
    kind: str                     # missing | blocking | provisional | ok
    to: str
    subject: str
    body: str
    attachment: Path | None
    sent: bool = False            # True once Outlook has sent it
    note: str = ""                # why it is a draft rather than sent, when it could have been sent
    ref: str = ""                 # outlet|week: a later run replaces the draft with the same ref


class _Keep(dict):
    """Unknown {placeholders} are left as they are instead of failing."""
    def __missing__(self, key):
        """Return the placeholder unchanged, e.g. '{deadline}', so HQ sees which field was missing in the draft
        instead of the app crashing.
        """
        return "{" + key + "}"


def fill(template: str, values: dict) -> str:
    """Fill an email template's {placeholders} from values. HQ edits the wording in config.yaml, so a typo in a
    placeholder must not stop the emails: unknown names are left visible (see _Keep) for HQ to spot in the
    draft.
    """
    return string.Formatter().vformat(template or "", (), _Keep(values))


def kind_for(status: str, issues: list[str], overdue: bool, cfg: dict) -> str | None:
    """Which email a branch gets this week, or None for no email. A missing file is only chased after the
    deadline, so nobody is nagged early. Blocked and held files always get an email, because the branch has
    something to fix. Clean branches get an acknowledgement only if the setting draft_for_ok is on. One
    function decides this, so the app, the tracker and the log always agree.
    """
    if status == "Missing":
        return "missing" if overdue else None
    if status == "Blocking":
        return "blocking"
    if status == "Provisional" or issues:
        return "provisional"
    return "ok" if cfg["email"].get("draft_for_ok") else None


def plan(v, out_dir: Path, now: dt.datetime | None = None) -> list[Draft]:
    """One draft per branch that needs one this week. Builds the branch notes first if they aren't there, or if
    they were built from an earlier run or older targets, so an email never carries an out-of-date note."""
    now = now or dt.datetime.now()
    cfg, em = v.cfg, v.cfg["email"]
    due = validate.deadline(cfg, v.week_end)
    resend_by = now + dt.timedelta(days=int(cfg["submission"]["resend_within_days"]))
    files = outputs.primary_files(v)
    notes_dir = Path(out_dir) / f"notes_{v.week_end:%Y%m%d}"
    need_notes = False
    drafts = []
    hist, targets = insights.context(v)
    for code, m in v.outlets.items():
        if v.scope is not None and code not in v.scope:
            continue
        f = files.get(code)
        issues = tracker.branch_issues(v, code)
        kind = kind_for(f.status if f else "Missing", issues, now > due, cfg)
        if not kind:
            continue
        note = notes_dir / f"{code}_{v.week_end:%Y%m%d}.docx" if kind != "missing" else None
        need_notes |= bool(note and (not note.exists() or not outputs.notes_current(v, out_dir)))
        values = {"company": cfg["company"], "outlet": code, "outlet_name": m.get("Outlet name") or code,
                  "manager": m.get("Manager") or "Outlet Manager", "week": f"{v.week_end:%d %b %Y}",
                  "deadline": f"{due:%a %d %b, %H:%M}", "resend_by": f"{resend_by:%a %d %b}",
                  "file_name": f"{cfg['file_prefix']}-{code}-{v.week_end:%Y%m%d}.xlsx",
                  "issues": "\n".join(f"  - {i}" for i in issues) or "  - see the attached note",
                  "headline": insights.headline(insights.outlet_view(v, hist, targets, code))}
        values["hq_name"] = fill(em.get("hq_name", "{company} HQ"), values)
        subject = fill((em.get("subjects") or {}).get(kind, "{company}: weekly report for w/e {week}"), values)
        body = fill((em.get("bodies") or {}).get(kind, "Please see the attached note.\n\n{hq_name}"), values)
        drafts.append(Draft(code, kind, str(m.get("Manager email") or ""), subject, body.strip() + "\n", note,
                            ref=f"{code}|{v.week_end:%Y-%m-%d}"))
    if need_notes:
        outputs.build_notes(v, out_dir)
    return drafts


def outlook_available() -> bool:
    """True only on Windows with Outlook's COM library installed. Otherwise the app writes .eml drafts instead.
    The check is done when emailing rather than at import, so the app still runs on a Mac or a PC without
    Outlook.
    """
    if not sys.platform.startswith("win"):
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def _retire_old_eml(folder: Path, outlets: set[str]) -> list[str]:
    """An earlier draft for the same outlet and week (e.g. KC34_provisional.eml, before HQ accepted the held row)
    must not sit next to the new one, where it could be sent by mistake. It is moved, not deleted, to
    superseded/ with the time it was replaced, so what was drafted before stays on record."""
    moved = []
    if not folder.exists():
        return moved
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    for p in folder.glob("*.eml"):
        outlet = p.stem.split("_", 1)[0]
        if outlet in outlets:
            dest = folder / "superseded" / f"{p.stem}_replaced-{stamp}.eml"
            dest.parent.mkdir(exist_ok=True)
            p.replace(dest)
            moved.append(p.name)
            log.info("Earlier draft %s replaced; kept in %s", p.name, dest.parent.name)
    return moved


def _write_eml(drafts: list[Draft], folder: Path) -> list[Path]:
    """Write each draft as a .eml file with its note attached. 'X-Unsent' makes Outlook and most mail apps open
    it as a new message ready to send, so HQ reviews and sends it with one click. Earlier drafts for the same
    outlets are moved aside first (_retire_old_eml), so only the current version can be sent.
    """
    folder.mkdir(parents=True, exist_ok=True)
    _retire_old_eml(folder, {d.outlet for d in drafts})
    paths = []
    for d in drafts:
        msg = EmailMessage()
        msg["To"] = d.to
        msg["Subject"] = d.subject
        msg["X-Unsent"] = "1"                           # opens as a new message to send, not a received one
        msg.set_content(d.body)
        if d.attachment and d.attachment.exists():
            ctype = mimetypes.guess_type(d.attachment.name)[0] or "application/octet-stream"
            main, sub = ctype.split("/", 1)
            msg.add_attachment(d.attachment.read_bytes(), maintype=main, subtype=sub, filename=d.attachment.name)
        p = folder / f"{d.outlet}_{d.kind}.eml"
        p.write_bytes(bytes(msg))
        paths.append(p)
    return paths


def _write_outlook(drafts: list[Draft], send: set[str] | None = None) -> int:
    """Each draft goes to Outlook's Drafts folder, except outlets in `send`, which are sent.

    Why tag drafts: each draft carries the outlet and week, so a later run can find and replace its own earlier
    draft (see _retire_old_outlook) and never touches anything HQ wrote.
    """
    import win32com.client
    app = win32com.client.Dispatch("Outlook.Application")
    send = send or set()
    _retire_old_outlook(app, {d.ref for d in drafts if d.ref})
    for d in drafts:
        mail = app.CreateItem(0)                         # 0 = mail item
        mail.To, mail.Subject, mail.Body = d.to, d.subject, d.body
        if d.ref:                                        # lets a later run find and replace this draft
            try:
                mail.UserProperties.Add(REF_PROPERTY, 1).Value = d.ref     # 1 = text
            except Exception:
                pass
        if d.attachment and d.attachment.exists():
            mail.Attachments.Add(str(d.attachment.resolve()))
        if d.outlet in send:
            mail.Send()                                  # clean branch, guardrails passed, batch confirmed by HQ
            d.sent = True
        else:
            mail.Save()                                  # into Drafts for HQ to check
    return len(drafts)


REF_PROPERTY = "BranchReportRef"


def _retire_old_outlook(app, refs: set[str]) -> int:
    """Drafts this app saved earlier for the same outlet and week (tagged with REF_PROPERTY) are out of date once
    the outlet's results change, so they go to Deleted Items (recoverable) before the new draft is saved. Only
    the app's own unsent drafts are touched: nothing HQ wrote, and nothing already sent."""
    if not refs:
        return 0
    n = 0
    try:
        items = app.GetNamespace("MAPI").GetDefaultFolder(16).Items          # 16 = Drafts
        old = []
        for i in range(items.Count, 0, -1):
            try:
                prop = items.Item(i).UserProperties.Find(REF_PROPERTY)
                if prop is not None and prop.Value in refs:
                    old.append(items.Item(i))
            except Exception:
                continue
        for m in old:
            log.info("Earlier Outlook draft replaced (moved to Deleted Items): %s", m.Subject)
            m.Delete()
            n += 1
    except Exception as e:                               # never block the new drafts over the clean-up
        log.warning("Couldn't check Outlook Drafts for earlier versions (%s). Delete old drafts by hand.", e)
    return n


# ---------- automatic sending for clean branches: guardrails and the email log ----------
PLACEHOLDER_DOMAINS = (".example", ".test", ".invalid", ".localhost", ".local")
LOG_FIELDS = ["Run ID", "Logged at", "Run by", "Week ending", "Outlet", "Kind", "To", "Subject", "Result"]


def email_log_path(out_dir: Path) -> Path:
    """The email log: one CSV in the reports folder, appended to on every run. CSV was chosen because any tool
    can open it and appending never rewrites past entries, which keeps the audit trail intact.
    """
    return Path(out_dir) / "email_log.csv"


def already_sent(out_dir: Path, week: dt.date) -> set[str]:
    """Outlets whose email for this week was sent in an earlier run.

    Why: a clean branch is never emailed twice for the same week, however many times HQ re-runs the app.
    """
    p = email_log_path(out_dir)
    if not p.exists():
        return set()
    with p.open(newline="", encoding="utf-8-sig") as fh:
        return {r["Outlet"] for r in csv.DictReader(fh) if r.get("Week ending") == f"{week:%Y-%m-%d}"
                and r.get("Result") == "Sent"}


def emailed_this_week(out_dir: Path, week: dt.date) -> set[str]:
    """Outlets that already have an email (sent or drafted) for this week in the log.

    Why: after HQ decides on a held row, the app uses this to offer to re-make that branch's email, because the
    one it has carries the old note.
    """
    p = email_log_path(out_dir)
    if not p.exists():
        return set()
    with p.open(newline="", encoding="utf-8-sig") as fh:
        return {r["Outlet"] for r in csv.DictReader(fh) if r.get("Week ending") == f"{week:%Y-%m-%d}"}


def send_check(d: Draft, cfg: dict, sent_before: set[str]) -> str:
    """Empty if this email may be sent automatically; otherwise the reason it stays a draft.

    Why these guardrails: only clean ('ok') emails can ever go automatically, and only with automatic sending
    switched on, a real address and no earlier send this week. Placeholder domains such as .example are refused,
    so test data can never email anyone. Every refusal gives a reason, which goes in the email log.
    """
    if d.kind != "ok":
        return "needs HQ review"
    if not cfg["email"].get("auto_send_ok", True):
        return "automatic sending is off (email: auto_send_ok)"
    to = (d.to or "").strip().lower()
    if "@" not in to or " " in to or to.startswith("@") or to.endswith("@"):
        return "no valid email address in the outlet master"
    if to.endswith(PLACEHOLDER_DOMAINS):
        return "placeholder address (example data)"
    if d.outlet in sent_before:
        return "already sent this week"
    return ""


def to_send(v, out_dir: Path, drafts: list[Draft], mode: str | None = None) -> list[Draft]:
    """The drafts that would be sent automatically (the app asks HQ to confirm this batch first).

    Why: this is the batch HQ is shown and must confirm. Without Outlook on Windows nothing is sent, and the
    clean drafts say why.
    """
    mode = (mode or v.cfg["email"].get("email_mode") or "auto").lower()
    if mode not in ("outlook", "auto") or not outlook_available():
        for d in drafts:
            if d.kind == "ok":
                d.note = "sending needs Outlook on Windows"
        return []
    before = already_sent(out_dir, v.week_end)
    out = []
    for d in drafts:
        why = send_check(d, v.cfg, before)
        d.note = why if d.kind == "ok" else ""
        if not why:
            out.append(d)
    return out


def _log_emails(v, out_dir: Path, drafts: list[Draft], skipped: list[Draft], now: dt.datetime) -> None:
    """Append one line per email to the log: run ID, time, who ran it, outlet, kind, recipient, subject and
    result (sent, drafted for review and why, or skipped because it was already sent). This is the record that
    answers 'did we tell the branch, and when?'. If the CSV is open in Excel, the same lines are still in the
    run log and the app says so, rather than losing them silently.
    """
    p = email_log_path(out_dir)
    new = not p.exists()
    rows = []
    for d in drafts + skipped:
        result = ("Sent" if d.sent else "Not emailed: already sent this week" if d in skipped
                  else "Drafted for HQ review" + (f" ({d.note})" if d.note and d.note != "needs HQ review" else ""))
        rows.append({"Run ID": getattr(v, "run_id", ""), "Logged at": f"{now:%Y-%m-%d %H:%M:%S}",
                     "Run by": getattr(v, "user", ""), "Week ending": f"{v.week_end:%Y-%m-%d}", "Outlet": d.outlet,
                     "Kind": d.kind, "To": d.to, "Subject": d.subject, "Result": result})
        log.info("Email %s %s: %s", d.outlet, d.kind, result)
    try:
        Path(out_dir).mkdir(parents=True, exist_ok=True)
        with p.open("a", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=LOG_FIELDS)
            if new:
                w.writeheader()
            w.writerows(rows)
    except PermissionError:
        log.warning("Couldn't add to %s: it is open in Excel. The log file above has the same lines.", p.name)


def make_drafts(v, out_dir: Path, mode: str | None = None, now: dt.datetime | None = None,
                send: bool = True) -> tuple[str, list[Draft], Path | None]:
    """Make this week's emails. Clean branches that pass every guardrail are sent (Outlook only) when `send` is
    True; everything else is a draft. Returns (where they went: "outlook" or "eml", the emails, the .eml folder).
    The app shows HQ the batch (to_send) and asks before calling this with send=True."""
    now = now or dt.datetime.now()
    drafts = plan(v, out_dir, now)
    mode = (mode or v.cfg["email"].get("email_mode") or "auto").lower()
    folder = Path(out_dir) / f"email_drafts_{v.week_end:%Y%m%d}"
    sent_before = already_sent(out_dir, v.week_end)
    skipped = [d for d in drafts if d.kind == "ok" and d.outlet in sent_before]      # never email twice
    drafts = [d for d in drafts if d not in skipped]
    if not drafts:
        if skipped:
            _log_emails(v, out_dir, [], skipped, now)
        return mode, [], None
    sending = {d.outlet for d in to_send(v, out_dir, drafts, mode)} if send else set()
    if not send:
        for d in drafts:
            if d.kind == "ok":
                d.note = "HQ chose not to send automatically"
    if mode in ("outlook", "auto") and outlook_available():
        try:
            n = _write_outlook(drafts, sending)
            k = sum(d.sent for d in drafts)
            log.info("%d emails: %d sent to clean branches, %d drafts in Outlook for HQ to check", n, k, n - k)
            _log_emails(v, out_dir, drafts, skipped, now)
            tracker.mark_emailed(out_dir, v.week_end, [d.outlet for d in drafts], now)
            return "outlook", drafts, None
        except Exception as e:                           # Outlook closed, a security prompt, no profile...
            _log_emails(v, out_dir, [d for d in drafts if d.sent], [], now)   # whatever did go out is on record
            if mode == "outlook":
                raise RuntimeError(f"Outlook couldn't make the emails ({type(e).__name__}: {e}). "
                                   "Open Outlook and try again, or set email_mode to eml.") from None
            log.warning("Outlook unavailable (%s); writing .eml files instead", e)
            drafts = [d for d in drafts if not d.sent]
            for d in drafts:
                if d.kind == "ok":
                    d.note = "Outlook failed; drafted instead"
    elif mode == "outlook":
        raise RuntimeError("Outlook drafts need Windows with Outlook installed. Set email_mode to eml or auto.")
    paths = _write_eml(drafts, folder)
    log.info("%d email drafts written to %s", len(paths), folder)
    _log_emails(v, out_dir, drafts, skipped, now)
    tracker.mark_emailed(out_dir, v.week_end, [d.outlet for d in drafts], now)
    return "eml", drafts, folder
