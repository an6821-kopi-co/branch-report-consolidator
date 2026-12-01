"""
mailer.py - email drafts to branches. The app never sends: HQ checks each draft and presses Send.

Why drafts, not sending: a wrong address in the outlet master would send one branch's figures to another, and
sending needs a mail password stored somewhere. A person reading each draft first removes both risks, and is how
most HQ teams would start using this anyway.

Which branches get a draft, and which wording (all wording is in config.yaml, email: subjects / bodies):
  missing     - no file and the deadline has passed: a reminder (no attachment)
  blocking    - the file can't be used: please resend, with the branch's note attached
  provisional - held entries the branch must correct, note attached (also used when the file is OK but something
                still needs the branch, e.g. a duplicate copy)
  ok          - nothing to fix, note attached (only if email: draft_for_ok is true)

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

import datetime as dt
import logging
import mimetypes
import string
import sys
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path

import outputs
import tracker
import validate

log = logging.getLogger("kopi")


@dataclass
class Draft:
    outlet: str
    kind: str                     # missing | blocking | provisional | ok
    to: str
    subject: str
    body: str
    attachment: Path | None


class _Keep(dict):
    """Unknown {placeholders} are left as they are instead of failing."""
    def __missing__(self, key):
        return "{" + key + "}"


def fill(template: str, values: dict) -> str:
    return string.Formatter().vformat(template or "", (), _Keep(values))


def kind_for(status: str, issues: list[str], overdue: bool, cfg: dict) -> str | None:
    if status == "Missing":
        return "missing" if overdue else None
    if status == "Blocking":
        return "blocking"
    if status == "Provisional" or issues:
        return "provisional"
    return "ok" if cfg["email"].get("draft_for_ok") else None


def plan(v, out_dir: Path, now: dt.datetime | None = None) -> list[Draft]:
    """One draft per branch that needs one this week. Builds the branch notes first if they aren't there."""
    now = now or dt.datetime.now()
    cfg, em = v.cfg, v.cfg["email"]
    due = validate.deadline(cfg, v.week_end)
    resend_by = now + dt.timedelta(days=int(cfg["submission"]["resend_within_days"]))
    files = outputs.primary_files(v)
    notes_dir = Path(out_dir) / f"notes_{v.week_end:%Y%m%d}"
    need_notes = False
    drafts = []
    for code, m in v.outlets.items():
        if v.scope is not None and code not in v.scope:
            continue
        f = files.get(code)
        issues = tracker.branch_issues(v, code)
        kind = kind_for(f.status if f else "Missing", issues, now > due, cfg)
        if not kind:
            continue
        note = notes_dir / f"{code}_{v.week_end:%Y%m%d}.docx" if kind != "missing" else None
        need_notes |= bool(note and not note.exists())
        values = {"company": cfg["company"], "outlet": code, "outlet_name": m.get("Outlet name") or code,
                  "manager": m.get("Manager") or "Outlet Manager", "week": f"{v.week_end:%d %b %Y}",
                  "deadline": f"{due:%a %d %b, %H:%M}", "resend_by": f"{resend_by:%a %d %b}",
                  "file_name": f"{cfg['file_prefix']}-{code}-{v.week_end:%Y%m%d}.xlsx",
                  "issues": "\n".join(f"  - {i}" for i in issues) or "  - see the attached note"}
        values["hq_name"] = fill(em.get("hq_name", "{company} HQ"), values)
        subject = fill((em.get("subjects") or {}).get(kind, "{company}: weekly report for w/e {week}"), values)
        body = fill((em.get("bodies") or {}).get(kind, "Please see the attached note.\n\n{hq_name}"), values)
        drafts.append(Draft(code, kind, str(m.get("Manager email") or ""), subject, body.strip() + "\n", note))
    if need_notes:
        outputs.build_notes(v, out_dir)
    return drafts


def outlook_available() -> bool:
    if not sys.platform.startswith("win"):
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def _write_eml(drafts: list[Draft], folder: Path) -> list[Path]:
    folder.mkdir(parents=True, exist_ok=True)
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


def _write_outlook(drafts: list[Draft]) -> int:
    import win32com.client
    app = win32com.client.Dispatch("Outlook.Application")
    for d in drafts:
        mail = app.CreateItem(0)                         # 0 = mail item
        mail.To, mail.Subject, mail.Body = d.to, d.subject, d.body
        if d.attachment and d.attachment.exists():
            mail.Attachments.Add(str(d.attachment.resolve()))
        mail.Save()                                      # into Drafts; never .Send()
    return len(drafts)


def make_drafts(v, out_dir: Path, mode: str | None = None, now: dt.datetime | None = None) -> tuple[str, list[Draft], Path | None]:
    """Make this week's drafts. Returns (where they went: "outlook" or "eml", the drafts, the .eml folder)."""
    drafts = plan(v, out_dir, now)
    mode = (mode or v.cfg["email"].get("email_mode") or "auto").lower()
    folder = Path(out_dir) / f"email_drafts_{v.week_end:%Y%m%d}"
    if not drafts:
        return mode, [], None
    if mode in ("outlook", "auto") and outlook_available():
        try:
            n = _write_outlook(drafts)
            log.info("%d email drafts saved in Outlook's Drafts folder", n)
            tracker.mark_emailed(out_dir, v.week_end, [d.outlet for d in drafts], now)
            return "outlook", drafts, None
        except Exception as e:                           # Outlook closed, a security prompt, no profile...
            if mode == "outlook":
                raise RuntimeError(f"Outlook couldn't make the drafts ({type(e).__name__}: {e}). "
                                   "Open Outlook and try again, or set email_mode to eml.") from None
            log.warning("Outlook unavailable (%s); writing .eml files instead", e)
    elif mode == "outlook":
        raise RuntimeError("Outlook drafts need Windows with Outlook installed. Set email_mode to eml or auto.")
    paths = _write_eml(drafts, folder)
    log.info("%d email drafts written to %s", len(paths), folder)
    tracker.mark_emailed(out_dir, v.week_end, [d.outlet for d in drafts], now)
    return "eml", drafts, folder
