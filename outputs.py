"""
outputs.py - what HQ takes away from a validation run.

  build_workbook  consolidated_<YYYYMMDD>.xlsx: every counted row in one place, held rows highlighted with an
                  HQ decision column, an Exceptions sheet that links to each cell, and an Outlet summary.
  read_decisions  reads HQ's Accept/Reject back from that workbook for the next run.
  build_notes     one Word note per outlet: its status, its week at a glance, and what to fix.
  build_deck      the Monday flash deck (PowerPoint) for the management meeting.

All three read the validator's results; none of them changes an outlet's file.
"""

from __future__ import annotations

import datetime as dt
import logging
import re
import shutil
import statistics
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import insights
import validate
from validate import RESOLVED, Validator, as_date, fingerprint, is_num

log = logging.getLogger("kopi")

# (validator attribute, consolidated sheet name, config key of the outlet's own sheet name)
DATA_SHEETS = [("wastage", "Wastage", "wastage"), ("manpower", "Manpower", "manpower"),
               ("stock", "Stock take", "stock_take"), ("incidents", "Incidents", "incidents")]
FILL = {"Blocking": "F4C7C3", "Held for review": "FCE5B4", "Warning": "FFF6CC", "Accepted by HQ": "D9EAD3",
        "Rejected by HQ": "E0E0E0", "Missing": "E0E0E0", "Provisional": "FCE5B4", "OK": "D9EAD3"}
HEADER_FILL, HEADER_FONT = PatternFill("solid", fgColor="3B2A20"), Font(bold=True, color="FFFFFF")


# ---------- shared figures ----------
def primary_files(v: Validator) -> dict:
    """One file per outlet: the first one discovery kept (a duplicate copy is the second, and is Blocking).

    Why: every figure and every note must come from exactly one file per outlet. Duplicates are blocked by rule
    #3, and keeping the first file found makes the choice predictable.
    """
    out = {}
    for f in v.files:
        out.setdefault(f.outlet, f)
    return out


def outlet_kpis(v: Validator) -> list[dict]:
    """One row per outlet in the master, in master order. Blocked or missing outlets carry no KPIs.

    Why: a file that is blocked, or whose content was skipped, contributes no figures at all, so nothing
    untrusted reaches a total. Held entries are counted (open_holds) rather than hidden, so the deck and notes
    can say how much is still waiting for HQ.
    """
    files = primary_files(v)
    rows = []
    for code, m in v.outlets.items():
        if v.scope is not None and code not in v.scope:
            continue
        f = files.get(code)
        k = {"code": code, "name": m.get("Outlet name"), "area": m.get("Area"), "file": f.path.name if f else None,
             "status": f.status if f else "Missing", "live": bool(f) and f.status != "Blocking" and not f.skip_content}
        mine = [e for e in v.exceptions if f and e.file == f.path.name]
        k["open_holds"] = sum(e.severity == "Held for review" and e.resolution not in RESOLVED for e in mine)
        k["escalations"] = sum(e.error in (20, 21) for e in mine)
        if k["live"]:
            sales, waste, hours = v.sales(code), v.wastage_cost(f), v.hours(f)
            k.update(sales=round(sales, 2), wastage=round(waste, 2), hours=hours,
                     wastage_pct=round(100 * waste / sales, 2) if sales else None,
                     splh=round(sales / hours, 2) if hours else None)
            fc = v.food_cost(f) if v.tier2 else None
            if fc and sales:
                k.update(theo_fc=round(100 * fc["theoretical"] / sales, 2), act_fc=round(100 * fc["actual"] / sales, 2),
                         unexplained=round(fc["unexplained"], 2),
                         unexplained_pct=round(100 * fc["unexplained"] / sales, 2))
            if v.tier3:
                k.update(v.incident_counts(f))
        rows.append(k)
    return rows


def chain_kpis(v: Validator, kpis: list[dict] | None = None) -> dict:
    """Chain-wide figures for the deck and the notes, from the outlets whose files counted. Sales and wastage are
    summed. Productivity uses the median, so one unusual branch can't drag the chain figure. Food cost is
    weighted by sales, because a simple average would give a small outlet the same weight as the busiest one.
    Extra copies and open holds are counted so the deck can say what is still outstanding.
    """
    kpis = kpis if kpis is not None else outlet_kpis(v)
    live = [k for k in kpis if k["live"]]
    sales = sum(k["sales"] for k in live)
    waste = sum(k["wastage"] for k in live)
    splh = [k["splh"] for k in live if k.get("splh")]
    act = [k for k in live if k.get("act_fc") is not None]
    return {"week": v.week_end, "outlets": len(kpis), "reported": sum(k["status"] != "Missing" for k in kpis),
            "live": len(live), "status": {s: sum(k["status"] == s for k in kpis)
                                          for s in ("OK", "Provisional", "Blocking", "Missing")},
            "sales": round(sales, 2), "wastage": round(waste, 2),
            "wastage_pct": round(100 * waste / sales, 2) if sales else None,
            "median_splh": round(statistics.median(splh), 2) if splh else None,
            # sales-weighted average of the outlets' food cost % (already percentages: no second x100)
            "act_fc": round(sum(k["act_fc"] * k["sales"] for k in act) / sum(k["sales"] for k in act), 2)
            if act else None,
            "escalations": sum(k["escalations"] for k in kpis),
            # extra copies (duplicates, misnamed copies) blocked while the outlet's main file still counts
            "extra_files": [f.path.name for f in v.files if f not in primary_files(v).values()],
            "open_holds": sum(k["open_holds"] for k in kpis)}


def row_issues(v: Validator) -> dict:
    """(file, outlet sheet name, Excel row) -> the exceptions on that row.

    Why: lets each consolidated row show its own exceptions and status, and lets the Exceptions sheet link
    straight to the row, without searching the whole exception list for every row.
    """
    out: dict = {}
    for e in v.exceptions:
        if e.row is not None:
            out.setdefault((e.file, e.sheet, e.row), []).append(e)
    return out


def row_status(r: dict, issues: list) -> str:
    """The status shown on each consolidated row, in priority order: an HQ decision (accepted or rejected) wins,
    then 'Held for review', then 'Warning', otherwise 'Counted'. The decision comes first because once HQ has
    ruled, that is what the row's figures reflect.
    """
    if r.get("_accepted"):
        return "Accepted by HQ"
    if r.get("_decision") == "Reject":
        return "Rejected by HQ"
    if r["_held"]:
        return "Held for review"
    if issues:
        return "Warning"
    return "Counted"


# ---------- consolidated workbook ----------
def _header(ws, headers, widths=None):
    """Write a sheet's header row in the house style (filled, bold, wrapped), freeze it, and size the columns:
    given widths, otherwise 10 to 40 characters based on the header. Shared by every sheet so the workbook reads
    as one document.
    """
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    for i, h in enumerate(headers, 1):
        w = (widths or {}).get(h, max(10, min(40, len(h) + 4)))
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w


def build_workbook(v: Validator, path: Path) -> Path:
    """Write consolidated_<YYYYMMDD>.xlsx. If HQ's previous copy is there, it is kept as .prev.xlsx first.

    Why one workbook: HQ works in Excel, so everything needed to review the week sits in one place, every
    exception links to its row, and decisions are made in the same file. The earlier copy is kept, so a rebuild
    never loses the decisions HQ typed into it. The 'Row check' fingerprint lets a later run notice if a branch
    changed a row after HQ decided on it.
    """
    cfg = v.cfg
    names = cfg["error_names"]
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        prev = path.with_suffix(".prev.xlsx")
        try:
            shutil.copyfile(path, prev)
            log.info("Previous consolidated workbook kept as %s", prev.name)
        except OSError as e:                              # never stop a build over the backup copy
            log.warning("Couldn't keep the previous workbook as %s: %s", prev.name, e)
    kpis = outlet_kpis(v)
    chain = chain_kpis(v, kpis)
    issues = row_issues(v)
    wb = Workbook()

    # Read me: what each sheet is for, how to record a decision, and the settings in force. Placed first so
    # anyone opening the file, including an auditor, knows how to read it without asking.
    ws = wb.active
    ws.title = "Read me"
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 90
    st = chain["status"]
    lines = [(f"{cfg['company']} - consolidated weekly report", None),
             ("Week ending", f"{v.week_end:%a %d %b %Y}"),
             ("Generated", f"{dt.datetime.now():%d %b %Y %H:%M}"),
             ("Run", f"{v.run_id}  |  app v{validate.APP_VERSION}  |  run by {v.user}  |  details on the Run details sheet"),
             ("Settings used", f"{v.config_file}  (fingerprint {v.config_hash})"),
             ("Outlets", f"{chain['reported']} of {chain['outlets']} sent a file: {st['OK']} OK, {st['Provisional']} "
                         f"provisional, {st['Blocking']} blocking, {st['Missing']} missing"),
             ("Chain wastage", f"{chain['wastage_pct']}% of sales" if chain["wastage_pct"] is not None else "-"),
             ("", None),
             ("Colours", "Amber = held for review: shown but not counted until HQ decides. Yellow = warning: counted."),
             ("", "Green = accepted by HQ (counted). Grey = rejected by HQ (not counted). No fill = counted."),
             ("Blocked files", "Files with a Blocking error aren't in the data sheets at all: see Not consolidated."),
             ("Unusual patterns", "Figures that pass every rule but stand out from other branches or from the branch's "
                                  "own recent weeks (statistics). Questions to ask, not errors."),
             ("", None),
             ("HQ decisions", "1. On a data sheet, filter Status = Held for review."),
             ("", "2. In HQ decision, choose Accept (count the row as entered) or Reject (leave it out)."),
             ("", "3. Save this file under the same name and folder. The app notices and rebuilds every output on the next Validate, Open or Email (or decide in the app: Accept / Reject)."),
             ("", "Accept counts a row only if its values can be counted: text in a number column or an unknown "
                  "item must be fixed by the outlet."),
             ("", "A decision is ignored if the outlet has since changed that row (the Row check column)."),
             ("", "The app never changes an outlet's file."),
             ("", None),
             ("Audit trail", "Run details: every input file with its SHA-256 fingerprint. Decisions log: every HQ "
                             "decision read in this run and what happened to it."),
             ("", "The previous version of this workbook is kept as .prev.xlsx; the app's log is in its logs folder.")]
    for a, b in lines:
        ws.append([a, b])
    ws["A1"].font = Font(bold=True, size=14)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")

    # Outlet summary: one row per outlet in the master, including missing ones, so a gap is visible instead of
    # silently absent. Coloured by status, matching the app and the notes.
    ws = wb.create_sheet("Outlet summary")
    head = ["Outlet", "Name", "Area", "Status", "Net sales (S$)", "Wastage (S$)", "Wastage %", "Labour hours",
            "Sales per labour hour (S$)"]
    if v.tier2:
        head += ["Theoretical food cost %", "Actual food cost %", "Unexplained usage (S$)", "Unexplained %"]
    if v.tier3:
        head += ["Incidents", "Open incidents", "Escalations"]
    head += ["Open holds", "Note"]
    _header(ws, head, {"Name": 28, "Note": 60})
    summary_row = {}
    for k in kpis:
        note = {"Missing": "No file received", "Blocking": "Not consolidated: see Not consolidated sheet"}.get(
            k["status"], f"Provisional: {k['open_holds']} held item(s) await HQ" if k["open_holds"] else "")
        row = [k["code"], k["name"], k["area"], k["status"], k.get("sales"), k.get("wastage"), k.get("wastage_pct"),
               k.get("hours"), k.get("splh")]
        if v.tier2:
            row += [k.get("theo_fc"), k.get("act_fc"), k.get("unexplained"), k.get("unexplained_pct")]
        if v.tier3:
            row += [k.get("incidents"), k.get("open"), k.get("escalations") if k["live"] else None]
        row += [k["open_holds"] or None, note]
        ws.append(row)
        summary_row[k["code"]] = ws.max_row
        ws.cell(ws.max_row, 4).fill = PatternFill("solid", fgColor=FILL[k["status"]])
    last = ws.max_row
    total = ["Chain", "Outlets with a usable file", "", f"{chain['live']} of {chain['outlets']}",
             f"=SUM(E2:E{last})", f"=SUM(F2:F{last})", f'=IF(E{last + 1}=0,"",ROUND(100*F{last + 1}/E{last + 1},2))',
             f"=SUM(H2:H{last})", f'=IF(H{last + 1}=0,"",ROUND(E{last + 1}/H{last + 1},2))']
    ws.append(total)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.auto_filter.ref = f"A1:{ws.cell(1, len(head)).column_letter}{last}"

    # Data sheets: every outlet's rows stacked per sheet type. Each row keeps its source file and row number
    # (traceability), whether it is in the KPIs, its status and issue, an HQ decision dropdown, and a hidden
    # fingerprint (Row check) used to spot later changes to the row.
    files = {f.path.name: f for f in v.files}
    link: dict = {}
    dv_ranges = []
    for attr, title, key in DATA_SHEETS:
        if attr == "stock" and not v.tier2 or attr == "incidents" and not v.tier3:
            continue
        src_sheet = cfg["sheets"][key]
        cols = cfg[{"wastage": "wastage_columns", "manpower": "manpower_columns", "stock": "stock_take_columns",
                    "incidents": "incident_columns"}[attr]]
        extra = {"wastage": ["Unit cost (S$)", "Cost (S$)"], "stock": ["Usage", "Usage cost (S$)"]}.get(attr, [])
        head = ["Outlet", "Source file", "Source row"] + cols + extra + ["In KPIs", "Status", "Error #", "Issue",
                                                                        "HQ decision", "Row check"]
        ws = wb.create_sheet(title)
        _header(ws, head, {"Source file": 26, "Issue": 46, "Description": 40, "Action taken": 30,
                           "Item name": 22, "HQ decision": 13})
        for f in v.files:
            if f.skip_content or f.status == "Blocking":
                continue
            for r in getattr(f, attr):
                found = issues.get((f.path.name, src_sheet, r["_row"]), [])
                status = row_status(r, [e for e in found if e.severity != "Blocking"])
                counted = status in ("Counted", "Warning", "Accepted by HQ")
                vals = [r.get(c) for c in cols]
                if attr == "wastage":
                    item = v.items.get(r["Item code"])
                    cost = float(item["Unit cost (S$)"]) if item else None
                    vals += [cost, cost * r["Quantity"] if cost and is_num(r["Quantity"]) else None]   # unrounded
                elif attr == "stock":
                    item = v.items.get(r["Item code"])
                    ok = all(is_num(r.get(c)) for c in ("Opening qty", "Received qty", "Closing counted qty"))
                    use = round(r["Opening qty"] + r["Received qty"] - r["Closing counted qty"], 3) if ok else None
                    vals += [use, use * float(item["Unit cost (S$)"]) if use is not None and item else None]
                decision = r.get("_decision") or (v.decisions.get((f.path.name, src_sheet, r["_row"])) or (None,))[0]
                vals = [f.outlet, f.path.name, r["_row"]] + vals + [
                    "Yes" if counted else "No", status, ", ".join(str(e.error) for e in found) or None,
                    "; ".join(names.get(e.error, "") for e in found) or None,
                    decision if r["_held"] or r.get("_accepted") else None, fingerprint(r)]
                ws.append(vals)
                link[(f.path.name, src_sheet, r["_row"])] = (title, ws.max_row)
                if status != "Counted":
                    fill = PatternFill("solid", fgColor=FILL[status])
                    for c in ws[ws.max_row]:
                        c.fill = fill
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, (dt.date, dt.datetime)):
                    c.number_format = "dd/mm/yyyy"
        money = [i for i, h in enumerate(head, 1) if "(S$)" in h]
        for row in ws.iter_rows(min_row=2):
            for i in money:
                row[i - 1].number_format = "#,##0.00"            # shown to 2 dp, kept exact so totals add up
        ws.column_dimensions[ws.cell(1, len(head)).column_letter].hidden = True     # Row check
        ws.auto_filter.ref = f"A1:{ws.cell(1, len(head)).column_letter}{max(ws.max_row, 2)}"
        if ws.max_row > 1:
            dv_ranges.append((ws, f"{ws.cell(1, len(head) - 1).column_letter}2:"
                                  f"{ws.cell(1, len(head) - 1).column_letter}{ws.max_row}"))
    for ws, rng in dv_ranges:
        dv = DataValidation(type="list", formula1='"Accept,Reject"', allow_blank=True,
                            errorTitle="HQ decision", error="Choose Accept or Reject (or leave it blank).")
        dv.add(rng)
        ws.add_data_validation(dv)

    # Not consolidated: files kept out of the totals, with the reason (the blocking rules, or too many held
    # rows). Listed separately so nobody mistakes a missing contribution for a zero.
    ws = wb.create_sheet("Not consolidated")
    _header(ws, ["Outlet", "File", "Why", "What the outlet must do"], {"File": 30, "Why": 60, "What the outlet must do": 60})
    nc_row = {}
    for f in v.files:
        if f.status != "Blocking":
            continue
        mine = [e for e in v.exceptions if e.file == f.path.name and e.severity in ("Blocking", "Held for review")]
        blocking = [e for e in mine if e.severity == "Blocking"] or mine
        why = "; ".join(f"#{e.error} {names.get(e.error, '')}" for e in blocking) or "More than 10% of rows held"
        if not any(e.severity == "Blocking" for e in mine):
            why = f"Too many held rows (more than {cfg['thresholds']['held_rows_escalate_pct']}% of a sheet): " + why
        ws.append([f.outlet, f.path.name, why, " ".join(dict.fromkeys(cfg["error_fixes"].get(e.error, "")
                                                                         for e in blocking))])
        nc_row[f.path.name] = ws.max_row
    for k in kpis:
        if k["status"] == "Missing":
            ws.append([k["code"], None, "No file received", cfg["error_fixes"].get(2)])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # Exceptions: every finding with its severity and who it escalates to. Each one links to the exact row (or
    # to Not consolidated or Outlet summary for file-level issues), so HQ can check the evidence in one click
    # instead of hunting for it.
    ws = wb.create_sheet("Exceptions", 2)
    _header(ws, ["Outlet", "File", "Sheet", "Row", "Error #", "Error", "Severity", "Escalate to", "Detail",
                 "HQ decision", "Go to"], {"File": 26, "Error": 34, "Detail": 60, "HQ decision": 22})
    escal = {int(k): val for k, val in (cfg.get("escalate_to") or {}).items()}
    order = {"Blocking": 0, "Held for review": 1, "Warning": 2}
    for e in sorted(v.exceptions, key=lambda e: (order[e.severity], e.outlet, e.error)):
        ws.append([e.outlet, e.file, e.sheet, e.row, e.error, names.get(e.error), e.severity, escal.get(e.error),
                   e.detail, e.resolution or None])
        r = ws.max_row
        target = link.get((e.file, e.sheet, e.row))
        if target:
            ref, label = f"#'{target[0]}'!A{target[1]}", f"{target[0]} row {target[1]}"
        elif e.file in nc_row:
            ref, label = f"#'Not consolidated'!A{nc_row[e.file]}", "Not consolidated"
        elif e.outlet in summary_row:
            ref, label = f"#'Outlet summary'!A{summary_row[e.outlet]}", "Outlet summary"
        else:
            ref = None
        if ref:
            c = ws.cell(r, 11, label)
            c.hyperlink, c.font = ref, Font(color="0563C1", underline="single")
        fill = PatternFill("solid", fgColor=FILL[e.resolution if e.resolution in RESOLVED else e.severity])
        for c in ws[r][:10]:
            c.fill = fill
    ws.auto_filter.ref = f"A1:K{max(ws.max_row, 2)}"

    # Unusual patterns: statistics, not rules. Questions for HQ; nothing here changes a figure or a status
    findings = getattr(v, "findings", None) or []
    ws = wb.create_sheet("Unusual patterns", 3)
    _header(ws, ["Outlet", "Outlet name", "Figure", "This week", "Usual", "Compared with", "How unusual (z)",
                 "Question to ask"], {"Outlet name": 26, "Figure": 30, "Compared with": 24, "Question to ask": 70})
    for f in findings:
        ws.append([f.outlet, f.name, f.label, f.value, f.typical,
                   "Other branches this week" if f.lens == "peers" else "Its own recent weeks", f.z, f.question])
    if not findings:
        ws.append(["None", "No branch's figures stand out from the others or from its own recent weeks."])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    _audit_sheets(wb, v)
    try:
        wb.save(path)
    except PermissionError:
        raise PermissionError(f"Can't save {path.name}: it is probably open in Excel. Close it and try again.") from None
    log.info("Consolidated workbook written: %s", path)
    return path


def _audit_sheets(wb, v: Validator) -> None:
    """Run details (who, when, which app version and settings, every input with its fingerprint) and the
    Decisions log (every HQ decision read in this run and what happened to it)."""
    ws = wb.create_sheet("Run details")
    meta = [("Run ID", v.run_id), ("App version", validate.APP_VERSION),
            ("App build (SHA-256)", validate.build_hash()), ("Run by", v.user),
            ("Started", f"{v.started:%d %b %Y %H:%M:%S}" if v.started else "-"),
            ("Duration (s)", round(v.duration, 1) if v.duration is not None else "-"),
            ("Week ending", f"{v.week_end:%d %b %Y}"), ("Input folder", str(v.folder)),
            ("Settings file", str(v.config_file)), ("Settings fingerprint", v.config_hash)]
    for a, b in meta:
        ws.append([a, b])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.append([])
    head = ["File", "Role", "Outlet", "Bytes", "Modified", "SHA-256"]
    ws.append(head)
    for c in ws[ws.max_row]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
    for i in v.inputs:
        ws.append([i[h] for h in head])
    for col, w in zip("ABCDEF", (30, 13, 9, 10, 20, 66)):
        ws.column_dimensions[col].width = w

    ws = wb.create_sheet("Decisions log")
    head = ["Run ID", "Read at", "Run by", "File", "Outlet", "Sheet", "Excel row", "HQ decision", "Outcome"]
    _header(ws, head, {"Read at": 18, "File": 26, "Sheet": 14, "Outcome": 58})
    when = f"{v.started:%d %b %Y %H:%M}" if v.started else ""
    for d in v.decision_log:
        ws.append([v.run_id, when, v.user, d["File"], d["Outlet"], d["Sheet"], d["Row"], d["Decision"], d["Outcome"]])
    if not v.decision_log:
        ws.append(["", "", "", "No HQ decisions were read in this run."])


def consolidated_path(out_dir: Path, week: dt.date) -> Path:
    """Where the week's consolidated workbook goes. The week-ending date is in the name, so weeks never overwrite
    each other and HQ can find any week by date.
    """
    return Path(out_dir) / f"consolidated_{week:%Y%m%d}.xlsx"


def read_decisions(path: Path, folder: Path | None = None) -> dict:
    """HQ's Accept/Reject from a consolidated workbook -> {(file, outlet sheet, row): (decision, row check)}.

    Why the row check: a decision applies to the row as HQ saw it. If the branch resends a file and the row
    changes, the stored fingerprint no longer matches, and the decision is dropped (and logged as such) rather
    than applied to different numbers. Reading uses data_only and always closes the file, so it works while
    Excel has it open and never locks it on Windows.
    """
    path = Path(path)
    if not path.exists():
        return {}
    cfg = validate.load_config(folder)
    wb = load_workbook(path, read_only=True, data_only=True)
    out = {}
    try:
        for _, title, key in DATA_SHEETS:
            if title not in wb.sheetnames:
                continue
            rows = wb[title].iter_rows(values_only=True)
            head = list(next(rows, []))
            if "HQ decision" not in head:
                continue
            i_file, i_row = head.index("Source file"), head.index("Source row")
            i_dec, i_fp = head.index("HQ decision"), head.index("Row check")
            for r in rows:
                d = str(r[i_dec] or "").strip().capitalize()
                if d in ("Accept", "Reject") and r[i_file] and r[i_row]:
                    out[(r[i_file], cfg["sheets"][key], int(r[i_row]))] = (d, r[i_fp])
    finally:
        wb.close()          # read-only mode keeps the file open until closed: on Windows that blocks HQ's next save
    log.info("%d HQ decisions read from %s", len(out), path.name)
    return out


# ---------- Word notes ----------
def _shade(cell, hex_fill):
    """Shade a Word table cell. python-docx has no API for cell shading, so the w:shd element is added directly.
    Used for the dark header row of the note tables.
    """
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc.append(shd)


def _table(doc, head, rows, widths_cm):
    """Add a table to a branch note in one consistent style: dark header, 10 pt text, fixed column widths. Widths
    are set on both the grid and each cell, because Word reads the cell widths and LibreOffice reads the grid.
    Without both, the table looks different depending on what the branch opens it in.
    """
    from docx.shared import Cm, Pt, RGBColor
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(h)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        _shade(c, "3B2A20")
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = "" if val is None else str(val)
    for i, w in enumerate(widths_cm):           # grid widths (LibreOffice) and cell widths (Word)
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)
            for p in row.cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(10)
    return t


def _fmt(x, unit=""):
    """Format a figure for a note: '-' for no value (never '0', which would mislead), whole dollars for money, two
    decimals for percentages, thousands separators otherwise.
    """
    if x is None:
        return "-"
    if unit == "S$":
        return f"S${x:,.0f}"
    if unit == "%":
        return f"{x:.2f}%"
    return f"{x:,.0f}" if isinstance(x, (int, float)) else str(x)


NOTES_STAMP = ".built_from"


def notes_stamp(v) -> str:
    """What a set of notes was built from: the run (results and HQ decisions) and the targets file as it was.
    Emails compare it before attaching a note, so an outlet can never be sent a note older than HQ's latest
    decision or targets."""
    t = Path(v.folder) / "targets.xlsx"
    tsig = f"{t.stat().st_size}:{t.stat().st_mtime:.3f}" if t.exists() else "none"
    return f"{v.run_id}|{tsig}"


def notes_current(v, out_dir: Path) -> bool:
    """True if the notes folder was built from exactly this run and these targets, according to its stamp file. The
    mailer checks this before attaching notes, so an email can never carry a note from an earlier run. A missing
    or unreadable stamp counts as out of date, which is the safe default.
    """
    p = Path(out_dir) / f"notes_{v.week_end:%Y%m%d}" / NOTES_STAMP
    try:
        return p.read_text(encoding="utf-8").strip() == notes_stamp(v)
    except OSError:
        return False


def build_notes(v: Validator, out_dir: Path) -> list[Path]:
    """One Word note per outlet in the master, in notes_<YYYYMMDD>/.

    Why per-branch Word notes: branch managers aren't Excel users, so each gets one page in plain language:
    their status, every issue with exactly what to do, what was escalated, how their week compares with the
    chain and their own target, and the trend. HQ-only issues (#22, #24, #26) are left out because the branch
    can't act on them. The footer says the branch's file was not changed, which is a promise the app keeps. The
    stamp file written at the end lets the mailer check the notes match the latest run.
    """
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt, RGBColor

    cfg = v.cfg
    names, fixes = cfg["error_names"], cfg["error_fixes"]
    kpis = outlet_kpis(v)
    chain = chain_kpis(v, kpis)
    files = primary_files(v)
    folder = Path(out_dir) / f"notes_{v.week_end:%Y%m%d}"
    folder.mkdir(parents=True, exist_ok=True)
    escal = {int(k): val for k, val in (cfg.get("escalate_to") or {}).items()}
    hist, targets = insights.context(v)
    charts = folder / "_charts"
    charts.mkdir(exist_ok=True)
    colours = {"OK": RGBColor(0x2E, 0x7D, 0x32), "Provisional": RGBColor(0xA1, 0x5C, 0x00),
               "Blocking": RGBColor(0xB3, 0x26, 0x1E), "Missing": RGBColor(0xB3, 0x26, 0x1E)}
    hq_only = {22, 24}
    paths = []
    for k in kpis:
        doc = Document()
        sec = doc.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec, side, Cm(2))
        normal = doc.styles["Normal"]
        normal.font.name, normal.font.size = "Calibri", Pt(11)
        for sname, size in (("Title", 22), ("Heading 1", 14)):
            stl = doc.styles[sname]
            stl.font.name, stl.font.size, stl.font.color.rgb = "Cambria", Pt(size), RGBColor(0x3B, 0x2A, 0x20)

        # Header and status. The status sentence is written for the branch manager, not for HQ, and says what
        # happens next.
        doc.add_paragraph("Weekly report feedback", style="Title")
        p = doc.add_paragraph()
        p.add_run(f"{k['code']}  {k['name']}").bold = True
        p.add_run(f"   ·   {k['area']} area   ·   week ending {v.week_end:%a %d %b %Y}")
        status_text = {
            "OK": "Your report was accepted. Thank you.",
            "Provisional": f"Your report was accepted, but {k['open_holds']} entr{'y is' if k['open_holds'] == 1 else 'ies are'} "
                           "on hold until HQ checks them. The details are below.",
            "Blocking": "Your report couldn't be used this week. Please fix the items below and send it again.",
            "Missing": "We haven't received your report for this week. Please send it as soon as possible."}
        p = doc.add_paragraph()
        r = p.add_run(f"Status: {k['status']}.  ")
        r.bold, r.font.color.rgb = True, colours[k["status"]]
        p.add_run(status_text[k["status"]])

        # What needs fixing: blocking issues first, then held, then warnings, each with the fix in plain words.
        # Decisions HQ has already made are stated, so the branch knows the outcome.
        f = files.get(k["code"])
        mine = [e for e in v.exceptions if e.outlet == k["code"]]      # includes extra copies (#3)
        mine = [e for e in mine if e.error not in hq_only]
        sev_order = {"Blocking": 0, "Held for review": 1, "Warning": 2}
        mine.sort(key=lambda e: (sev_order[e.severity], e.sheet, e.row or 0))
        doc.add_paragraph("What needs fixing", style="Heading 1")
        if not mine:
            doc.add_paragraph("Nothing this week. Thank you for a clean report.")
        else:
            rows = []
            for e in mine:
                todo = fixes.get(e.error, "")
                if e.resolution in RESOLVED:
                    todo = f"{e.resolution.replace(' by HQ', '')} by HQ this week. {todo}"
                where = e.sheet if e.sheet != "(file)" else "Whole file"
                name = names.get(e.error, "")
                found = e.detail if e.detail.lower().startswith(name.lower()[:12]) else f"{name}: {e.detail}"
                rows.append((where, e.row or "", found, todo))
            _table(doc, ["Sheet", "Row", "What we found", "What to do"], rows, [2.8, 1.2, 6.5, 6.5])
        esc = [e for e in mine if e.error in escal]
        if esc:
            doc.add_paragraph("Escalated", style="Heading 1")
            for e in esc:
                doc.add_paragraph(f"{names.get(e.error)}: passed to your {escal[e.error].lower()}.", style="List Bullet")

        # Week at a glance, only for branches whose file counted: their figure against the chain median, their
        # quarter and HQ's own target for them. Comparison stays at chain level, with no ranking of named branches:
        # the note is for improving, not for shaming.
        view = insights.outlet_view(v, hist, targets, k["code"])
        if k["live"]:
            doc.add_paragraph("Your week at a glance", style="Heading 1")
            rows = []
            for m in view:
                rows.append((m["label"], insights.fmt(m["value"], m["unit"]), insights.fmt(m["chain"], m["unit"]),
                             m["quarter"], insights.fmt(m["target"], m["unit"]) if m["target"] is not None else "-",
                             "-" if m["met"] is None else ("Met" if m["met"] else "Not met")))
            rows.insert(0, ("Net sales (from the till)", _fmt(k["sales"], "S$"),
                            _fmt(chain["sales"] / max(chain["live"], 1), "S$") + " avg", "", "", ""))
            if v.tier2:
                rows.append(("Stock used but not explained by sales or logged wastage", _fmt(k.get("unexplained_pct"), "%"),
                             f"warning above {cfg['thresholds']['unexplained_variance_pct']}%", "", "", ""))
            if v.tier3:
                rows.append(("Incidents logged (still open)", f"{k.get('incidents', 0)} ({k.get('open', 0)})", "", "", "", ""))
            _table(doc, ["Measure", "Your outlet", "Chain median", "Your quarter", "Target", "Target met?"], rows,
                   [5.4, 2.4, 2.6, 2.6, 2.0, 2.0])
            note = ("Quarter: where your figure sits among this week's branches (top quarter = best 25%). "
                    "Targets are set for your outlet by HQ.")
            if k["open_holds"]:
                note = "Figures exclude entries on hold. " + note
            r = doc.add_paragraph().add_run(note)
            r.italic, r.font.size = True, Pt(9)
            png = insights.chart_week(view, k["code"], charts / f"{k['code']}_week.png")
            if png:
                doc.add_picture(str(png), width=Cm(17))

        # Trend over the last weeks, with gaps where a file was missing or unusable, never filled in, so a
        # branch can't be shown figures it didn't report.
        if any(m["weeks_usable"] for m in view):
            doc.add_paragraph(f"Your last {len(hist['weeks'])} weeks", style="Heading 1")
            png = insights.chart_trend(view, hist["weeks"], k["code"], charts / f"{k['code']}_trend.png")
            if png:
                doc.add_picture(str(png), width=Cm(17))
            for m in view:
                line = f"{m['label']}: {m['direction']}"
                if m["weeks_met"] is not None:
                    line += f"; at or better than your target in {m['weeks_met']} of {m['weeks_usable']} weeks"
                doc.add_paragraph(line + ".", style="List Bullet")
            r = doc.add_paragraph().add_run("Gaps are weeks when your file was missing or couldn't be used. "
                                            "The chain line is the median of all branches that week.")
            r.italic, r.font.size = True, Pt(9)

        # Footer: when and from which file the note was produced, and a statement that the branch's own file was
        # not changed.
        foot = doc.add_paragraph()
        foot.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = foot.add_run(f"Produced automatically by the {cfg['company']} report app on {dt.date.today():%d %b %Y}"
                           + (f" from your file {f.path.name}. Your file was not changed." if f else "."))
        run.font.size, run.font.color.rgb, run.italic = Pt(9), RGBColor(0x66, 0x66, 0x66), True
        path = folder / f"{k['code']}_{v.week_end:%Y%m%d}.docx"
        try:
            doc.save(path)
        except PermissionError:
            raise PermissionError(f"Can't save {path.name}: it is probably open in Word. Close it and try again.") from None
        paths.append(path)
    shutil.rmtree(charts, ignore_errors=True)            # the pictures are inside the notes now
    (folder / NOTES_STAMP).write_text(notes_stamp(v), encoding="utf-8")   # which results these notes show
    log.info("%d outlet notes written to %s (%d weeks of history, %d branches with HQ targets)", len(paths), folder,
             len(hist["weeks"]), len(targets))
    return paths


# ---------- run history (for the deck's trend slide) ----------
def history(folder: Path, week: dt.date, current: Validator | None = None, weeks: int = 4) -> list[dict]:
    """Chain KPIs for this week and up to `weeks`-1 earlier weeks found in the folder (oldest first).

    Why the folder is scanned rather than a database: the outlet files themselves are the record, so the trend
    can be rebuilt from them at any time. Only Sundays are used (weeks end on Sunday), so a misdated file can't
    add a phantom week. Earlier weeks are cached and re-validated if any file changed.
    """
    pattern = re.compile(validate.load_config(folder)["filename_pattern"])
    found = set()
    for p in (Path(folder) / "outlet_files").glob("*.xlsx"):
        m = pattern.match(p.name)
        if m:
            try:
                found.add(dt.datetime.strptime(m["week_end"], "%Y%m%d").date())
            except ValueError:
                pass
    earlier = sorted(w for w in found if w < week and w.weekday() == 6)[-(weeks - 1):] if weeks > 1 else []
    out = [insights.week_chain(Path(folder), w) for w in earlier]     # cached, re-checked if any file changed
    out.append(chain_kpis(current) if current else chain_kpis(Validator(Path(folder), week).run()))
    return out
