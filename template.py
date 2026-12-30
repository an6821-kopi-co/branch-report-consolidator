"""
template.py - make the blank weekly workbook that branches fill in (option C).

The template is built from the same config.yaml the validator uses, so the sheet names, column headers,
Cover labels, template version and dropdown lists always match the rules the file will be checked against.
If the folder has an item master, the item codes become a dropdown and the stock-take sheet is pre-filled
with every stock item, so a branch only types the counts.

Usage
-----
  python template.py --in examples/sample_input --out "Kopi & Co template v2.1.xlsx"

Libraries
---------
  openpyxl : writes the workbook, including the dropdowns (data validation) and the hidden lists they use.
"""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import validate

HEAD_FONT = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
INPUT_FILL = PatternFill("solid", fgColor="FFF8E1")      # cells the branch fills in on the Cover
ROWS = 300                                               # dropdowns and date checks cover this many rows

# column header -> allowed_values key (a dropdown in that column)
LIST_COLUMNS = {
    "Category": "category", "Reason": "reason", "Role": "role", "Absence code": "absence_code",
    "Type": "incident_type", "Severity": "incident_severity", "Closed (Y/N)": "incident_closed",
}
DATE_COLUMNS = {"Date"}
NUMBER_COLUMNS = {"Quantity", "Rostered hours", "Actual hours", "Overtime hours",
                  "Opening qty", "Received qty", "Closing counted qty"}


def default_name(cfg: dict) -> str:
    """File name of the blank template, e.g. 'Kopi & Co template v3.xlsx'. The version is in the name so branches
    and HQ can tell at a glance whether an old template is in use (rule #4).
    """
    return f"{cfg['company']} template {cfg['template_version']}.xlsx"


def _load_items(folder: Path | None) -> list[dict]:
    """Rows of the item master, if the data folder has one, for the item dropdown on the stock-take sheet.
    Returns an empty list otherwise, so a template can still be made before any master exists.
    """
    p = Path(folder) / "item_master.xlsx" if folder else None
    if not p or not p.exists():
        return []
    _, rows = validate.read_table(load_workbook(p, read_only=True).active)
    return rows


def _areas(folder: Path | None) -> list[str]:
    """The distinct areas in the outlet master, sorted, for the Area dropdown on the Cover sheet. Empty if there
    is no master: the cell is then free text instead of failing.
    """
    p = Path(folder) / "outlet_master.xlsx" if folder else None
    if not p or not p.exists():
        return []
    _, rows = validate.read_table(load_workbook(p, read_only=True).active)
    return sorted({str(r.get("Area")) for r in rows if r.get("Area")})


def build_template(folder: Path | None, out: Path) -> Path:
    """Write a blank branch workbook for the setup that applies to `folder` (its own config.yaml if it has one).

    Why dropdowns and checks: preventing an error at entry is cheaper than finding it later, so the template
    restricts items, reasons, absence codes and dates to valid values. The lists live on a hidden sheet because
    Excel caps a typed list at 255 characters.
    """
    cfg = validate.load_config(folder)
    items, areas = _load_items(folder), _areas(folder)
    wb = Workbook()

    # Hidden sheet holding every dropdown list (a list typed into the rule itself is capped at 255 characters)
    lists = wb.create_sheet("Lists")
    list_ref: dict[str, str] = {}
    named = dict(cfg["allowed_values"])
    if items:
        named["item_code"] = [r["Item code"] for r in items]
    if areas:
        named["area"] = areas
    for col, (key, values) in enumerate(named.items(), start=1):
        letter = lists.cell(row=1, column=col, value=key).column_letter
        for i, v in enumerate(values, start=2):
            lists.cell(row=i, column=col, value=v)
        list_ref[key] = f"=Lists!${letter}$2:${letter}${len(values) + 1}"
    lists.sheet_state = "hidden"

    # Cover: label in column A, the branch's answer in column B (the validator reads it by label)
    cover = wb.active
    cover.title = cfg["sheets"]["cover"]
    cover["A1"] = f"{cfg['company']} - weekly report"
    cover["A1"].font = Font(bold=True, size=14)
    fields = {v: k for k, v in cfg["cover_labels"].items()}
    for i, label in enumerate(cfg["cover_labels"], start=3):
        cover.cell(row=i, column=1, value=label).font = HEAD_FONT
        c = cover.cell(row=i, column=2)
        c.fill = INPUT_FILL
        field = cfg["cover_labels"][label]
        if field == "template_version":
            c.value = cfg["template_version"]                   # error #4 checks this: don't change it
        if field in ("week_end", "submitted_on"):
            c.number_format = "dd/mm/yyyy"
            dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)",
                                showErrorMessage=True, error="Enter a date, e.g. 22/11/2026")
            cover.add_data_validation(dv)
            dv.add(c.coordinate)
        if field == "area" and "area" in list_ref:
            dv = DataValidation(type="list", formula1=list_ref["area"], allow_blank=False)
            cover.add_data_validation(dv)
            dv.add(c.coordinate)
    week_label = fields.get("week_end", "Week ending")
    cover.cell(row=len(cfg["cover_labels"]) + 4, column=1,
               value=f"{week_label}: the Sunday that ends the week. Save the file as "
                     f"{cfg.get('file_prefix', 'OPS')}-<code>-<YYYYMMDD>.xlsx").font = Font(italic=True, color="666666")
    cover.column_dimensions["A"].width, cover.column_dimensions["B"].width = 22, 30

    # One sheet per table the setup has
    tables = [("wastage", "wastage_columns"), ("manpower", "manpower_columns"),
              ("stock_take", "stock_take_columns"), ("incidents", "incident_columns")]
    for sheet_key, cols_key in tables:
        if sheet_key not in cfg["sheets"] or cols_key not in cfg:
            continue
        ws = wb.create_sheet(cfg["sheets"][sheet_key])
        headers = cfg[cols_key]
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = HEAD_FONT, HEAD_FILL
            c.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        for i, h in enumerate(headers, start=1):
            letter = ws.cell(row=1, column=i).column_letter
            ws.column_dimensions[letter].width = max(12, len(h) + 4)
            rng = f"{letter}2:{letter}{ROWS + 1}"
            key = LIST_COLUMNS.get(h) or ("item_code" if h == "Item code" and "item_code" in list_ref else None)
            if key and key in list_ref:
                dv = DataValidation(type="list", formula1=list_ref[key], allow_blank=True, showErrorMessage=True,
                                    error=f"Choose a value from the list for {h}")
            elif h in DATE_COLUMNS:
                dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)",
                                    allow_blank=True, showErrorMessage=True, error="Enter a date, e.g. 17/11/2026")
                for row in ws.iter_rows(min_row=2, max_row=ROWS + 1, min_col=i, max_col=i):
                    row[0].number_format = "dd/mm/yyyy"
            elif h in NUMBER_COLUMNS:
                dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                                    allow_blank=True, showErrorMessage=True,
                                    error=f"{h}: enter a number without units, e.g. 2.5")
            else:
                continue
            ws.add_data_validation(dv)
            dv.add(rng)
        if sheet_key == "stock_take" and items:                 # every stock item listed: just enter the counts
            for r in items:
                ws.append([r["Item code"], r["Item name"], r["Unit"]])

    # Item list the branch can look codes up in
    if items:
        il = wb.create_sheet("Item list")
        il.append(["Item code", "Item name", "Category", "Unit"])
        for c in il[1]:
            c.font, c.fill = HEAD_FONT, HEAD_FILL
        for r in items:
            il.append([r["Item code"], r["Item name"], r.get("Category"), r.get("Unit")])
        for letter, w in zip("ABCD", (12, 30, 16, 8)):
            il.column_dimensions[letter].width = w

    # How to fill it in
    help_ = wb.create_sheet("How to fill in")
    help_.column_dimensions["A"].width = 100
    lines = [
        f"{cfg['company']} weekly report, template {cfg['template_version']}",
        "",
        "1. Fill in the yellow cells on the Cover. Leave the template version as it is.",
        "2. One row per entry on each sheet. Pick from the dropdowns where there is one.",
        "3. Quantities and hours are numbers only: 2, not '2kg'.",
        "4. Dates must fall in the reporting week (Monday to Sunday).",
        f"5. Save as {cfg.get('file_prefix', 'OPS')}-<code>-<week-ending date as YYYYMMDD>.xlsx and send it to HQ.",
        "",
        "Don't rename, move or delete sheets or column headings: HQ's app reads them by name.",
    ]
    for i, t in enumerate(lines, start=1):
        help_.cell(row=i, column=1, value=t).font = Font(bold=i == 1, size=13 if i == 1 else 11)

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    validate.log.info("Blank template written: %s", out)
    return out


def main() -> None:
    """Command line: build the blank template from a data folder's settings and item master. HQ can make a new
    template without opening the app, e.g. after a rule change.
    """
    ap = argparse.ArgumentParser(description="Make the blank weekly workbook branches fill in")
    ap.add_argument("--in", dest="folder", type=Path, default=None,
                    help="data folder: its config.yaml (if any) and item master are used")
    ap.add_argument("--out", type=Path, default=None)
    a = ap.parse_args()
    out = a.out or Path(default_name(validate.load_config(a.folder)))
    print(build_template(a.folder, out))


if __name__ == "__main__":
    main()
