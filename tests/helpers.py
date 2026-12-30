"""Build tiny, hand-made input folders for boundary tests.

Every number is chosen so the arithmetic is exact (e.g. 120 x S$2.50 = S$300 = 3.00% of S$10,000),
so a test sits exactly ON a threshold rather than "somewhere near" it.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook

WEEK = dt.date(2026, 11, 22)                      # a Sunday
DAYS = [WEEK - dt.timedelta(days=6 - i) for i in range(7)]

# A small item master: costs that multiply out exactly
ITEMS = [("IT001", "Test beans", "Beverage", "kg", 2.5), ("IT002", "Test milk", "Dairy", "L", 2.0),
         ("IT003", "Test croissant", "Bakery", "pcs", 1.0)]


def _sheet(wb, title, headers, rows):
    """Add a sheet with a header row and the given rows, in header order, so a test writes exactly the columns the
    real template has.
    """
    ws = wb.create_sheet(title)
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
    return ws


def clean_wastage(day=None):
    """One valid wastage row worth S$5 (2 x S$2.50)."""
    return {"Date": day or DAYS[0], "Item code": "IT001", "Item name": "Test beans", "Category": "Beverage",
            "Quantity": 2, "Unit": "kg", "Reason": "Expired", "Recorded by": "Ana"}


def clean_manpower(hours=8.0):
    """One 8-hour shift per day: 56 hours a week."""
    return [{"Date": d, "Employee ID": "E01", "Role": "Service", "Rostered hours": 8.0,
             "Actual hours": hours, "Overtime hours": 0.0, "Absence code": None} for d in DAYS]


def clean_stock():
    """Opening 10, received 0, closing 10 for every item: zero usage, nothing unexplained."""
    return [{"Item code": c, "Item name": n, "Unit": u, "Opening qty": 10, "Received qty": 0,
             "Closing counted qty": 10} for c, n, _, u, _ in ITEMS]


def clean_incident(**change):
    """One minor, handled incident."""
    r = {"Date": DAYS[1], "Time": "10:30", "Type": "Customer complaint", "Severity": 1,
         "Description": "Wrong order", "Action taken": "Remade the order", "Reported to": "Outlet manager",
         "Closed (Y/N)": "Y"}
    r.update(change)
    return r


def write_outlet(folder: Path, outlet: str, week_end=WEEK, wastage=None, manpower=None, stock=None,
                 cover_week=None, version="v2.1", name=None, incidents=None):
    """stock (Tier 2) switches on the full template, which also has an Incidents sheet (Tier 3):
    an empty one is written unless incidents are given."""
    from validate import load_config
    cfg = load_config()
    wb = Workbook()
    cover = wb.active
    cover.title = cfg["sheets"]["cover"]
    values = {"outlet_code": outlet, "outlet_name": f"Test {outlet}", "area": "Central",
              "week_end": cover_week or week_end, "prepared_by": "Test", "template_version": version,
              "submitted_on": week_end + dt.timedelta(days=1)}
    for label, key in cfg["cover_labels"].items():
        cover.append([label, values[key]])
    _sheet(wb, cfg["sheets"]["wastage"], cfg["wastage_columns"],
           wastage if wastage is not None else [clean_wastage()])
    _sheet(wb, cfg["sheets"]["manpower"], cfg["manpower_columns"],
           manpower if manpower is not None else clean_manpower())
    if stock is not None:
        _sheet(wb, cfg["sheets"]["stock_take"], cfg["stock_take_columns"], stock)
        _sheet(wb, cfg["sheets"]["incidents"], cfg["incident_columns"], incidents or [])
    (folder / "outlet_files").mkdir(parents=True, exist_ok=True)
    path = folder / "outlet_files" / (name or f"OPS-{outlet}-{week_end:%Y%m%d}.xlsx")
    wb.save(path)
    return path


def write_masters(folder: Path, outlets, daily_sales: dict[str, float], week_end=WEEK, weeks=1,
                  recipes=None, mix=None):
    """outlets: codes; daily_sales: {outlet: net sales per day, or a list of 7}. recipes/mix switch Tier 2 on."""
    folder.mkdir(parents=True, exist_ok=True)
    wb = Workbook(); wb.remove(wb.active)
    _sheet(wb, "Outlets", ["Outlet code", "Outlet name", "Area"],
           [{"Outlet code": o, "Outlet name": f"Test {o}", "Area": "Central"} for o in outlets])
    wb.save(folder / "outlet_master.xlsx")
    wb = Workbook(); wb.remove(wb.active)
    _sheet(wb, "Items", ["Item code", "Item name", "Category", "Unit", "Unit cost (S$)"],
           [dict(zip(["Item code", "Item name", "Category", "Unit", "Unit cost (S$)"], i)) for i in ITEMS])
    wb.save(folder / "item_master.xlsx")
    rows = []
    for w in range(weeks):
        for i, d in enumerate(DAYS):
            for o in outlets:
                v = daily_sales[o]
                rows.append({"Outlet code": o, "Date": d - dt.timedelta(weeks=w),
                             "Net sales (S$)": v[i] if isinstance(v, list) else v, "Transactions": 100})
    wb = Workbook(); wb.remove(wb.active)
    _sheet(wb, "Sales", ["Outlet code", "Date", "Net sales (S$)", "Transactions"], rows)
    wb.save(folder / f"POS_export_{week_end:%Y%m%d}.xlsx")
    if recipes is not None:
        wb = Workbook(); wb.remove(wb.active)
        _sheet(wb, "Menu", ["Menu code", "Menu item", "Category", "Price (S$)"], [])
        _sheet(wb, "Recipes", ["Menu code", "Menu item", "Item code", "Quantity", "Unit"], recipes)
        wb.save(folder / "recipes.xlsx")
        wb = Workbook(); wb.remove(wb.active)
        _sheet(wb, "Product mix", ["Outlet code", "Date", "Menu code", "Menu item", "Quantity sold", "Revenue (S$)"],
               mix or [])
        wb.save(folder / f"POS_items_{week_end:%Y%m%d}.xlsx")


TIER2_RECIPES = [{"Menu code": "M01", "Menu item": "Test drink", "Item code": "IT002", "Quantity": 500, "Unit": "ml"}]


def tier2_mix(outlet: str, qty_per_day: int = 0):
    """One week of POS product-mix rows for a single test drink, or none if qty is 0. The stock tests can then set
    exactly how much the recipes should have used.
    """
    return [{"Outlet code": outlet, "Date": d, "Menu code": "M01", "Menu item": "Test drink",
             "Quantity sold": qty_per_day, "Revenue (S$)": qty_per_day * 5.0} for d in DAYS] if qty_per_day else []
