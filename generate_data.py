"""
generate_data.py - Kopi & Co sample-data generator (Tier 1: Cover, Wastage log, Manpower hours)

Produces random but realistic outlet workbooks, a POS sales export, an item master,
and an ANSWER KEY that lists every planted error and the correct KPIs. The answer key
is what lets us prove the validator catches 100% of planted errors.

Two modes
---------
  kit  : the timing-test kit - 5 fixed outlet files with 6 planted errors (1 file clean),
         plus a blank master sheet and a timing log for testers.
  full : a full run - every outlet for N weeks, random faults at a chosen rate
         (this is the 50-100+ file data set the project guide requires).

Usage
-----
  python generate_data.py --mode kit  --out timing_test_kit
  python generate_data.py --mode full --weeks 8 --fault-rate 0.15 --out sample_data

Libraries
---------
  openpyxl : writes .xlsx files cell by cell (we need exact control over sheet names,
             labels and the deliberately wrong values pandas would "helpfully" coerce).
  PyYAML   : reads config.yaml, where every business rule lives.
  random   : a seeded Random instance, so the same seed always gives the same files.
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import random
import shutil
import sys
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

import tier2
import tier3

# Packaged as a Windows .exe (PyInstaller), the app lives next to its config.yaml and examples, which stay
# outside the .exe so HQ can still edit the rules.
HERE = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")

# Item catalogue: (name, category, unit, unit-cost range S$). Codes are assigned in order.
ITEMS = [
    ("Chicken thigh", "Protein", "kg", (8, 11)), ("Chicken breast", "Protein", "kg", (9, 12)),
    ("Beef mince", "Protein", "kg", (14, 18)), ("Smoked salmon", "Protein", "kg", (38, 45)),
    ("Bacon", "Protein", "kg", (16, 20)), ("Eggs", "Protein", "pcs", (0.25, 0.35)),
    ("Ham slices", "Protein", "kg", (14, 17)), ("Tuna (canned)", "Protein", "pcs", (2.2, 2.8)),
    ("Lettuce", "Produce", "kg", (4, 6)), ("Tomato", "Produce", "kg", (3, 4.5)),
    ("Avocado", "Produce", "pcs", (1.2, 1.8)), ("Onion", "Produce", "kg", (1.5, 2.5)),
    ("Mushroom", "Produce", "kg", (7, 9)), ("Spinach", "Produce", "kg", (6, 8)),
    ("Lemon", "Produce", "pcs", (0.4, 0.6)), ("Banana", "Produce", "kg", (2, 3)),
    ("Strawberry", "Produce", "kg", (12, 16)), ("Potato", "Produce", "kg", (1.5, 2.2)),
    ("Fresh milk", "Dairy", "L", (2.6, 3.2)), ("Oat milk", "Dairy", "L", (4.5, 5.5)),
    ("Whipping cream", "Dairy", "L", (7, 9)), ("Cheddar cheese", "Dairy", "kg", (14, 18)),
    ("Butter", "Dairy", "kg", (11, 14)), ("Yoghurt", "Dairy", "kg", (5, 7)),
    ("Cream cheese", "Dairy", "kg", (12, 15)), ("Sourdough loaf", "Bakery", "pcs", (4, 5.5)),
    ("Croissant", "Bakery", "pcs", (1.1, 1.5)), ("Muffin", "Bakery", "pcs", (0.9, 1.3)),
    ("Bagel", "Bakery", "pcs", (0.8, 1.1)), ("Brownie", "Bakery", "pcs", (1.0, 1.4)),
    ("Banana bread slice", "Bakery", "pcs", (0.9, 1.2)), ("Cake slice", "Bakery", "pcs", (2.0, 2.8)),
    ("Coffee beans", "Beverage", "kg", (28, 35)), ("Tea leaves", "Beverage", "kg", (30, 40)),
    ("Orange juice", "Beverage", "L", (4, 5)), ("Chocolate powder", "Beverage", "kg", (12, 15)),
    ("Matcha powder", "Beverage", "kg", (60, 75)), ("Syrup (vanilla)", "Beverage", "L", (9, 12)),
    ("Bottled water", "Beverage", "pcs", (0.3, 0.45)), ("Cold brew concentrate", "Beverage", "L", (8, 10)),
    ("Chicken sandwich (made)", "Prepared", "pcs", (2.8, 3.4)), ("Tuna wrap (made)", "Prepared", "pcs", (2.4, 3.0)),
    ("Caesar salad (made)", "Prepared", "pcs", (3.0, 3.8)), ("Pasta salad (made)", "Prepared", "pcs", (2.5, 3.1)),
    ("Soup of the day", "Prepared", "L", (5, 7)), ("Overnight oats (made)", "Prepared", "pcs", (1.6, 2.1)),
    ("Quiche slice", "Prepared", "pcs", (2.2, 2.8)), ("Fruit cup (made)", "Prepared", "pcs", (1.8, 2.3)),
]

NEIGHBOURHOODS = {
    "East": ["Tampines", "Bedok", "Pasir Ris", "Changi", "Simei", "Paya Lebar", "Marine Parade", "Katong"],
    "West": ["Jurong East", "Clementi", "Bukit Batok", "Boon Lay", "Jurong West", "Pioneer", "Buona Vista", "West Coast"],
    "North": ["Woodlands", "Yishun", "Sembawang", "Admiralty", "Khatib", "Canberra", "Marsiling", "Kranji"],
    "Central": ["Raffles Place", "Orchard", "Tanjong Pagar", "Bugis", "Novena", "Toa Payoh", "Bishan", "Dhoby Ghaut"],
    "North-East": ["Serangoon", "Hougang", "Sengkang", "Punggol", "Ang Mo Kio", "Kovan", "Buangkok", "Lorong Chuan"],
}
FIRST_NAMES = ["Aisha", "Ben", "Chloe", "Daniel", "Farah", "Grace", "Hafiz", "Ivy", "Jun Wei", "Kumar",
               "Li Ting", "Marcus", "Nadia", "Priya", "Ravi", "Siti", "Wei Ling", "Zul"]


# ---------------------------------------------------------------------------
# 1. Master data
# ---------------------------------------------------------------------------
def build_item_master(rng: random.Random, cfg: dict | None = None) -> list[dict]:
    """Assign codes IT001.. and a fixed unit cost to each catalogue item. A setup can bring its own
    catalogue (generator.items in its config); the cafe uses ITEMS above."""
    catalogue = ((cfg or {}).get("generator") or {}).get("items") or ITEMS
    master = []
    for i, (name, cat, unit, (lo, hi)) in enumerate(catalogue, start=1):
        master.append({"code": f"IT{i:03d}", "name": name, "category": cat,
                       "unit": unit, "unit_cost": round(rng.uniform(lo, hi), 2)})
    return master


def build_outlets(rng: random.Random, cfg: dict) -> list[dict]:
    """40 outlets KC01..KC40, 8 per area, each with its own sales level and productivity.

    Why each outlet has its own level: real branches differ in size and efficiency, so the chain median and the
    outlier checks are tested against realistic spread, not 40 identical shops.
    """
    g = cfg["generator"]
    prefix = g.get("code_prefix", "KC")
    outlets, n = [], 0
    for area in g["areas"]:
        for hood in NEIGHBOURHOODS[area]:
            n += 1
            outlets.append({
                "code": f"{prefix}{n:02d}", "name": f"{cfg['company']} {hood}", "area": area,
                "base_sales": rng.uniform(*g["daily_sales_range"]),
                "splh": rng.uniform(*g["splh_range"]),
                "manager": f"{rng.choice(FIRST_NAMES)} {rng.choice('ABCDEFGHKLMNPRSTW')}.",
            })
    return outlets[: g["outlets"]]


# ---------------------------------------------------------------------------
# 2. Simulate one clean outlet-week
# ---------------------------------------------------------------------------
def round_qty(qty: float, unit: str) -> float | int:
    """pcs are whole numbers (1-40); kg and L to 0.1 (0.1-6). The caps stop cheap items
    such as eggs producing unbelievable counts (a cafe does not bin 100 eggs a day)."""
    return min(40, max(1, round(qty))) if unit == "pcs" else min(6.0, max(0.1, round(qty, 1)))


def simulate_week(rng: random.Random, cfg: dict, outlet: dict, items: list[dict], week_end: dt.date,
                  drift: dict | None = None) -> dict:
    """Return POS rows plus clean Wastage and Manpower rows for one outlet and one week.
    drift (full mode): {"waste": x, "splh": y} multipliers that give each outlet its own level and direction over
    the weeks, so trends and targets have something real to show. They scale values; the random draws are the same."""
    g = cfg["generator"]
    drift = drift or {"waste": 1.0, "splh": 1.0}
    days = [week_end - dt.timedelta(days=6 - i) for i in range(7)]   # Mon..Sun
    pos, wastage, manpower = [], [], []

    # Staff pool: 1 manager, 4 kitchen, 4 service, 3 cashier
    mix = g.get("staff_roles") or [["Manager", 1], ["Kitchen", 4], ["Service", 4], ["Cashier", 3]]
    roles = [r for r, n in mix for _ in range(n)]
    staff = [{"id": f"{outlet['code']}-E{i + 1:02d}", "role": r} for i, r in enumerate(roles[: g["staff_per_outlet"]])]

    for d_idx, day in enumerate(days):
        sales = round(outlet["base_sales"] * g["weekday_factor"][d_idx] * rng.gauss(1, 0.08), 2)
        pos.append({"outlet": outlet["code"], "date": day, "net_sales": sales,
                    "transactions": max(1, round(sales / g["avg_ticket"]))})

        # --- Wastage: daily cost target split across 3-7 log entries ---------------
        target = sales * g["food_cost_pct"] * rng.uniform(*g["waste_rate_range"]) * drift["waste"]
        n_rows = rng.randint(3, 7)
        weights = [rng.random() for _ in range(n_rows)]
        for w in weights:
            item = rng.choice(items)
            qty = round_qty(target * w / sum(weights) / item["unit_cost"], item["unit"])
            wastage.append({"Date": day, "Item code": item["code"], "Item name": item["name"],
                            "Category": item["category"], "Quantity": qty, "Unit": item["unit"],
                            "Reason": rng.choice(cfg["allowed_values"]["reason"]),
                            "Recorded by": rng.choice(FIRST_NAMES), "_faults": [],
                            "_phys": (item["code"], qty)})   # what was really wasted (for Tier 2 stock)

        # --- Manpower: hours needed = sales / SPLH, spread over the people on shift ---
        hours_needed = sales / (outlet["splh"] * drift["splh"])
        n_on = min(len(staff), max(3, round(hours_needed / 8)))
        per_head = min(10.0, max(4.0, round(hours_needed / n_on * 2) / 2))   # nearest 0.5 h
        for person in rng.sample(staff, n_on):
            rostered = per_head
            if rng.random() < g["absence_prob"]:
                actual, ot, absence = 0.0, 0.0, rng.choice(cfg["allowed_values"]["absence_code"])
            else:
                actual = rostered + rng.choice([0, 0, 0, 0, 0.5, -0.5, 1.0])
                ot, absence = max(0.0, actual - rostered), None
            manpower.append({"Date": day, "Employee ID": person["id"], "Role": person["role"],
                             "Rostered hours": rostered, "Actual hours": actual,
                             "Overtime hours": ot, "Absence code": absence, "_faults": []})

    return {"outlet": outlet, "week_end": week_end, "template_version": cfg["template_version"],
            "filename": f"{cfg.get('file_prefix', 'OPS')}-{outlet['code']}-{week_end:%Y%m%d}.xlsx",
            "wastage_headers": list(cfg["wastage_columns"]),
            "pos": pos, "wastage": wastage, "manpower": manpower,
            "cover_week_end": week_end, "file_faults": [], "skip_file": False,
            "duplicate": False, "drop_sheet": None}


# ---------------------------------------------------------------------------
# 3. Fault planting - each function changes the outlet-week and records the error number.
#    Row-level faults tag the row ("_faults"); the Excel row number is resolved at write time.
# ---------------------------------------------------------------------------
def f01_bad_filename(rng, cfg, ow, items):
    """Plant fault #1: a file name that doesn't follow the naming pattern, as written by someone who typed their
    own name. The validator can't tell which outlet and week such a file belongs to, so it is a file-level
    fault.
    """
    ow["filename"] = f"{ow['outlet']['code']} ops report {ow['week_end']:%d%m}.xlsx"
    ow["file_faults"].append((1, f"File name does not follow {cfg.get('file_prefix', 'OPS')}-<Code>-<YYYYMMDD>.xlsx"))

def f02_missing_file(rng, cfg, ow, items):
    """Plant fault #2: no file at all from this outlet. This is the most common real problem, and it tests that
    missing outlets are listed and chased, not silently left out of the totals.
    """
    ow["skip_file"] = True
    ow["file_faults"].append((2, "Outlet sent no file this week"))

def f03_duplicate(rng, cfg, ow, items):
    """Plant fault #3: the same outlet and week sent twice, like Windows' 'file - Copy.xlsx'. This tests that only
    one file counts and the copy is blocked, so the outlet's sales aren't counted twice.
    """
    ow["duplicate"] = True
    ow["file_faults"].append((3, "Same outlet and week submitted twice (Windows 'Copy' file)"))

def f04_old_template(rng, cfg, ow, items):
    """Plant fault #4: an old template version whose wastage column has a different name. Branches often keep last
    quarter's file, and this tests that the app refuses to guess at renamed columns.
    """
    ow["template_version"] = "v1.4"
    ow["wastage_headers"] = [("Waste Reason" if h == "Reason" else h) for h in ow["wastage_headers"]]
    ow["file_faults"].append((4, "Old template v1.4: column 'Reason' is named 'Waste Reason'"))

def f05_wrong_week_end(rng, cfg, ow, items):
    """Plant fault #5: the Cover's week-ending date is the Saturday, an easy slip. This tests that the file's own
    date has to agree with the week being checked.
    """
    ow["cover_week_end"] = ow["week_end"] - dt.timedelta(days=1)          # a Saturday
    ow["file_faults"].append((5, "Cover week-ending date is a Saturday"))

def f06_missing_sheet(rng, cfg, ow, items):
    """Plant fault #6: a required sheet (Manpower hours) is deleted. This tests that a structurally incomplete file
    is blocked as a whole rather than half-read.
    """
    ow["drop_sheet"] = cfg["sheets"]["manpower"]
    ow["file_faults"].append((6, "'Manpower hours' sheet missing"))

def f07_unknown_item(rng, cfg, ow, items):
    """Plant fault #7: a wastage row with an item code that isn't in the item master, such as a new festive item HQ
    hasn't added. Such a row can't be priced, so it must be held, not counted at zero.
    """
    row = rng.choice(ow["wastage"])
    row.update({"Item code": "IT999", "Item name": "Festive special (new)"})
    row["_faults"].append((7, "Item code IT999 not in item master"))

def f08_bad_quantity(rng, cfg, ow, items):
    """Plant fault #8: a quantity that is text ('2kg'), zero or negative, chosen at random. These are the three
    ways quantities really go wrong when typed by hand.
    """
    row = rng.choice(ow["wastage"])
    bad = rng.choice(["text", "zero", "negative"])
    row["Quantity"] = {"text": f"{row['Quantity']}{row['Unit']}", "zero": 0, "negative": -row["Quantity"]}[bad]
    row["_faults"].append((8, f"Quantity is {bad}: {row['Quantity']!r}"))

def f09_blank_reason(rng, cfg, ow, items):
    """Plant fault #9: a wastage row with no reason. HQ needs the reason to act on wastage, so the row must be
    flagged for the branch to complete.
    """
    row = rng.choice(ow["wastage"])
    row["Reason"] = None
    row["_faults"].append((9, "Wastage reason left blank"))

def f10_date_outside_week(rng, cfg, ow, items):
    """Plant fault #10: a row dated eight days before the week ends, i.e. in the previous week. This tests that
    rows from the wrong week aren't counted twice.
    """
    row = rng.choice(ow["wastage"])
    row["Date"] = ow["week_end"] - dt.timedelta(days=8)
    row["_faults"].append((10, f"Date {row['Date']:%d %b} is outside the reporting week"))

def f11_wastage_spike(rng, cfg, ow, items):
    """A bad week: two extra overproduction entries every day, adding ~3% of sales in wastage.
    Spread over 14 realistic-sized rows rather than one absurd entry; it is a weekly
    aggregate check, so it is recorded at file level."""
    sales = sum(p["net_sales"] for p in ow["pos"])
    by_code = {i["code"]: i for i in items}
    def cost() -> float:                                                    # current weekly wastage cost
        """Current weekly wastage cost of the outlet, counting only rows that can be priced. Used to size the spike
        so it adds a realistic share of sales.
        """
        return sum(r["Quantity"] * by_code[r["Item code"]]["unit_cost"] for r in ow["wastage"]
                   if r["Item code"] in by_code and isinstance(r["Quantity"], (int, float)) and r["Quantity"] > 0)
    pricey = [i for i in items if i["unit_cost"] >= 2]                     # keeps quantities believable
    days = [ow["week_end"] - dt.timedelta(days=d) for d in range(7)]
    target = 0.036 * sales                                                  # safely above the 3% threshold
    reasons = cfg["allowed_values"]["reason"]
    spike_reason = "Overproduction" if "Overproduction" in reasons else reasons[0]   # a valid reason in any setup
    n = 0
    while cost() < target:                                                  # keep adding until the week is bad enough
        item, day = rng.choice(pricey), days[n % 7]
        qty = round_qty(sales * 0.03 / 14 / item["unit_cost"], item["unit"])
        ow["wastage"].append({"Date": day, "Item code": item["code"], "Item name": item["name"],
                              "Category": item["category"], "Quantity": qty, "Unit": item["unit"],
                              "Reason": spike_reason, "Recorded by": rng.choice(FIRST_NAMES), "_faults": [],
                              "_phys": (item["code"], qty)})
        n += 1
    ow["file_faults"].append((11, f"{spike_reason} all week pushes wastage above the threshold share of POS sales"))

def f12_impossible_hours(rng, cfg, ow, items):
    """Plant fault #12: an impossible shift, either 18 hours or -4 hours. Overtime is recalculated so the row is
    otherwise consistent, so the only thing wrong is the hours themselves.
    """
    row = rng.choice([r for r in ow["manpower"] if not r["Absence code"]])
    row["Actual hours"] = rng.choice([18.0, -4.0])
    row["Overtime hours"] = max(0.0, row["Actual hours"] - row["Rostered hours"])
    row["_faults"].append((12, f"Actual hours {row['Actual hours']} is impossible"))

def f13_no_actual_no_code(rng, cfg, ow, items):
    """Plant fault #13: a rostered person with no actual hours and no absence code, which leaves it unclear whether
    they worked. Rows already used by #12 are avoided, because blanking one would erase that planted error while
    the answer key still lists it.
    """
    # not a row #12 already broke: blanking it would erase that error while the key still lists it
    row = rng.choice([r for r in ow["manpower"] if not r["Absence code"] and not r["_faults"]])
    row["Actual hours"], row["Overtime hours"] = None, None
    row["_faults"].append((13, "Rostered staff with no actual hours and no absence code"))

def f14_zero_hours_day(rng, cfg, ow, items):
    """Plant fault #14: a whole day of manpower rows missing (the Wednesday) while the till shows sales. This is a
    file-level fault, because the week's total hours are incomplete.
    """
    day = ow["week_end"] - dt.timedelta(days=4)                              # Wednesday
    ow["manpower"] = [r for r in ow["manpower"] if r["Date"] != day]
    ow["file_faults"].append((14, f"No manpower rows on {day:%a %d %b} although POS shows sales"))

def f15_splh_outlier(rng, cfg, ow, items):
    """Overstaffed week: extra 8-hour casual shifts until total hours are ~2x normal.
    Adding shifts (not stretching existing ones) keeps every row under the 16-hour limit,
    so this fault does not accidentally trigger #12."""
    target = 2.0 * sum(r["Actual hours"] for r in ow["manpower"] if isinstance(r["Actual hours"], (int, float)))
    total = target / 2.0
    days = sorted({r["Date"] for r in ow["manpower"]})
    n = 0
    while total < target and days:
        day = days[n % len(days)]
        ow["manpower"].append({"Date": day, "Employee ID": f"{ow['outlet']['code']}-C{n // len(days) + 1:02d}",
                               "Role": "Service", "Rostered hours": 8.0, "Actual hours": 8.0,
                               "Overtime hours": 0.0, "Absence code": None, "_faults": []})
        total += 8.0
        n += 1
    ow["file_faults"].append((15, "Overstaffed: extra casual shifts push sales per labour hour far below chain norm"))

FAULTS = {1: f01_bad_filename, 2: f02_missing_file, 3: f03_duplicate, 4: f04_old_template,
          5: f05_wrong_week_end, 6: f06_missing_sheet, 7: f07_unknown_item, 8: f08_bad_quantity,
          9: f09_blank_reason, 10: f10_date_outside_week, 11: f11_wastage_spike, 12: f12_impossible_hours,
          13: f13_no_actual_no_code, 14: f14_zero_hours_day, 15: f15_splh_outlier}


# ---------------------------------------------------------------------------
# 4. Writers
# ---------------------------------------------------------------------------
def write_table(ws, headers: list[str], rows: list[dict], keys: list[str] | None = None) -> None:
    """Header row + data rows; `keys` maps columns to dict keys when headers were renamed (fault #4).

    Why `keys`: an old-template file (#4) has renamed headers, but its rows are the same records. Mapping the
    column to its key writes the old header over the correct data, exactly as a real old template would look.
    """
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill = HEADER_FONT, HEADER_FILL
    for r in rows:
        ws.append([r.get(k) for k in (keys or headers)])
    for col in ws.columns:                                   # rough auto-width
        ws.column_dimensions[col[0].column_letter].width = max(12, len(str(col[0].value)) + 4)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, dt.date):
                c.number_format = "dd/mm/yyyy"


def write_outlet_workbook(path: Path, ow: dict, cfg: dict) -> list[dict]:
    """Write one outlet workbook; return answer-key rows with resolved Excel row numbers.

    Why row numbers are resolved here: faults tag their rows before writing, and only at write time is each
    row's Excel position known. The answer key therefore points at the exact cell a marker or the app should
    flag.
    """
    wb = Workbook()
    cover = wb.active
    cover.title = cfg["sheets"]["cover"]
    cover["A1"] = f"{cfg['company']} - Outlet Weekly Operations Report"
    cover["A1"].font = Font(bold=True, size=14)
    o = ow["outlet"]
    values = [o["code"], o["name"], o["area"], ow["cover_week_end"], o["manager"],
              ow["template_version"], ow.get("submitted_on") or ow["week_end"] + dt.timedelta(days=1)]
    for i, (label, val) in enumerate(zip(cfg["cover_labels"], values), start=3):
        cover.cell(row=i, column=1, value=label).font = HEADER_FONT
        c = cover.cell(row=i, column=2, value=val)
        if isinstance(val, dt.datetime):
            c.number_format = "dd/mm/yyyy hh:mm"
        elif isinstance(val, dt.date):
            c.number_format = "dd/mm/yyyy"
    cover.column_dimensions["A"].width, cover.column_dimensions["B"].width = 20, 28

    key_rows = []
    tables = [("wastage", ow["wastage"], ow["wastage_headers"], cfg["wastage_columns"]),
              ("manpower", ow["manpower"], cfg["manpower_columns"], None)]
    if ow.get("stock"):                                     # Tier 2: recipe-based stock take
        tables.append(("stock_take", ow["stock"], cfg["stock_take_columns"], None))
    if ow.get("incidents") is not None:                     # Tier 3: incidents (already sorted)
        tables.append(("incidents", ow["incidents"], cfg["incident_columns"], None))
    for sheet_key, rows, headers, keys in tables:
        name = cfg["sheets"][sheet_key]
        if name == ow["drop_sheet"]:
            continue
        if sheet_key in ("wastage", "manpower"):
            rows.sort(key=lambda r: (r["Date"], str(r.get("Item code") or r.get("Employee ID"))))
        write_table(wb.create_sheet(name), headers, rows, keys)
        for excel_row, r in enumerate(rows, start=2):
            for err, detail in r["_faults"]:
                key_rows.append({"sheet": name, "row": excel_row, "error": err, "detail": detail})
    wb.save(path)
    return key_rows


def write_simple_xlsx(path: Path, sheets: dict[str, tuple[list[str], list[list]]]) -> None:
    """Write {sheet name: (headers, rows)} to one workbook.

    Why a separate writer: masters, POS exports and answer keys are plain tables, so they need none of the
    outlet template's formatting.
    """
    wb = Workbook()
    wb.remove(wb.active)
    for name, (headers, rows) in sheets.items():
        ws = wb.create_sheet(name)
        write_table(ws, headers, [dict(zip(headers, r)) for r in rows])
    wb.save(path)


# ---------------------------------------------------------------------------
# 5. Correct KPIs for the answer key (computed from what was actually written)
# ---------------------------------------------------------------------------
def kpis(ow: dict, items_by_code: dict, cfg: dict) -> dict:
    """Correct KPIs under the 23 Nov severity rule: rows Held for review are kept but not counted.
    Wastage held: unknown item (#7), bad quantity (#8), date outside the week (#10).
    Manpower held: impossible hours (#12), no hours and no absence code (#13)."""
    sales = round(sum(p["net_sales"] for p in ow["pos"]), 2)
    week = {ow["week_end"] - dt.timedelta(days=d) for d in range(7)}
    max_h = cfg["thresholds"]["max_daily_hours"]

    counted, w_held = 0.0, 0
    for r in ow["wastage"]:
        item, qty = items_by_code.get(r["Item code"]), r["Quantity"]
        if item is None or not isinstance(qty, (int, float)) or qty <= 0 or r["Date"] not in week:
            w_held += 1
            continue
        counted += qty * item["unit_cost"]

    hours, m_held = 0.0, 0
    for r in ow["manpower"]:
        h = r["Actual hours"]
        no_show = h is None or (h == 0 and (r["Rostered hours"] or 0) > 0)       # same rule as the validator
        if (no_show and not r["Absence code"]) or (isinstance(h, (int, float)) and not 0 <= h <= max_h):
            m_held += 1
            continue
        hours += h or 0.0

    s_held = sum(1 for r in ow.get("stock") or [] if any(e in (16, 17, 18) for e, _ in r["_faults"]))
    sev = [cfg["severity"][e] for e, _ in ow["file_faults"]]
    limit = cfg["thresholds"]["held_rows_escalate_pct"]
    escalate = (100 * w_held / max(1, len(ow["wastage"])) > limit or
                100 * m_held / max(1, len(ow["manpower"])) > limit or
                100 * s_held / max(1, len(ow.get("stock") or [1])) > limit)
    if "Blocking" in sev or escalate:
        status = "Blocking"
    elif w_held or m_held or s_held or "Held for review" in sev:      # e.g. #14 missing day -> manpower provisional
        status = "Provisional"
    else:
        status = "OK"
    return {"sales": sales, "wastage": round(counted, 2), "held": w_held + m_held + s_held,
            "wastage_pct": round(100 * counted / sales, 2), "hours": round(hours, 1),
            "splh": round(sales / hours, 2) if hours else None, "status": status}


# ---------------------------------------------------------------------------
# 6. Orchestration
# ---------------------------------------------------------------------------
def submission_time(cfg: dict, code: str, week_end: dt.date, seed: int) -> dt.datetime:
    """Most branches send in the morning before the deadline; a share (generator.late_share) send late, from
    half an hour to a day and a half after it. A separate random stream per outlet-week, so this never shifts
    any other generated value."""
    import validate
    full = {**validate.DEFAULTS["submission"], **(cfg.get("submission") or {})}
    due = validate.deadline({"submission": full}, week_end)
    # Seeded from a hash: Random("similar strings") gives correlated first draws (its seed keeps the raw text)
    r = random.Random(int(hashlib.sha256(f"{seed}|{code}|{week_end}".encode()).hexdigest(), 16))
    if r.random() < cfg["generator"].get("late_share", 0.12):
        late = r.choice([r.uniform(0.5, 6), r.uniform(0.5, 6), r.uniform(18, 36)])
        t = due + dt.timedelta(hours=late)
    else:
        t = due - dt.timedelta(hours=r.uniform(0.25, 5))
    return t.replace(second=0, microsecond=0)


def last_sunday(today: dt.date) -> dt.date:
    """The most recent Sunday before today, never today itself: weeks end on Sunday, and a week still in progress
    isn't ready to report.
    """
    return today - dt.timedelta(days=(today.weekday() + 1) % 7 or 7)


SETUPS_DIR = HERE / "setups"


def setups() -> dict[str, str]:
    """Ready-made setups: {name: company} for every setups/<name>.yaml (the cafe is the main config.yaml).

    Why read from files: adding a chain is a new YAML file in setups/, with no code change, which shows the app
    isn't built around one company.
    """
    out = {}
    for p in sorted(SETUPS_DIR.glob("*.yaml")):
        out[p.stem] = (yaml.safe_load(p.read_text(encoding="utf-8")) or {}).get("company", p.stem)
    return out


def run(mode: str, out: Path, weeks: int, fault_rate: float, seed: int, week_end: dt.date,
        plan_override: dict | None = None, answer_key: bool = True, setup: str | None = None) -> None:
    """plan_override (tests only): {(outlet code, week end): [error #s]} plants exactly those faults and
    nothing else, so the pair and boundary tests are fixed in advance rather than left to a random seed.
    answer_key: write _facilitator_only/answer_key.xlsx (every planted error and the correct KPIs). The tests
    and the timing-test kit need it; someone who just wants data to try the app doesn't, so the app turns it off."""
    cfg_file = SETUPS_DIR / f"{setup}.yaml" if setup else HERE / "config.yaml"
    cfg = yaml.safe_load(cfg_file.read_text(encoding="utf-8"))
    cfg["severity"] = {int(k): v for k, v in cfg["severity"].items()}
    rng = random.Random(seed)
    items = build_item_master(rng, cfg)
    items_by_code = {i["code"]: i for i in items}
    outlets = build_outlets(rng, cfg)
    out.mkdir(parents=True, exist_ok=True)
    if setup:                                    # the folder carries its own rules, so the app and the
        shutil.copyfile(cfg_file, out / "config.yaml")   # validator use them for this data automatically
    outlet_dir = out / "outlet_files"
    outlet_dir.mkdir(exist_ok=True)
    key_dir = out / "_facilitator_only"
    if answer_key:
        key_dir.mkdir(exist_ok=True)

    # Kit: fixed outlets and faults (6 errors over 4 files, 1 clean file)
    kit_plan = {"KC03": [4], "KC11": [14], "KC18": [7, 9], "KC22": [8, 11], "KC27": []}
    week_ends = [week_end] if mode == "kit" else [week_end - dt.timedelta(weeks=w) for w in range(weeks)][::-1]

    # Tier 2 (full mode only) runs on its own random stream so Tier 1 data never changes.
    use_tier2 = mode == "full" and "stock_take" in cfg["sheets"]        # a setup without a stock take: Tier 1
    if use_tier2:
        rng2 = random.Random(seed * 7919 + 2)
        tier2.check_menu(items_by_code)
        mixes = {o["code"]: tier2.outlet_mix(rng2) for o in outlets}
        state = {o["code"]: {"rep": {}, "phys": {}} for o in outlets}
        prev_ok = {o["code"]: False for o in outlets}
        rng3 = random.Random(seed * 7919 + 3)                # Tier 3 incidents: its own stream too
    # Outlet trajectories (full mode): a lasting level plus a weekly direction, on their own random stream so
    # nothing else in the data changes. Anchored so the multiplier moves smoothly across the weeks.
    paths = {}
    if mode == "full":
        rng4 = random.Random(seed * 7919 + 4)
        for o in outlets:
            level = rng4.uniform(0.85, 1.2)                                   # this outlet's usual wastage level
            w_trend = rng4.choices([-0.05, 0.0, 0.04], weights=[35, 40, 25])[0]  # improving / steady / worsening
            s_trend = rng4.choices([0.015, 0.0, -0.015], weights=[30, 50, 20])[0]
            paths[o["code"]] = (level, w_trend, s_trend)

    def drift_for(code: str, i: int) -> dict | None:
        """This outlet's slow drift for week i of the run, centred on the middle week so the oldest and newest
        weeks differ the most. Some outlets improve, some hold steady and some worsen, which gives the 8-week
        trend charts and the suggested targets something real to show. None for an outlet with no drift path.
        """
        if code not in paths:
            return None
        level, w, sp = paths[code]
        k = i - (len(week_ends) - 1) / 2                                     # centred on the middle week
        return {"waste": level * (1 + w) ** k, "splh": (1 + sp) ** k}

    pos_rows, pos_item_rows, error_rows, kpi_rows, files_written = [], [], [], [], 0
    for wi, we in enumerate(week_ends):
        for outlet in outlets:
            ow = simulate_week(rng, cfg, outlet, items, we, drift_for(outlet["code"], wi))
            if mode == "full":                               # when the branch sent it (own stream: Tier 1 unchanged)
                ow["submitted_on"] = submission_time(cfg, outlet["code"], we, seed)
            pos_rows += [[p["outlet"], p["date"], p["net_sales"], p["transactions"]] for p in ow["pos"]]
            if use_tier2:
                item_rows, theo = tier2.simulate_items(rng2, ow, mixes[outlet["code"]], items_by_code)
                pos_item_rows += item_rows
                ow["incidents"] = tier3.simulate_incidents(rng3, ow, cfg)
            if mode == "kit":
                if outlet["code"] not in kit_plan:
                    continue                                  # POS covers all 40; files only for 5
                plan = kit_plan[outlet["code"]]
            elif plan_override is not None:
                plan = list(plan_override.get((outlet["code"], we), []))
            else:
                plan = []
                if rng.random() < 0.02:
                    plan = [2]
                elif rng.random() < fault_rate:
                    pool = [e for e in FAULTS if e != 2] + \
                        (tier2.TIER2_FAULTS + tier3.TIER3_FAULTS if use_tier2 else [])
                    plan = rng.sample(pool, k=rng.choice([1, 1, 2]))
            # #14 deletes a whole day of manpower rows, so it runs first: a row fault planted earlier
            # could land on that day and be deleted while the answer key still listed it.
            for err in sorted(plan, key=lambda e: (e != 14, e)):
                if err in FAULTS:
                    FAULTS[err](rng, cfg, ow, items)
            if use_tier2:
                plan2 = [e for e in plan if e in tier2.TIER2_FAULTS]
                tier2.stock_take(rng2, ow, items, theo, state[outlet["code"]], plan2, prev_ok[outlet["code"]], cfg)
                if 24 in plan2:
                    tier2.plant_unknown_menu_item(rng2, ow, pos_item_rows)
                tier3.plant(rng3, ow, [e for e in plan if e in tier3.TIER3_FAULTS])

            row_faults = []
            if not ow["skip_file"]:
                row_faults = write_outlet_workbook(outlet_dir / ow["filename"], ow, cfg)
                files_written += 1
                if ow["duplicate"]:
                    write_outlet_workbook(outlet_dir / ow["filename"].replace(".xlsx", " - Copy.xlsx"), ow, cfg)
                    files_written += 1
            for err, detail in ow["file_faults"]:
                error_rows.append([ow["filename"], outlet["code"], f"{we:%d/%m/%Y}", "(file)", "", err,
                                   cfg["severity"][err], detail])
            for f in row_faults:
                error_rows.append([ow["filename"], outlet["code"], f"{we:%d/%m/%Y}", f["sheet"], f["row"],
                                   f["error"], cfg["severity"][f["error"]], f["detail"]])
            if use_tier2:                                  # next week's #16 check needs a findable file
                prev_ok[outlet["code"]] = not ow["skip_file"] and 1 not in [e for e, _ in ow["file_faults"]]
            k = kpis(ow, items_by_code, cfg)
            row = [outlet["code"], f"{we:%d/%m/%Y}", k["sales"], k["wastage"], k["held"],
                   k["wastage_pct"], k["hours"], k["splh"], k["status"]]
            if use_tier2:
                week = {we - dt.timedelta(days=d) for d in range(7)}
                s2 = tier2.stock_kpis(ow, items_by_code, theo, k["sales"], week, cfg)
                row += [s2["theo_fc"], s2["actual_fc"], s2["variance"], s2["variance_pct"]]
                i3 = tier3.incident_kpis(ow)
                row += [i3["incidents"], i3["open"], i3["escalations"]]
            kpi_rows.append(row)

        if mode == "full":                                   # error #22: POS has an outlet not in the master
            stray = f"{cfg['generator'].get('code_prefix', 'KC')}{len(outlets) + 1:02d}"
            pos_rows += [[stray, we - dt.timedelta(days=6 - i), round(rng.uniform(2000, 4000), 2), 250] for i in range(7)]
            error_rows.append(["(POS export)", stray, f"{we:%d/%m/%Y}", "POS", "", 22, cfg["severity"][22],
                               f"POS export contains outlet {stray}, which is not in the outlet master"])

    # Shared inputs HQ already holds
    if mode == "full":                                  # manager contacts for the email drafts
        domain = cfg["generator"].get("email_domain", "example.com")
        write_simple_xlsx(out / "outlet_master.xlsx", {"Outlets": (
            ["Outlet code", "Outlet name", "Area", "Manager", "Manager email"],
            [[o["code"], o["name"], o["area"], o["manager"], f"{o['code'].lower()}.manager@{domain}"]
             for o in outlets])})
    else:                                               # the timing-test kit stays exactly as issued
        write_simple_xlsx(out / "outlet_master.xlsx", {"Outlets": (
            ["Outlet code", "Outlet name", "Area"], [[o["code"], o["name"], o["area"]] for o in outlets])})
    write_simple_xlsx(out / "item_master.xlsx", {"Items": (
        ["Item code", "Item name", "Category", "Unit", "Unit cost (S$)"],
        [[i["code"], i["name"], i["category"], i["unit"], i["unit_cost"]] for i in items])})
    write_simple_xlsx(out / f"POS_export_{week_end:%Y%m%d}.xlsx", {"Sales": (
        ["Outlet code", "Date", "Net sales (S$)", "Transactions"], pos_rows)})
    kpi_head = ["Outlet", "Week ending", "Net sales (S$)", "Wastage cost counted (S$)", "Held rows",
                "Wastage % of sales", "Actual hours", "Sales per labour hour (S$)", "Expected status"]
    if use_tier2:
        kpi_head += ["Theoretical food cost %", "Actual food cost %", "Unexplained variance (S$)",
                     "Unexplained % of sales", "Incidents", "Open incidents", "Escalations"]
        menu, rec = tier2.recipe_rows()
        write_simple_xlsx(out / "recipes.xlsx", {
            "Menu": (["Menu code", "Menu item", "Category", "Price (S$)"], menu),
            "Recipes": (["Menu code", "Menu item", "Item code", "Quantity", "Unit"], rec),
            "Sources": (["Reference", "URL"], tier2.SOURCES)})
        write_simple_xlsx(out / f"POS_items_{week_end:%Y%m%d}.xlsx", {"Product mix": (
            ["Outlet code", "Date", "Menu code", "Menu item", "Quantity sold", "Revenue (S$)"], pos_item_rows)})
    if answer_key:
        write_simple_xlsx(key_dir / "answer_key.xlsx", {
            "Planted errors": (["File", "Outlet", "Week ending", "Sheet", "Excel row", "Error #", "Severity",
                                "Detail"], error_rows),
            "Correct KPIs": (kpi_head, kpi_rows)})

    if mode == "kit":
        write_kit_sheets(out)
    print(f"{mode}: {files_written} outlet files, {len(error_rows)} planted errors, "
          f"{len(pos_rows)} POS rows -> {out}")


def write_kit_sheets(out: Path) -> None:
    """Blank master consolidation sheet and the timing log for testers.

    Why: the timing test compares the app with a person doing the same job by hand, so testers need the blank
    sheet they would consolidate into and a log to record their times.
    """
    write_simple_xlsx(out / "master_consolidation_BLANK.xlsx", {
        "Wastage": (["Outlet code", "Date", "Item code", "Item name", "Category", "Quantity", "Unit",
                     "Unit cost (S$)", "Wastage cost (S$)", "Reason"], []),
        "Manpower": (["Outlet code", "Date", "Employee ID", "Role", "Rostered hours", "Actual hours",
                      "Overtime hours", "Absence code"], []),
        "Summary": (["Outlet code", "Net sales (S$)", "Wastage cost (S$)", "Wastage % of sales",
                     "Actual hours", "Sales per labour hour (S$)"], []),
        "Problems found": (["Outlet code", "Sheet", "Row", "Problem"], [])})
    steps = [
        ["1", "Open one outlet file from outlet_files and check it. Write every problem in 'Problems found'."],
        ["2", "Copy its wastage and manpower rows into the master sheet."],
        ["3", "Price the wastage using item_master.xlsx."],
        ["4", "Using the POS export, work out wastage % of sales and sales per labour hour for the week."],
        ["5", "Stop the clock and log the minutes. Repeat for all 5 files."],
        ["Rules", "Plain Excel only: no macros, Power Query or Python. Do not open _facilitator_only."],
    ]
    log = [["", f"OPS-{c}-...", "", "", "", "", "", ""] for c in ["KC03", "KC11", "KC18", "KC22", "KC27"]]
    write_simple_xlsx(out / "timing_log.xlsx", {
        "Instructions": (["Step", "What to do"], steps),
        "Log": (["Tester", "File", "Start", "End", "Minutes", "Problems found (count)", "Wastage %",
                 "Sales per labour hour"], log)})


def main() -> None:
    """Command line for the generator. 'kit' mode writes the small set of files used in the manual timing test.
    'full' mode writes many weeks for all outlets with faults planted at the chosen rate. A fixed seed makes
    every data set reproducible, so a result can always be re-created and checked. The answer key is written
    unless --no-answer-key is given.
    """
    ap = argparse.ArgumentParser(description="Kopi & Co sample-data generator (Tier 1; full mode adds Tier 2 stock take and Tier 3 incidents)")
    ap.add_argument("--mode", choices=["kit", "full"], default="kit")
    ap.add_argument("--out", type=Path, default=Path("timing_test_kit"))
    ap.add_argument("--weeks", type=int, default=8, help="full mode: number of weeks")
    ap.add_argument("--fault-rate", type=float, default=0.15, help="full mode: share of files with faults")
    ap.add_argument("--seed", type=int, default=6821)
    ap.add_argument("--setup", default=None,
                    help="ready-made setup in setups/ (e.g. minimart); default: the cafe in config.yaml")
    ap.add_argument("--no-answer-key", action="store_true",
                    help="don't write _facilitator_only/answer_key.xlsx (just data to try the app)")
    ap.add_argument("--week-end", type=dt.date.fromisoformat, default=None,
                    help="Sunday that ends the (latest) week, YYYY-MM-DD; default: last Sunday")
    a = ap.parse_args()
    we = a.week_end or last_sunday(dt.date.today())
    if we.weekday() != 6:
        ap.error("--week-end must be a Sunday")
    run(a.mode, a.out, a.weeks, a.fault_rate, a.seed, we, answer_key=not a.no_answer_key, setup=a.setup)


if __name__ == "__main__":
    main()
