"""
tier2.py - menu, recipes, item-level POS and the recipe-based stock take (Tier 2).

The idea (actual vs theoretical usage):
    theoretical usage = recipe quantity x items sold (from the POS product-mix export)
    actual usage      = opening stock + received - closing count
    unexplained       = actual - theoretical - logged wastage
A large unexplained gap points to waste nobody logged, over-portioning or theft.

Everything here uses its OWN random generator (rng2), so switching Tier 2 on never
changes a single Tier 1 value: the timing-test kit stays byte-for-byte the same.

Portion and price references (fictional cafe, realistic numbers):
  * Double espresso ~18 g coffee - Voltage Restaurant Supply, "The Beginner's Guide to Espresso Drinks"
  * Latte ~ double shot + ~8 oz (~240 ml) milk; flat white smaller, ~150 ml drink; cappuccino ~200 ml drink
    - cafebarista.ca "How to order coffee like a pro"; Extract Coffee "Barista drinks at home"
  * Singapore cafe prices: latte / flat white / cappuccino / mocha S$6.50, Americano S$5,
    butter croissant S$4, cheese & ham croissant S$6, quiche S$9.50 - Origin + Bloom (Marina Bay Sands) menu;
    Starbucks SG latte S$7.10, croissant S$4.10 - themoneybees.co (June 2026)
"""

from __future__ import annotations

import datetime as dt
import math
import random

# (menu code, name, category, price S$, [(item code, qty, recipe unit), ...])
MENU = [
    ("M01", "Long black", "Coffee", 5.00, [("IT033", 18, "g")]),
    ("M02", "Latte", "Coffee", 6.50, [("IT033", 18, "g"), ("IT019", 220, "ml")]),
    ("M03", "Flat white", "Coffee", 6.50, [("IT033", 18, "g"), ("IT019", 110, "ml")]),
    ("M04", "Cappuccino", "Coffee", 6.50, [("IT033", 18, "g"), ("IT019", 150, "ml")]),
    ("M05", "Mocha", "Coffee", 7.00, [("IT033", 18, "g"), ("IT019", 180, "ml"), ("IT036", 20, "g"),
                                      ("IT021", 20, "ml")]),
    ("M06", "Oat latte", "Coffee", 7.50, [("IT033", 18, "g"), ("IT020", 220, "ml")]),
    ("M07", "Vanilla latte", "Coffee", 7.50, [("IT033", 18, "g"), ("IT019", 200, "ml"), ("IT038", 15, "ml")]),
    ("M08", "Matcha latte", "Other drinks", 7.50, [("IT037", 4, "g"), ("IT019", 220, "ml")]),
    ("M09", "English breakfast tea", "Other drinks", 5.00, [("IT034", 3, "g"), ("IT015", 0.25, "pcs")]),
    ("M10", "Cold brew", "Coffee", 6.50, [("IT040", 120, "ml")]),
    ("M11", "Orange juice", "Other drinks", 6.00, [("IT035", 300, "ml")]),
    ("M12", "Bottled water", "Other drinks", 2.50, [("IT039", 1, "pcs")]),
    ("M13", "Butter croissant", "Bakery", 4.00, [("IT027", 1, "pcs"), ("IT023", 10, "g")]),
    ("M14", "Ham & cheese croissant", "Bakery", 6.00, [("IT027", 1, "pcs"), ("IT007", 40, "g"), ("IT022", 20, "g")]),
    ("M15", "Muffin", "Bakery", 4.50, [("IT028", 1, "pcs")]),
    ("M16", "Banana bread", "Bakery", 4.50, [("IT031", 1, "pcs"), ("IT023", 10, "g")]),
    ("M17", "Cake slice", "Bakery", 7.50, [("IT032", 1, "pcs")]),
    ("M18", "Brownie", "Bakery", 5.00, [("IT030", 1, "pcs")]),
    ("M19", "Chicken sandwich", "Food", 11.90, [("IT041", 1, "pcs")]),
    ("M20", "Tuna wrap", "Food", 10.90, [("IT042", 1, "pcs")]),
    ("M21", "Caesar salad", "Food", 12.90, [("IT043", 1, "pcs")]),
    ("M22", "Quiche", "Food", 9.50, [("IT047", 1, "pcs"), ("IT009", 20, "g")]),
    ("M23", "Avocado egg toast", "Food", 14.90, [("IT026", 0.125, "pcs"), ("IT011", 0.5, "pcs"),
                                                 ("IT006", 2, "pcs"), ("IT014", 30, "g")]),
    ("M24", "Big breakfast", "Food", 18.90, [("IT006", 2, "pcs"), ("IT005", 60, "g"), ("IT013", 60, "g"),
                                             ("IT010", 80, "g"), ("IT026", 0.125, "pcs"), ("IT018", 100, "g"),
                                             ("IT023", 10, "g")]),
    ("M25", "Smoked salmon bagel", "Food", 13.90, [("IT029", 1, "pcs"), ("IT004", 50, "g"), ("IT025", 30, "g")]),
    ("M26", "Overnight oats", "Food", 7.50, [("IT046", 1, "pcs")]),
    ("M27", "Fruit cup", "Food", 5.50, [("IT048", 1, "pcs")]),
    ("M28", "Soup & sourdough", "Food", 8.90, [("IT045", 300, "ml"), ("IT026", 0.0625, "pcs")]),
    ("M29", "Chicken rice bowl", "Food", 14.90, [("IT001", 150, "g"), ("IT014", 40, "g"), ("IT012", 30, "g"),
                                                 ("IT009", 30, "g")]),
    ("M30", "Pasta salad", "Food", 10.90, [("IT044", 1, "pcs")]),
    ("M31", "Yoghurt bowl", "Food", 8.90, [("IT024", 150, "g"), ("IT017", 50, "g"), ("IT016", 60, "g")]),
    ("M32", "Beef ragu toast", "Food", 15.90, [("IT003", 120, "g"), ("IT012", 30, "g"), ("IT010", 60, "g"),
                                               ("IT026", 0.125, "pcs")]),
    ("M33", "Grilled chicken salad", "Food", 14.90, [("IT002", 140, "g"), ("IT009", 60, "g"), ("IT010", 50, "g"),
                                                     ("IT011", 0.5, "pcs")]),
    ("M34", "Tuna melt", "Food", 12.90, [("IT008", 1, "pcs"), ("IT022", 30, "g"), ("IT026", 0.125, "pcs")]),
]
CATEGORY_SHARE = {"Coffee": 0.44, "Other drinks": 0.10, "Bakery": 0.16, "Food": 0.30}   # of daily revenue
UNIT_FACTOR = {("g", "kg"): 0.001, ("ml", "L"): 0.001, ("pcs", "pcs"): 1.0}
SOURCES = [
    ["Double espresso dose ~18 g", "https://www.voltagerestaurantsupply.com/blogs/news/guide-espresso-drinks"],
    ["Latte ~ double shot + ~8 oz milk", "https://cafebarista.ca/en/blogs/coffee/how-to-order-coffe-like-a-pro"],
    ["Flat white ~150 ml, cappuccino ~200 ml", "https://extractcoffee.co.uk/barista-drinks-at-home/"],
    ["Singapore cafe prices (latte S$6.50, croissant S$4, quiche S$9.50)",
     "https://www.marinabaysands.com/content/dam/marinabaysands/restaurants-listing/origin-and-bloom/menus/Origin-Bloom-T2-Menu.pdf"],
    ["Starbucks Singapore prices, June 2026", "https://themoneybees.co/blog/starbucks-singapore-menu-prices"],
]
TIER2_FAULTS = [16, 17, 18, 19, 23, 24]


def check_menu(items_by_code: dict) -> None:
    """Fail fast if a recipe points at an unknown item or uses a unit that can't convert.

    Why: a wrong recipe would make every outlet's stock look wrong. Failing at generation time catches it before
    any data is written.
    """
    for code, name, _, _, recipe in MENU:
        for item, _, unit in recipe:
            assert item in items_by_code, f"{code} {name}: unknown item {item}"
            assert (unit, items_by_code[item]["unit"]) in UNIT_FACTOR, f"{code}: {unit} vs {items_by_code[item]['unit']}"


def recipe_rows() -> tuple[list[list], list[list]]:
    """The menu and recipe tables for recipes.xlsx, flattened from MENU: one row per menu item, and one row per
    ingredient of each item. Keeping MENU as the single source means the stock-take check and the generated
    data can never disagree about a recipe.
    """
    menu = [[c, n, cat, p] for c, n, cat, p, _ in MENU]
    rec = [[c, n, item, q, u] for c, n, _, _, r in MENU for item, q, u in r]
    return menu, rec


def outlet_mix(rng2: random.Random) -> dict[str, float]:
    """Revenue share per menu item for one outlet: category share split unevenly across its items.

    Why uneven: each outlet sells a different mix, so the theoretical usage differs between outlets the way it
    does in real cafés.
    """
    mix = {}
    for cat, share in CATEGORY_SHARE.items():
        codes = [m[0] for m in MENU if m[2] == cat]
        w = {c: rng2.uniform(0.5, 1.5) for c in codes}
        for c in codes:
            mix[c] = share * w[c] / sum(w.values())
    return mix


def simulate_items(rng2, ow: dict, mix: dict, items_by_code: dict) -> tuple[list[list], dict[str, float]]:
    """POS product mix for the week (quantities that add up to roughly the day's net sales) and the
    theoretical usage per stock item that those sales imply."""
    price = {m[0]: m[3] for m in MENU}
    recipe = {m[0]: m[4] for m in MENU}
    rows, theo = [], {}
    for p in ow["pos"]:
        for code, share in mix.items():
            qty = max(0, round(p["net_sales"] * share * rng2.uniform(0.85, 1.15) / price[code]))
            if not qty:
                continue
            name = next(m[1] for m in MENU if m[0] == code)
            rows.append([p["outlet"], p["date"], code, name, qty, round(qty * price[code], 2)])
            for item, q, unit in recipe[code]:
                theo[item] = theo.get(item, 0.0) + qty * q * UNIT_FACTOR[(unit, items_by_code[item]["unit"])]
    return rows, theo


def _round_count(x: float, unit: str):
    """Round a counted quantity the way staff would record it: whole pieces for 'pcs', two decimals for kg and L.
    Never negative, because a physical count can't be below zero (a negative value is planted deliberately
    elsewhere).
    """
    return max(0, round(x)) if unit == "pcs" else max(0.0, round(x, 2))


def stock_take(rng2, ow: dict, items: list[dict], theo: dict, state: dict, plan2: list[int],
               prev_ok: bool, cfg: dict) -> None:
    """Build the outlet's Stock take sheet (ow['stock']) from physical stock movement, then plant
    Tier 2 report faults. state = {'rep': {...}, 'phys': {...}} carries closing counts between weeks."""
    by_code = {i["code"]: i for i in items}
    sales = sum(p["net_sales"] for p in ow["pos"])
    waste = {}
    for r in ow["wastage"]:                          # physical waste, before any data-entry fault
        code, qty = r["_phys"]
        waste[code] = waste.get(code, 0.0) + qty

    # Hidden (unlogged) loss: normally 0.3-1.2% of sales; error #23 makes it ~3.5% more.
    hidden_cost = sales * rng2.uniform(0.003, 0.012) + (0.035 * sales if 23 in plan2 else 0.0)
    pricey = [i for i in items if i["unit_cost"] >= 2]
    targets = rng2.sample(pricey, 6)
    hidden = {i["code"]: hidden_cost / len(targets) / i["unit_cost"] for i in targets}

    rows = []
    for it in items:
        c, unit = it["code"], it["unit"]
        used = theo.get(c, 0.0) + waste.get(c, 0.0) + hidden.get(c, 0.0)
        base = 2 if unit == "pcs" else 0.5
        par = max(base, 0.6 * used)
        opening = state["phys"].get(c, _round_count(par, unit))
        opening_rep = state["rep"].get(c)
        if opening_rep is None:                       # first week, or last week's count was left blank
            opening_rep = opening
        need = par - (opening - used)
        if need <= 0:
            received = 0
        else:
            received = math.ceil(need) if unit == "pcs" else math.ceil(need * 10) / 10
        closing = _round_count(opening + received - used, unit)
        rows.append({"Item code": c, "Item name": it["name"], "Unit": unit, "Opening qty": opening_rep,
                     "Received qty": received, "Closing counted qty": closing, "_faults": [],
                     "_phys_closing": closing, "_prev_suspect": c in state.get("suspect", set())})

    # ---- Tier 2 report faults (the physical stock is unchanged) ----
    if 19 in plan2:                                   # the week's delivery notes were keyed in twice
        for r in rows:
            r["Received qty"] = round(r["Received qty"] * 2, 2)
        ow["file_faults"].append((19, "Deliveries keyed in twice: actual food cost % far above the normal band"))
        ow["file_faults"].append((23, "Unexplained variance caused by the double-counted deliveries"))
    cheap = [r for r in rows if by_code[r["Item code"]]["unit_cost"] < 10]
    picks = rng2.sample(cheap, 3)
    counted = [r for r in cheap if state["rep"].get(r["Item code"]) is not None and r not in picks[1:]]
    if 16 in plan2 and prev_ok and counted:          # needs an item counted last week
        r = rng2.choice(counted)
        r["Opening qty"] = round(r["Opening qty"] + (2 if r["Unit"] == "pcs" else 1.0), 2)
        r["_faults"].append((16, f"Opening {r['Opening qty']} does not match last week's closing count"))
    if 17 in plan2:
        r = picks[1]
        r["Closing counted qty"] = round(r["Opening qty"] + r["Received qty"] + (2 if r["Unit"] == "pcs" else 1.0), 2)
        r["_faults"].append((17, "Closing count is more than opening + received"))
    if 18 in plan2:
        r = picks[2]
        r["Closing counted qty"] = None
        r["_faults"].append((18, f"{r['Item name']} not counted"))
    if 23 in plan2:
        ow["file_faults"].append((23, "Unlogged loss ~3.5% of sales: actual usage far above recipes + logged wastage"))

    ow["stock"] = rows
    state["suspect"] = {r["Item code"] for r in rows if any(e == 17 for e, _ in r["_faults"])}
    for r in rows:                                    # carry forward what the outlet reported
        state["phys"][r["Item code"]] = r["_phys_closing"]
        rep = r["Closing counted qty"]
        state["rep"][r["Item code"]] = rep if isinstance(rep, (int, float)) else None


def plant_unknown_menu_item(rng2, ow: dict, pos_item_rows: list[list]) -> None:
    """Error #24: the POS sold a menu item that has no recipe (a festive special nobody set up).

    Why: tests that a sale without a recipe is held (#24) rather than silently ignored in the stock maths.
    """
    day = rng2.choice(ow["pos"])["date"]
    qty = rng2.randint(8, 25)
    pos_item_rows.append([ow["outlet"]["code"], day, "M99", "Festive special", qty, round(qty * 8.9, 2)])
    ow["file_faults"].append((24, "POS sold menu item M99 'Festive special', which has no recipe"))


def stock_kpis(ow: dict, items_by_code: dict, theo: dict, sales: float, week: set, cfg: dict) -> dict:
    """Correct Tier 2 KPIs, computed from what was REPORTED, with held rows excluded (same rule as validator).

    Why from what was reported: the answer key must match what a correct validator would compute from the file,
    not what was simulated, otherwise planted faults would look like app errors.
    """
    held_codes, held = set(), 0
    for r in ow["stock"]:
        if any(e in (16, 17, 18) for e, _ in r["_faults"]):
            held += 1
            held_codes.add(r["Item code"])
    waste = {}
    for r in ow["wastage"]:
        item, qty = items_by_code.get(r["Item code"]), r["Quantity"]
        if item is None or not isinstance(qty, (int, float)) or qty <= 0 or r["Date"] not in week:
            continue
        waste[r["Item code"]] = waste.get(r["Item code"], 0.0) + qty
    actual = theo_c = waste_c = 0.0
    for r in ow["stock"]:
        c = r["Item code"]
        if c in held_codes or r["_prev_suspect"]:       # opening carried from an impossible count
            continue
        cost = items_by_code[c]["unit_cost"]
        actual += (r["Opening qty"] + r["Received qty"] - r["Closing counted qty"]) * cost
        theo_c += theo.get(c, 0.0) * cost
        waste_c += waste.get(c, 0.0) * cost
    return {"stock_held": held, "theo_fc": round(100 * theo_c / sales, 2), "actual_fc": round(100 * actual / sales, 2),
            "variance": round(actual - theo_c - waste_c, 2),
            "variance_pct": round(100 * (actual - theo_c - waste_c) / sales, 2)}
