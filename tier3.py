"""
tier3.py - the Incidents sheet (Tier 3).

Each outlet logs the week's incidents: date, time, type, severity (1-3), description, action taken,
who it was reported to, and whether it is closed. Two rules decide what HQ must escalate:
    #20  a severity-3 incident with no action taken  -> Warning, escalated to the area manager
    #21  any food-safety incident                     -> Warning, always escalated
#21 is not a data error: it is a real event that must reach the area manager every time.

Like Tier 2, this uses its OWN random generator (rng3), so switching it on never changes a
Tier 1 or Tier 2 value.

Template fields follow common restaurant incident forms (Typeform restaurant incident report form;
Toast incident reporting template): date, time, people involved, description, immediate action.
"""

from __future__ import annotations

import datetime as dt
import random

TIER3_FAULTS = [20, 21]

# Clean data has no food-safety incidents: in practice they are rare, and every one must be escalated,
# so each one in the data set is a planted #21 the validator has to catch.
EVERYDAY = {
    "Customer complaint": (0.40, ["Customer unhappy with long wait at lunch peak",
                                  "Wrong order served; customer asked for a refund",
                                  "Customer complained about a cold drink"],
                           ["Apologised and remade the order", "Refunded the item", "Gave a voucher"]),
    "Equipment": (0.30, ["Espresso machine group head leaking", "Chiller temperature alarm",
                         "Card terminal offline for 20 minutes"],
                  ["Called the service vendor", "Moved stock to the back-up chiller", "Switched to the spare terminal"]),
    "Staff injury": (0.15, ["Minor burn from the steam wand", "Small cut while slicing bread",
                            "Slipped on a wet floor, no injury"],
                     ["First aid given", "First aid given; wet-floor sign put out", "Recorded in the injury log"]),
    "Security": (0.15, ["Tip jar taken from the counter", "Customer left without paying",
                        "Suspicious person loitering after closing"],
                 ["Reported to mall security", "Checked CCTV and filed a report", "Informed the area manager"]),
}
FOOD_SAFETY = (["Customer reported stomach upset after a chicken sandwich",
                "Hair found in a salad", "Milk past its use-by date found in use"],
               ["Item removed from sale and batch quarantined", "Apologised, refunded and logged with the kitchen",
                "Discarded the stock and re-briefed the shift"])
REPORTED_TO = ["Outlet manager", "Area manager", "HQ operations"]


def simulate_incidents(rng3: random.Random, ow: dict, cfg: dict) -> list[dict]:
    """0-3 everyday incidents a week, mostly minor. Severity 3 always comes with an action in clean data.

    Why: clean data must contain normal incidents, so the validator is tested on telling routine ones (no
    escalation) from those that must be escalated.
    """
    days = [ow["week_end"] - dt.timedelta(days=6 - i) for i in range(7)]
    types = list(EVERYDAY)
    weights = [EVERYDAY[t][0] for t in types]
    rows = []
    for _ in range(rng3.choice([0, 1, 1, 2, 2, 3])):
        kind = rng3.choices(types, weights)[0]
        _, descs, actions = EVERYDAY[kind]
        sev = rng3.choices([1, 2, 3], [0.6, 0.35, 0.05])[0]
        rows.append(_row(rng3, days, kind, sev, rng3.choice(descs), rng3.choice(actions)))
    return rows


def _row(rng3, days, kind, sev, desc, action):
    """One incident-log row with realistic times (07:00 to 20:45 in quarter hours) and a reporting line that
    follows severity: severity 3 always goes to the area manager. The '_faults' list travels with the row so
    the answer key can record what was planted in it.
    """
    return {"Date": rng3.choice(days), "Time": f"{rng3.randint(7, 20):02d}:{rng3.choice(['00', '15', '30', '45'])}",
            "Type": kind, "Severity": sev, "Description": desc, "Action taken": action,
            "Reported to": rng3.choice(REPORTED_TO) if sev < 3 else "Area manager",
            "Closed (Y/N)": rng3.choice(["Y", "Y", "Y", "N"]), "_faults": []}


def plant(rng3: random.Random, ow: dict, plan3: list[int]) -> None:
    """Plant the incident faults chosen for this outlet and week: #20, a severity-3 incident with no action, and
    #21, a food-safety incident. Rows are re-sorted by date and time afterwards, so a planted row sits where a
    real one would and the validator cannot spot it by position.
    """
    days = [ow["week_end"] - dt.timedelta(days=6 - i) for i in range(7)]
    rows = ow["incidents"]
    if 20 in plan3:                       # a serious incident nobody acted on
        kind = rng3.choice(list(EVERYDAY))
        r = _row(rng3, days, kind, 3, rng3.choice(EVERYDAY[kind][1]), None)
        r["Closed (Y/N)"] = "N"
        r["_faults"].append((20, "Severity 3 incident with no action taken: escalate to the area manager"))
        rows.append(r)
    if 21 in plan3:                       # a food-safety incident: always escalated, even when handled
        r = _row(rng3, days, "Food safety", rng3.choice([2, 3]), rng3.choice(FOOD_SAFETY[0]),
                 rng3.choice(FOOD_SAFETY[1]))
        r["_faults"].append((21, "Food-safety incident: always escalated to the area manager"))
        rows.append(r)
    rows.sort(key=lambda r: (r["Date"], r["Time"]))


def incident_kpis(ow: dict) -> dict:
    """Incident figures for the answer key: number logged, number still open and number that should be escalated.
    evaluate.py compares these with what the app reports.
    """
    rows = ow.get("incidents") or []
    return {"incidents": len(rows), "open": sum(r["Closed (Y/N)"] == "N" for r in rows),
            "escalations": sum(1 for r in rows for e, _ in r["_faults"] if e in TIER3_FAULTS)}
