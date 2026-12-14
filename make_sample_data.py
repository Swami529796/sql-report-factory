"""Build the sample SQLite database used by SQL Report Factory.

Kaveri Electricals Distribution Pvt Ltd (a made-up company) sells fans, lighting, wires,
switchgear and small appliances to about 150 electrical retailers in four regions of India.
This script writes two years of its trading, December 2024 to November 2026, to
data/distributor.db:

    customers       150 retailers: name, city, region, credit days, example.com email
    products        31 products in six categories, with list price and unit cost
    invoices        one row per invoice, with due date and paid date (blank = still unpaid)
    invoice_lines   product, quantity, unit price and discount on each invoice
    returns         goods sent back, each with its credit note number and credit value
    targets         monthly sales target for each region

All amounts are in rupees (Rs), before GST.

Patterns and problems planted on purpose:
    - Seasonality: fans peak in March to May, lighting before Diwali (October-November),
      heaters and water heaters in winter, and a year-end push in March.
    - About 14% volume growth a year, and a 4% price rise from 1 April 2026.
    - One customer in ten pays very late, and three invoices from June-July 2026 are
      disputed and still unpaid, so the aged receivables report has a real 90+ days bucket.
    - DATA ISSUE: one credit note dated November 2026 was keyed with an extra zero, so its
      value is ten times the value of the goods returned. The month-end pack's reconcile
      check and its credit note exceptions sheet are expected to catch it.

The SQL files in sql/ and the report pack in packs/ are kept as ordinary files in the
repository; this script only builds the database. The random seed is fixed, so every run
produces the same database.

Usage:
    python make_sample_data.py

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/sql-report-factory
"""
from __future__ import annotations

import math
import random
import sqlite3
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).parent
DATABASE = HERE / "data" / "distributor.db"
SEED = 20261201
START, END = date(2024, 12, 1), date(2026, 11, 30)
PRICE_RISE_FROM, PRICE_RISE = date(2026, 4, 1), 1.04

REGIONS = {  # region: (cities, share of customers)
    "South": (["Bengaluru", "Chennai", "Hyderabad", "Kochi", "Coimbatore"], 0.32),
    "West": (["Mumbai", "Pune", "Ahmedabad", "Indore", "Nagpur"], 0.28),
    "North": (["Delhi", "Jaipur", "Lucknow", "Chandigarh", "Ludhiana"], 0.24),
    "East": (["Kolkata", "Bhubaneswar", "Patna", "Guwahati", "Ranchi"], 0.16),
}
NAME_STARTS = ["Shree Ganesh", "Om Sai", "Lakshmi", "Balaji", "Sri Venkateswara", "Jai Hind", "Patel",
               "Sharma", "Royal", "New India", "Bharat", "Krishna", "Ambika", "Mahalaxmi", "Navrang",
               "Sunrise", "Metro", "Prakash", "Annapurna", "Ganga", "Deccan", "Saraswati", "Vijay",
               "Anand", "Modern", "Shakti", "Murugan", "Durga", "Kamdhenu", "Sagar"]
NAME_ENDS = ["Electricals", "Electric Stores", "Traders", "Lighting House", "Agencies", "Enterprises",
             "Hardware & Electricals", "Electro World", "Marketing", "Power Solutions"]

PRODUCTS = [  # category, name, list price (Rs), unit cost as a share of list price
    ("Ceiling Fans", "Breeze 1200mm Ceiling Fan", 2450, 0.78),
    ("Ceiling Fans", "Breeze Deco 1200mm Ceiling Fan", 3650, 0.74),
    ("Ceiling Fans", "AeroMax BLDC Ceiling Fan", 4400, 0.70),
    ("Ceiling Fans", "Breeze 900mm Ceiling Fan", 2150, 0.79),
    ("Ceiling Fans", "AeroMax Energy Saver Fan", 3100, 0.73),
    ("Table & Wall Fans", "Swift 400mm Table Fan", 1850, 0.77),
    ("Table & Wall Fans", "Swift 400mm Wall Fan", 1950, 0.76),
    ("Table & Wall Fans", "Swift Pedestal Fan", 2900, 0.75),
    ("Table & Wall Fans", "Turbo 225mm Exhaust Fan", 1250, 0.72),
    ("LED Lighting", "Lumo 9W LED Bulb", 95, 0.62),
    ("LED Lighting", "Lumo 12W LED Bulb", 135, 0.62),
    ("LED Lighting", "Lumo 20W LED Batten", 340, 0.66),
    ("LED Lighting", "Lumo 15W Downlight", 420, 0.64),
    ("LED Lighting", "Lumo 50W Flood Light", 1150, 0.68),
    ("LED Lighting", "Lumo Festive String Light 10m", 260, 0.58),
    ("Wires & Cables", "FlexiCab 1.0 sq mm 90m Coil", 1450, 0.84),
    ("Wires & Cables", "FlexiCab 1.5 sq mm 90m Coil", 2050, 0.84),
    ("Wires & Cables", "FlexiCab 2.5 sq mm 90m Coil", 3350, 0.85),
    ("Wires & Cables", "FlexiCab 4.0 sq mm 90m Coil", 5250, 0.86),
    ("Wires & Cables", "CoaxLine TV Cable 90m", 1350, 0.80),
    ("Switchgear", "SafeTrip 16A MCB Single Pole", 190, 0.70),
    ("Switchgear", "SafeTrip 32A MCB Double Pole", 620, 0.70),
    ("Switchgear", "SafeTrip 40A RCCB", 2450, 0.72),
    ("Switchgear", "SafeTrip 8-way Distribution Board", 1850, 0.74),
    ("Switchgear", "Modu 6A Switch (box of 20)", 640, 0.66),
    ("Small Appliances", "Steamo Dry Iron", 1050, 0.75),
    ("Small Appliances", "Steamo Steam Iron", 1950, 0.73),
    ("Small Appliances", "BrewQuick 1.5L Kettle", 1250, 0.72),
    ("Small Appliances", "MixPro 750W Mixer Grinder", 3450, 0.76),
    ("Small Appliances", "HeatWave 2000W Room Heater", 2350, 0.71),
    ("Small Appliances", "AquaHot 15L Water Heater", 7400, 0.78),
]
CATEGORY_WEIGHT = {"Ceiling Fans": 1.2, "Table & Wall Fans": 0.7, "LED Lighting": 1.3,
                   "Wires & Cables": 1.4, "Switchgear": 1.0, "Small Appliances": 0.8}
#                         Jan  Feb  Mar  Apr  May  Jun  Jul  Aug  Sep  Oct  Nov  Dec
SEASON = {"Ceiling Fans":      [0.6, 1.0, 1.4, 1.8, 1.8, 1.3, 0.8, 0.7, 0.8, 0.8, 0.6, 0.5],
          "Table & Wall Fans": [0.5, 0.9, 1.5, 2.0, 2.0, 1.3, 0.7, 0.6, 0.7, 0.7, 0.5, 0.4],
          "LED Lighting":      [0.9, 0.9, 1.0, 0.9, 0.9, 0.9, 0.9, 1.0, 1.1, 1.6, 1.5, 1.1],
          "Wires & Cables":    [1.0, 1.1, 1.2, 1.1, 1.0, 0.9, 0.8, 0.8, 0.9, 1.0, 1.0, 1.0],
          "Switchgear":        [1.0, 1.1, 1.2, 1.1, 1.0, 0.9, 0.8, 0.8, 0.9, 1.0, 1.0, 1.0],
          "Small Appliances":  [1.3, 1.0, 0.9, 0.8, 0.8, 0.9, 0.9, 0.9, 1.0, 1.2, 1.3, 1.4]}
DAY_FACTOR = [0.95, 1.0, 1.15, 1.1, 1.05, 0.95, 0.85, 0.85, 0.95, 1.15, 1.1, 0.95]  # invoices per day by month
RETURN_REASONS = ["Damaged in transit", "Manufacturing defect", "Wrong item supplied", "Excess stock"]

SCHEMA = """
CREATE TABLE customers (
    customer_id   INTEGER PRIMARY KEY,
    customer_name TEXT NOT NULL,
    city          TEXT NOT NULL,
    region        TEXT NOT NULL,
    credit_days   INTEGER NOT NULL,
    email         TEXT NOT NULL
);
CREATE TABLE products (
    product_id   INTEGER PRIMARY KEY,
    product_name TEXT NOT NULL,
    category     TEXT NOT NULL,
    list_price   REAL NOT NULL,
    unit_cost    REAL NOT NULL
);
CREATE TABLE invoices (
    invoice_id   INTEGER PRIMARY KEY,
    invoice_no   TEXT NOT NULL UNIQUE,
    invoice_date TEXT NOT NULL,             -- YYYY-MM-DD
    customer_id  INTEGER NOT NULL REFERENCES customers(customer_id),
    due_date     TEXT NOT NULL,
    paid_date    TEXT                       -- blank = not paid by 30-Nov-2026
);
CREATE TABLE invoice_lines (
    line_id      INTEGER PRIMARY KEY,
    invoice_id   INTEGER NOT NULL REFERENCES invoices(invoice_id),
    product_id   INTEGER NOT NULL REFERENCES products(product_id),
    quantity     INTEGER NOT NULL,
    unit_price   REAL NOT NULL,
    discount_pct REAL NOT NULL               -- 0.05 = 5%
);
CREATE TABLE returns (
    return_id      INTEGER PRIMARY KEY,
    line_id        INTEGER NOT NULL REFERENCES invoice_lines(line_id),
    return_date    TEXT NOT NULL,
    quantity       INTEGER NOT NULL,
    reason         TEXT NOT NULL,
    credit_note_no TEXT NOT NULL UNIQUE,
    credit_value   REAL NOT NULL
);
CREATE TABLE targets (
    region       TEXT NOT NULL,
    month_start  TEXT NOT NULL,             -- first day of the month
    target_value REAL NOT NULL,
    PRIMARY KEY (region, month_start)
);
CREATE INDEX ix_invoices_date ON invoices(invoice_date);
CREATE INDEX ix_lines_invoice ON invoice_lines(invoice_id);
CREATE INDEX ix_returns_date  ON returns(return_date);
"""


def poisson(rng: random.Random, lam: float) -> int:
    """Number of events in a day for an average of lam (Knuth's method)."""
    limit, count, product = math.exp(-lam), 0, rng.random()
    while product > limit:
        count += 1
        product *= rng.random()
    return count


def fy_label(day: date) -> str:
    """Indian financial year (April to March) as '26-27'."""
    first = day.year if day.month >= 4 else day.year - 1
    return f"{first % 100:02d}-{(first + 1) % 100:02d}"


def make_customers(rng: random.Random) -> list[dict]:
    names = rng.sample([f"{a} {b}" for a in NAME_STARTS for b in NAME_ENDS], 149)
    names.insert(rng.randrange(len(names)), "D'Souza Electricals")   # an apostrophe, on purpose
    regions = rng.choices(list(REGIONS), weights=[share for _, share in REGIONS.values()], k=len(names))
    customers = []
    for number, (name, region) in enumerate(zip(names, regions), start=1):
        slug = "".join(ch for ch in name.lower() if ch.isalnum())[:24]
        size = rng.lognormvariate(0, 0.6)
        customers.append({
            "customer_id": number, "customer_name": name, "region": region,
            "city": rng.choice(REGIONS[region][0]),
            "credit_days": rng.choices([30, 45, 60], weights=[5, 3, 2])[0],
            "email": f"accounts.{slug}@example.com",
            "size": size,
            "discount": 0.08 if size > 2.0 else 0.05 if size > 1.2 else 0.02 if size > 0.7 else 0.0,
            "payer": rng.choices(["prompt", "slow", "late"], weights=[6, 3, 1])[0],
        })
    return customers


def payment_delay(rng: random.Random, payer: str) -> int:
    """Days after the due date that the customer pays (negative = early)."""
    if payer == "prompt":
        return rng.randint(-10, 5)
    if payer == "slow":
        return rng.randint(5, 40)
    return rng.randint(30, 120)


def build(rng: random.Random) -> dict[str, list]:
    customers = make_customers(rng)
    products = [{"product_id": n, "category": c, "product_name": name, "list_price": price,
                 "unit_cost": round(price * cost, 2)} for n, (c, name, price, cost) in enumerate(PRODUCTS, 1)]
    by_category = defaultdict(list)
    for product in products:
        by_category[product["category"]].append(product)
    categories = list(by_category)

    invoices, lines, sequence = [], [], defaultdict(int)
    net_by_region_month = defaultdict(float)
    day = START
    while day <= END:
        if day.weekday() != 6:                                   # no invoicing on Sundays
            growth = 1 + 0.14 * (day - START).days / 365
            for _ in range(poisson(rng, 5.6 * growth * DAY_FACTOR[day.month - 1])):
                customer = rng.choices(customers, weights=[c["size"] for c in customers])[0]
                sequence[fy_label(day)] += 1
                invoice_id = len(invoices) + 1
                due = day + timedelta(days=customer["credit_days"])
                paid = due + timedelta(days=payment_delay(rng, customer["payer"]))
                paid = max(paid, day + timedelta(days=1))
                invoices.append({"invoice_id": invoice_id,
                                 "invoice_no": f"KED/{fy_label(day)}/{sequence[fy_label(day)]:05d}",
                                 "invoice_date": day.isoformat(), "customer_id": customer["customer_id"],
                                 "due_date": due.isoformat(),
                                 "paid_date": paid.isoformat() if paid <= END else None})
                weights = [CATEGORY_WEIGHT[c] * SEASON[c][day.month - 1] for c in categories]
                count = rng.choices([1, 2, 3, 4, 5], weights=[25, 30, 25, 13, 7])[0]
                chosen = set()
                for _ in range(count):
                    product = rng.choice(by_category[rng.choices(categories, weights=weights)[0]])
                    if product["product_id"] in chosen:
                        continue
                    chosen.add(product["product_id"])
                    price = product["list_price"] * (PRICE_RISE if day >= PRICE_RISE_FROM else 1)
                    usual = min(max(30000 / price, 2), 250)
                    quantity = max(1, round(usual * customer["size"] * rng.lognormvariate(0, 0.45)))
                    line = {"line_id": len(lines) + 1, "invoice_id": invoice_id,
                            "product_id": product["product_id"], "quantity": quantity,
                            "unit_price": round(price, 2), "discount_pct": customer["discount"],
                            "_date": day, "_region": customer["region"]}
                    lines.append(line)
                    net_by_region_month[(customer["region"], day.replace(day=1))] += (
                        quantity * line["unit_price"] * (1 - customer["discount"]))
        day += timedelta(days=1)

    # three disputed invoices from mid-2026 that are still unpaid
    disputed = [inv for inv in invoices if "2026-06-01" <= inv["invoice_date"] <= "2026-07-31"]
    for invoice in rng.sample(disputed, 3):
        invoice["paid_date"] = None

    # returns: about 2% of lines, 4 to 40 days after the invoice
    returns = []
    for line in lines:
        if rng.random() < 0.022:
            returned_on = line["_date"] + timedelta(days=rng.randint(4, 40))
            if returned_on > END:
                continue
            quantity = min(line["quantity"], max(1, round(line["quantity"] * rng.uniform(0.05, 0.4))))
            returns.append({"line_id": line["line_id"], "return_date": returned_on.isoformat(),
                            "quantity": quantity,
                            "reason": rng.choices(RETURN_REASONS, weights=[4, 3, 2, 1])[0],
                            "credit_value": round(quantity * line["unit_price"] * (1 - line["discount_pct"]), 2)})
    returns.sort(key=lambda r: (r["return_date"], r["line_id"]))
    cn_sequence = defaultdict(int)
    for number, item in enumerate(returns, start=1):
        label = fy_label(date.fromisoformat(item["return_date"]))
        cn_sequence[label] += 1
        item["return_id"] = number
        item["credit_note_no"] = f"CN/{label}/{cn_sequence[label]:04d}"

    # planted data issue: one November 2026 credit note keyed with an extra zero
    november = [r for r in returns if r["return_date"] >= "2026-11-01" and 3000 <= r["credit_value"] <= 20000]
    planted = rng.choice(november)
    planted["credit_value"] = round(planted["credit_value"] * 10, 2)

    # targets: set by the sales head at roughly last-known run rate plus a stretch
    targets = [{"region": region, "month_start": month.isoformat(),
                "target_value": round(net * rng.uniform(0.97, 1.10), -4)}
               for (region, month), net in sorted(net_by_region_month.items())]

    for line in lines:
        del line["_date"], line["_region"]
    for customer in customers:
        del customer["size"], customer["discount"], customer["payer"]
    return {"customers": customers, "products": products, "invoices": invoices, "invoice_lines": lines,
            "returns": returns, "targets": targets, "_planted": planted}


def write(tables: dict[str, list], database: Path) -> None:
    database.parent.mkdir(parents=True, exist_ok=True)
    if database.exists():
        database.unlink()
    with sqlite3.connect(database) as connection:
        connection.executescript(SCHEMA)
        for table, rows in tables.items():
            if table.startswith("_"):
                continue
            columns = list(rows[0])
            connection.executemany(
                f"INSERT INTO {table} ({', '.join(columns)}) VALUES ({', '.join(':' + c for c in columns)})", rows)
    connection.close()
    with sqlite3.connect(database) as connection:
        connection.execute("VACUUM")
    connection.close()


def main() -> None:
    tables = build(random.Random(SEED))
    write(tables, DATABASE)
    for table, rows in tables.items():
        if not table.startswith("_"):
            print(f"{table:<14} {len(rows):>6,} rows")
    planted = tables["_planted"]
    print(f"Planted issue: credit note {planted['credit_note_no']} ({planted['return_date']}) "
          f"keyed as Rs {planted['credit_value']:,.2f}, ten times the goods returned")
    print(f"Database: {DATABASE.relative_to(HERE)} ({DATABASE.stat().st_size / 1024:,.0f} KB)")


if __name__ == "__main__":
    main()
