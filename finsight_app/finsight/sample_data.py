"""
FinSight - sample_data.py
=========================
Generates the demo workbook: a synthetic, Walmart-style US business whose
customers (debtors) are all located in the United States.

Everything here is invented. Company-style names, prices, volumes and balances
are random draws from a fixed seed - none of it is real Walmart data.

Workbook layout (one workbook, one sheet per dataset):
    About              what the file is, plus a data dictionary
    Company            company name, report date, fiscal-year start month ...
    Customers          customer master: segment, manager, city, state, terms
    Sales              invoice lines (including a few credit notes)
    Receivables        closing receivable balance per customer
    Inventory          closing stock by lot, with expiry where applicable
    Opening Inventory  prior month-end stock snapshot

Run  `python -m finsight.sample_data`  to rewrite the bundled .xlsx.
"""

from __future__ import annotations

import io
from pathlib import Path

import numpy as np
import pandas as pd

COMPANY_NAME = "Walmart Inc. (Illustrative Sample Data)"
REPORT_DATE = pd.Timestamp("2026-10-31")
OPENING_DATE = pd.Timestamp("2026-09-30")
FY_START_MONTH = 2            # Walmart-style fiscal year starts in February
HISTORY_START = pd.Timestamp("2024-11-01")
SEED = 2026
N_CUSTOMERS = 140

SAMPLE_FILE_NAME = "FinSight_Sample_Data_Walmart_USA.xlsx"

# ---------------------------------------------------------------------------
# Catalogue: department -> [(item, unit cost, unit price, shelf-life days)]
# Shelf life None = no expiry date tracked.
# ---------------------------------------------------------------------------
CATALOG: dict[str, list[tuple]] = {
    "Grocery": [
        ("Long Grain Rice 20 lb", 11.80, 14.50, 540),
        ("Penne Pasta 16 oz (Case of 12)", 13.20, 16.90, 540),
        ("Canned Tomatoes 28 oz (Case of 6)", 9.40, 12.10, 540),
        ("Peanut Butter 40 oz Jar", 4.80, 6.20, 365),
        ("Breakfast Cereal 18 oz (Case of 8)", 21.50, 27.00, 270),
        ("Olive Oil 1 L", 6.90, 9.20, 540),
        ("Granulated Sugar 25 lb", 13.50, 16.80, 720),
        ("All-Purpose Flour 25 lb", 9.80, 12.90, 365),
        ("Ground Coffee 30 oz", 8.10, 11.40, 300),
        ("Black Tea Bags 100 ct", 2.90, 4.20, 540),
        ("Tortilla Chips 13 oz (Case of 12)", 18.70, 24.50, 180),
        ("Granola Bars 48 ct", 10.60, 14.10, 270),
    ],
    "Fresh & Dairy": [
        ("Whole Milk 1 Gal (Case of 4)", 11.20, 13.60, 21),
        ("Large Eggs 18 ct (Case of 12)", 28.40, 34.50, 35),
        ("Cheddar Cheese Block 2 lb", 7.90, 10.40, 90),
        ("Greek Yogurt 32 oz", 3.10, 4.20, 45),
        ("Salted Butter 1 lb (Pack of 4)", 12.80, 16.20, 120),
        ("Orange Juice 52 oz (Case of 6)", 17.50, 22.40, 45),
        ("Fresh Salad Mix 12 oz (Case of 12)", 21.00, 27.50, 12),
        ("Sliced Deli Turkey 2 lb", 8.40, 11.20, 28),
        ("Frozen Pizza 12 in (Case of 8)", 23.50, 30.60, 240),
        ("Frozen Mixed Vegetables 12 oz (Case of 12)", 14.80, 19.20, 365),
        ("Ice Cream 1.5 qt (Case of 6)", 19.60, 25.80, 270),
    ],
    "Household Essentials": [
        ("Paper Towels 12 Rolls", 9.80, 13.20, None),
        ("Toilet Paper 24 Rolls", 10.90, 14.60, None),
        ("Laundry Detergent 150 oz", 12.40, 16.80, None),
        ("Dish Soap 28 oz (Case of 6)", 15.60, 21.00, None),
        ("All-Purpose Cleaner 32 oz (Case of 12)", 19.80, 26.90, None),
        ("Trash Bags 45 ct", 4.70, 6.50, None),
        ("Aluminum Foil 200 sq ft", 7.20, 9.80, None),
        ("Disinfecting Wipes 75 ct (Case of 6)", 18.20, 24.60, 730),
        ("Sponges 18 ct", 3.90, 5.40, None),
        ("LED Light Bulbs 8-Pack", 7.60, 10.90, None),
        ("AA Batteries 48-Pack", 14.80, 20.20, 1460),
    ],
    "Health & Wellness": [
        ("Pain Reliever 500 ct", 11.50, 16.90, 730),
        ("Multivitamin 300 ct", 12.80, 18.90, 730),
        ("Allergy Relief 120 ct", 14.90, 21.50, 540),
        ("Hand Sanitizer 8 oz (Case of 12)", 17.40, 24.90, 730),
        ("Adhesive Bandages 300 ct", 5.60, 8.40, 1095),
        ("First Aid Kit 299 pc", 13.20, 19.50, 1095),
        ("Digital Thermometer", 6.10, 9.90, None),
        ("Blood Pressure Monitor", 21.50, 34.00, None),
        ("Protein Powder 2 lb", 17.90, 26.40, 365),
        ("Cough Drops 180 ct", 3.80, 5.90, 540),
    ],
    "Electronics": [
        ("43in 4K Smart TV", 189.00, 224.00, None),
        ("55in 4K Smart TV", 268.00, 312.00, None),
        ("Wireless Earbuds", 24.00, 36.00, None),
        ("Bluetooth Speaker", 31.00, 45.00, None),
        ("Laptop 15.6in", 349.00, 399.00, None),
        ("Tablet 10in 128GB", 142.00, 174.00, None),
        ("Wi-Fi 6 Router AX1800", 43.00, 59.00, None),
        ("USB-C Charger 65W", 13.40, 19.90, None),
        ("HDMI Cable 6 ft (5-Pack)", 9.80, 15.40, None),
        ("Smart Plug 4-Pack", 14.90, 22.50, None),
        ("Webcam 1080p", 19.80, 29.90, None),
        ("Gaming Headset", 28.00, 42.00, None),
    ],
    "Home & Kitchen": [
        ("Nonstick Cookware Set 10 pc", 41.00, 64.00, None),
        ("Air Fryer 5.8 qt", 38.00, 58.00, None),
        ("Coffee Maker 12-Cup", 21.00, 33.00, None),
        ("Microwave Oven 0.9 cu ft", 62.00, 84.00, None),
        ("Food Storage Set 20 pc", 9.60, 15.90, None),
        ("Queen Sheet Set", 17.80, 29.90, None),
        ("Bath Towel Set 6 pc", 14.20, 24.50, None),
        ("Bed Pillow 2-Pack", 11.40, 19.80, None),
        ("Upright Vacuum Cleaner", 54.00, 79.00, None),
        ("Table Lamp", 12.50, 21.90, None),
        ("Dinnerware Set 16 pc", 19.90, 32.50, None),
    ],
    "Apparel": [
        ("Men's Crew Tee 3-Pack", 7.10, 12.50, None),
        ("Women's Leggings", 6.40, 11.80, None),
        ("Kids Hoodie", 8.30, 14.90, None),
        ("Work Socks 10-Pack", 5.90, 10.40, None),
        ("Men's Denim Jeans", 13.80, 24.50, None),
        ("Women's Cardigan", 12.90, 23.00, None),
        ("Men's Running Shoes", 21.50, 36.90, None),
        ("Winter Jacket", 29.50, 49.00, None),
        ("Baseball Cap", 3.40, 6.90, None),
        ("Medical Scrub Set", 15.20, 26.50, None),
    ],
    "Toys & Games": [
        ("Building Blocks 500 pc", 14.60, 21.90, None),
        ("Family Board Game", 9.80, 15.50, None),
        ("Plush Toy 12 in", 4.60, 8.20, None),
        ("Remote Control Car", 17.20, 26.90, None),
        ("Jigsaw Puzzle 1000 pc", 5.90, 9.60, None),
        ("Action Figure Set", 8.70, 13.90, None),
        ("Art Supplies Kit", 11.90, 18.50, None),
        ("Kids Bike 16 in", 41.00, 59.00, None),
        ("Playing Cards 12-Pack", 4.10, 7.00, None),
    ],
    "Sports & Outdoors": [
        ("Camping Tent 4-Person", 46.00, 69.00, None),
        ("Sleeping Bag", 18.40, 29.00, None),
        ("Yoga Mat", 6.90, 12.50, None),
        ("Dumbbell Set 40 lb", 28.00, 43.00, None),
        ("Basketball (Official Size)", 8.60, 14.20, None),
        ("Water Bottle 32 oz", 4.90, 9.30, None),
        ("Cooler 48 qt", 24.00, 38.50, None),
        ("Folding Camp Chair", 9.80, 16.90, None),
        ("Fishing Rod Combo", 15.50, 26.00, None),
    ],
    "Automotive": [
        ("Motor Oil 5 qt", 17.60, 23.50, None),
        ("Wiper Blades 2-Pack", 8.90, 14.90, None),
        ("Car Battery Group 35", 71.00, 96.00, None),
        ("Portable Tire Inflator", 21.00, 32.00, None),
        ("Car Wash Soap 64 oz", 5.20, 8.40, None),
        ("Jumper Cables 12 ft", 11.80, 19.00, None),
        ("Floor Mats 4 pc", 12.40, 21.50, None),
        ("Antifreeze 1 Gal", 7.90, 11.80, None),
    ],
    "Pet Supplies": [
        ("Dry Dog Food 30 lb", 22.50, 31.90, 365),
        ("Cat Litter 40 lb", 10.40, 15.60, None),
        ("Dry Cat Food 16 lb", 14.80, 21.50, 365),
        ("Dog Treats 36 oz", 7.10, 10.90, 365),
        ("Pet Bed Medium", 11.60, 19.90, None),
        ("Dog Leash 6 ft", 2.90, 6.20, None),
        ("Cat Scratching Post", 8.70, 15.50, None),
        ("Aquarium Starter Kit", 21.50, 34.90, None),
    ],
    "Beauty & Personal Care": [
        ("Shampoo 28 oz (Case of 6)", 22.50, 34.00, 1095),
        ("Body Wash 18 oz (Case of 6)", 17.80, 27.50, 1095),
        ("Toothpaste 4.7 oz (Case of 12)", 14.40, 22.90, 730),
        ("Deodorant 2.6 oz (Case of 12)", 18.30, 29.40, 1095),
        ("Facial Moisturizer 16 oz", 7.40, 13.90, 730),
        ("Razor Refills 12 ct", 15.60, 24.90, None),
        ("Sunscreen SPF 50 8 oz", 4.50, 8.70, 730),
        ("Hair Dryer 1875W", 12.40, 21.50, None),
        ("Cotton Swabs 1000 ct", 2.60, 4.80, None),
        ("Electric Toothbrush", 17.50, 31.00, None),
    ],
}

# Month-of-year demand multipliers (1.0 = flat). Missing months = 1.0.
SEASONALITY = {
    "Toys & Games": {9: 1.1, 10: 1.4, 11: 1.9, 12: 2.1, 1: 0.7, 2: 0.7},
    "Electronics": {10: 1.15, 11: 1.6, 12: 1.7, 1: 0.9},
    "Apparel": {8: 1.1, 9: 1.2, 10: 1.35, 11: 1.4, 12: 1.3, 6: 0.9, 7: 0.9},
    "Sports & Outdoors": {4: 1.2, 5: 1.4, 6: 1.5, 7: 1.5, 8: 1.3,
                          12: 1.1, 1: 0.8, 2: 0.8},
    "Grocery": {11: 1.2, 12: 1.25},
    "Fresh & Dairy": {11: 1.15, 12: 1.2},
    "Health & Wellness": {10: 1.15, 11: 1.15, 12: 1.15, 1: 1.2, 2: 1.2},
    "Home & Kitchen": {11: 1.3, 12: 1.3, 9: 1.1},
    "Automotive": {10: 1.1, 11: 1.15, 12: 1.1},
    "Beauty & Personal Care": {11: 1.25, 12: 1.3},
}

# Segment -> (base credit terms, department preference weights)
SEGMENTS = {
    "Grocery & Convenience": (30, {"Grocery": 3, "Fresh & Dairy": 3,
        "Household Essentials": 1.5, "Health & Wellness": 1,
        "Beauty & Personal Care": 1, "Pet Supplies": 1}),
    "Food Service & Catering": (15, {"Grocery": 3, "Fresh & Dairy": 3.5,
        "Household Essentials": 2}),
    "Corporate & Offices": (45, {"Electronics": 3, "Household Essentials": 2,
        "Home & Kitchen": 1.5, "Grocery": 1, "Fresh & Dairy": 0.5,
        "Apparel": 0.5}),
    "Healthcare Facilities": (45, {"Health & Wellness": 4,
        "Household Essentials": 2.5, "Beauty & Personal Care": 1,
        "Apparel": 1, "Fresh & Dairy": 1, "Grocery": 1}),
    "Education": (60, {"Electronics": 2, "Toys & Games": 1.5,
        "Sports & Outdoors": 1.5, "Household Essentials": 2, "Grocery": 1,
        "Apparel": 1, "Home & Kitchen": 1}),
    "Hospitality": (30, {"Home & Kitchen": 3, "Household Essentials": 3,
        "Beauty & Personal Care": 2, "Grocery": 1.5, "Fresh & Dairy": 1.5,
        "Electronics": 1}),
    "Online Resellers": (30, {"Electronics": 3, "Toys & Games": 2.5,
        "Apparel": 2, "Home & Kitchen": 2, "Sports & Outdoors": 1.5,
        "Beauty & Personal Care": 1.5, "Automotive": 1.5,
        "Pet Supplies": 1.5, "Health & Wellness": 1, "Grocery": 0.5}),
}
SEGMENT_WEIGHTS = [0.24, 0.16, 0.16, 0.12, 0.10, 0.12, 0.10]

SEGMENT_SUFFIX = {
    "Grocery & Convenience": ["Market", "Foods", "Grocers", "Fresh Mart",
                              "Corner Stores", "Provisions"],
    "Food Service & Catering": ["Catering Co.", "Dining Group", "Kitchens",
                                "Food Service", "Banquet Supply", "Eats LLC"],
    "Corporate & Offices": ["Office Services", "Facilities Group",
                            "Workplace Supply", "Business Solutions",
                            "Corporate Supply", "Offices Inc."],
    "Healthcare Facilities": ["Care Center", "Clinic Network", "Health Systems",
                              "Medical Group", "Senior Living",
                              "Community Hospital"],
    "Education": ["School District", "Community College", "Academy",
                  "University Stores", "Education Network", "Learning Centers"],
    "Hospitality": ["Hotels", "Resorts", "Inn Group", "Suites",
                    "Hospitality Group", "Lodging Co."],
    "Online Resellers": ["Trading LLC", "Wholesale Supply", "Direct",
                         "Marketplace Co.", "eCommerce Partners",
                         "Distribution LLC"],
}
NAME_PREFIXES = [
    "Maple Ridge", "Lakeshore", "Summit", "Riverbend", "Cedar Point",
    "Harbor View", "Pinecrest", "Sunbelt", "Prairie", "Bluebonnet",
    "Peachtree", "Redwood", "Granite", "Evergreen", "Heritage", "Liberty",
    "Cardinal", "Northgate", "Westfield", "Southport", "Eastbrook",
    "Silver Creek", "Oakmont", "Brookside", "Stonebridge", "Willow Run",
    "Highland", "Meadowlark", "Copper Canyon", "Magnolia", "Juniper",
    "Foxhall", "Ironwood", "Clearwater", "Pioneer", "Bayview", "Canyon Crest",
    "Rolling Hills", "Fairview", "Crestline", "Appleton", "Beacon",
    "Windham", "Kingsley", "Ashford", "Lantern", "Cobalt", "Harvest",
    "Orchard", "Tidewater", "Skyline", "Sterling", "Trailhead", "Vista",
    "Whitmore", "Yorkshire", "Zephyr", "Ambrose", "Bramble", "Calloway",
]

# (city, state, region, weight)
CITIES = [
    ("Los Angeles", "California", "West", 6), ("San Diego", "California", "West", 3),
    ("San Jose", "California", "West", 2.5), ("Sacramento", "California", "West", 2),
    ("Seattle", "Washington", "West", 3), ("Portland", "Oregon", "West", 2),
    ("Denver", "Colorado", "West", 3), ("Salt Lake City", "Utah", "West", 1.5),
    ("Las Vegas", "Nevada", "West", 2), ("Phoenix", "Arizona", "West", 3),
    ("Bentonville", "Arkansas", "South", 2), ("Dallas", "Texas", "South", 5),
    ("Houston", "Texas", "South", 5), ("Austin", "Texas", "South", 3),
    ("San Antonio", "Texas", "South", 2.5),
    ("Oklahoma City", "Oklahoma", "South", 1.5),
    ("Nashville", "Tennessee", "South", 2), ("Memphis", "Tennessee", "South", 1.5),
    ("Atlanta", "Georgia", "South", 4), ("Charlotte", "North Carolina", "South", 2.5),
    ("Raleigh", "North Carolina", "South", 1.5), ("Miami", "Florida", "South", 4),
    ("Orlando", "Florida", "South", 3), ("Tampa", "Florida", "South", 2.5),
    ("Jacksonville", "Florida", "South", 2), ("Louisville", "Kentucky", "South", 1.5),
    ("Birmingham", "Alabama", "South", 1.5), ("New Orleans", "Louisiana", "South", 1.5),
    ("Richmond", "Virginia", "South", 1.5), ("Baltimore", "Maryland", "South", 2),
    ("Chicago", "Illinois", "Midwest", 5), ("Minneapolis", "Minnesota", "Midwest", 2),
    ("Kansas City", "Missouri", "Midwest", 1.5), ("St. Louis", "Missouri", "Midwest", 1.5),
    ("Omaha", "Nebraska", "Midwest", 1), ("Columbus", "Ohio", "Midwest", 2),
    ("Cleveland", "Ohio", "Midwest", 1.5), ("Detroit", "Michigan", "Midwest", 2),
    ("Indianapolis", "Indiana", "Midwest", 1.5),
    ("New York", "New York", "Northeast", 6), ("Buffalo", "New York", "Northeast", 1),
    ("Boston", "Massachusetts", "Northeast", 3), ("Newark", "New Jersey", "Northeast", 2.5),
    ("Philadelphia", "Pennsylvania", "Northeast", 3),
    ("Pittsburgh", "Pennsylvania", "Northeast", 1.5),
]

MANAGERS = {
    "West": ["Emily Carter", "Marcus Reed"],
    "South": ["Olivia Bennett", "Daniel Park"],
    "Midwest": ["Sophia Ramirez", "Jordan Mitchell"],
    "Northeast": ["Hannah Brooks", "Tyler Nguyen"],
}

# Items sold below cost for the last eight months (a visible margin leak).
CLEARANCE_ITEMS = {"43in 4K Smart TV", "55in 4K Smart TV", "Laptop 15.6in"}


def _month_k(ts: pd.Timestamp) -> int:
    """Months before the report month (0 = report month)."""
    return (REPORT_DATE.year * 12 + REPORT_DATE.month) - (ts.year * 12 + ts.month)


# ---------------------------------------------------------------------------
# Builders
# ---------------------------------------------------------------------------

def _build_items(rng: np.random.Generator) -> pd.DataFrame:
    rows = []
    for dept, items in CATALOG.items():
        for name, cost, price, shelf in items:
            rows.append(dict(item=name, department=dept, cost=cost,
                             price=price, shelf=shelf,
                             pop=float(rng.lognormal(0, 0.6)),
                             first_k=99, last_k=0))
    items = pd.DataFrame(rows)

    # Items that stopped selling (for the "lapsing items" report) and items
    # launched part-way through the history. Picks are random but seeded.
    idx = rng.permutation(len(items))
    lapse_k = [2, 2, 3, 3, 4, 4, 5, 6, 7, 8, 9, 10]
    for i, k in zip(idx[:len(lapse_k)], lapse_k):
        items.loc[i, "last_k"] = k
    for i, k in zip(idx[len(lapse_k):len(lapse_k) + 5], [5, 7, 9, 10, 11]):
        items.loc[i, "first_k"] = k
    return items


def _build_customers(rng: np.random.Generator) -> pd.DataFrame:
    seg_names = list(SEGMENTS)
    city_w = np.array([c[3] for c in CITIES], dtype=float)
    city_w /= city_w.sum()

    used: set[str] = set()
    rows = []
    while len(rows) < N_CUSTOMERS:
        seg = seg_names[rng.choice(len(seg_names), p=SEGMENT_WEIGHTS)]
        name = (f"{NAME_PREFIXES[rng.integers(len(NAME_PREFIXES))]} "
                f"{SEGMENT_SUFFIX[seg][rng.integers(6)]}")
        if name in used:
            continue
        used.add(name)
        city, state, region, _w = CITIES[rng.choice(len(CITIES), p=city_w)]
        terms = SEGMENTS[seg][0]
        if rng.random() < 0.2:
            terms = int(rng.choice([15, 30, 45, 60]))
        rows.append(dict(
            customer=name, segment=seg,
            account_manager=MANAGERS[region][rng.integers(2)],
            city=city, state=state, terms=terms,
            size=float(np.clip(rng.lognormal(0, 0.6), 0.3, 4.0)),
            tier=float(rng.choice([1.0, 0.98, 0.96, 0.94],
                                  p=[0.35, 0.3, 0.2, 0.15])),
            first_k=99, last_k=0, status="steady",
        ))
    cust = pd.DataFrame(rows)

    order = rng.permutation(len(cust))
    pos = 0

    def take(n):
        nonlocal pos
        chosen = order[pos:pos + n]
        pos += n
        return chosen

    # Customers who stopped buying part-way: last purchase k months ago.
    for k, n in [(2, 4), (3, 3), (4, 3)]:
        for i in take(n):
            cust.loc[i, ["last_k", "status"]] = [k, "lapsing"]
    for k in [5, 6, 6, 8, 9, 11]:
        for i in take(1):
            cust.loc[i, ["last_k", "status"]] = [k, "lapsing"]
    # Customers lost before the current twelve-month window.
    for k in [12, 13, 14, 15, 17, 19]:
        for i in take(1):
            cust.loc[i, ["last_k", "status"]] = [k, "lost"]
    # New customers.
    for i in take(14):
        cust.loc[i, ["first_k", "status"]] = [int(rng.integers(1, 12)), "new"]
    # Joined during the prior year.
    for i in take(12):
        cust.loc[i, ["first_k", "status"]] = [int(rng.integers(13, 22)), "joined"]
    return cust


def _item_probabilities(items, cust_segment: str, k: int, month: int):
    """Probability of each item appearing on an invoice for a segment/month."""
    weights = SEGMENTS[cust_segment][1]
    w = np.zeros(len(items))
    for j, row in enumerate(items.itertuples()):
        if not (row.first_k >= k >= row.last_k):
            continue
        dept_w = weights.get(row.department, 0.25)
        season = SEASONALITY.get(row.department, {}).get(month, 1.0)
        w[j] = dept_w * season * row.pop
    total = w.sum()
    return w / total if total > 0 else w


def _build_sales(rng, items, cust) -> pd.DataFrame:
    periods = pd.period_range(HISTORY_START, REPORT_DATE, freq="M")
    prob_cache: dict = {}
    lines = []
    inv_id = 0

    for c in cust.itertuples():
        lam = float(np.clip(1.1 + 0.9 * c.size ** 0.5, 1.2, 3.2))
        for per in periods:
            k = _month_k(per.start_time)
            if k < c.last_k or k > c.first_k:
                continue
            growth = 1 + 0.08 * (24 - k) / 12
            n_inv = rng.poisson(lam * growth)
            steady_recent = (c.status in ("steady", "new", "joined")) and k <= 4
            if steady_recent or k == c.last_k or k == c.first_k:
                n_inv = max(1, n_inv)
            key = (c.segment, k)
            if key not in prob_cache:
                prob_cache[key] = _item_probabilities(
                    items, c.segment, k, per.month)
            p = prob_cache[key]
            if p.sum() == 0:
                continue
            days_in_month = per.days_in_month
            for _ in range(n_inv):
                day = int(rng.integers(1, days_in_month + 1))
                date = pd.Timestamp(per.year, per.month, day)
                if date > REPORT_DATE:
                    date = REPORT_DATE
                n_lines = int(rng.integers(3, 7))
                inv_id += 1
                chosen = rng.choice(len(items), size=n_lines, replace=False, p=p)
                inflation = 1 + 0.03 * (24 - k) / 12
                for j in chosen:
                    it = items.iloc[j]
                    item_name, dept = it["item"], it["department"]
                    price, cost = float(it["price"]), float(it["cost"])
                    base_qty = max(2.0, 780 / price ** 0.8) * 1.15 * c.size
                    qty = max(1, int(round(base_qty * rng.lognormal(0, 0.45))))
                    unit_price = price * c.tier * inflation * rng.uniform(0.97, 1.03)
                    if item_name in CLEARANCE_ITEMS and k <= 9:
                        unit_price *= 0.80
                    unit_cost = cost * inflation * rng.uniform(0.985, 1.015)
                    lines.append((inv_id, date, c.customer, item_name,
                                  dept, qty,
                                  round(qty * unit_price, 2),
                                  round(qty * unit_cost, 2)))

    sales = pd.DataFrame(lines, columns=[
        "_inv", "Invoice Date", "Customer", "Item", "Department", "Quantity",
        "Net Sales", "COGS"])
    sales = sales.sort_values(["Invoice Date", "_inv"], kind="stable")
    sales = sales.reset_index(drop=True)
    # Sequential, chronological invoice numbers.
    codes = pd.factorize(sales["_inv"])[0]
    sales.insert(0, "Invoice No", [f"INV-{100001 + c}" for c in codes])
    sales = sales.drop(columns="_inv")

    # Credit notes: partial returns of ~1% of lines, 5-20 days after sale.
    pool = sales[(sales["Invoice Date"] <= REPORT_DATE - pd.Timedelta(days=21))
                 & (sales["Quantity"] >= 4)]
    pick = pool.sample(n=min(130, len(pool)), random_state=SEED)
    credit_rows = []
    cn = 5000
    for r in pick.to_dict("records"):
        cn += 1
        frac = float(rng.uniform(0.1, 0.5))
        q = max(1, int(round(r["Quantity"] * frac)))
        ratio = q / r["Quantity"]
        credit_rows.append((
            f"CN-{cn}",
            r["Invoice Date"] + pd.Timedelta(days=int(rng.integers(5, 21))),
            r["Customer"], r["Item"], r["Department"],
            -q, round(-r["Net Sales"] * ratio, 2), round(-r["COGS"] * ratio, 2)))
    credit = pd.DataFrame(credit_rows, columns=sales.columns)
    sales = pd.concat([sales, credit], ignore_index=True)
    sales = sales.sort_values(["Invoice Date", "Invoice No"], kind="stable")
    return sales.reset_index(drop=True)


def _build_receivables(rng, cust, sales) -> pd.DataFrame:
    inv = (sales[sales["Net Sales"] > 0]
           .groupby(["Customer", "Invoice No"], sort=False)
           .agg(date=("Invoice Date", "first"), value=("Net Sales", "sum"))
           .reset_index().sort_values("date", ascending=False))
    by_cust = {c: g["value"].to_numpy() for c, g in inv.groupby("Customer")}

    balances = []
    slow = set(rng.choice(cust["customer"], size=int(0.15 * len(cust)),
                          replace=False))
    credit_bal = set(rng.choice(cust.loc[cust["status"] == "steady", "customer"],
                                size=3, replace=False))
    for c in cust.itertuples():
        values = by_cust.get(c.customer)
        if values is None or len(values) == 0:
            balances.append(0.0)
            continue
        if c.customer in credit_bal:
            balances.append(round(-float(rng.uniform(300, 4000)), 2))
            continue
        if c.status == "lost":
            n = 1 if rng.random() < 0.4 else 0
        elif c.status == "lapsing":
            n = int(rng.integers(1, 4)) if rng.random() < 0.6 else 0
        elif c.customer in slow:
            n = int(rng.integers(6, 14))
        elif rng.random() < 0.06:
            n = 0
        else:
            n = int(rng.choice([1, 2, 3, 4, 5], p=[0.10, 0.20, 0.30, 0.25, 0.15]))
        n = min(n, len(values))
        if n == 0:
            balances.append(0.0)
            continue
        full = float(values[: n - 1].sum())
        part = float(values[n - 1]) * float(rng.uniform(0.3, 1.0))
        balances.append(round(full + part, 2))
    return pd.DataFrame({"Customer": cust["customer"],
                         "Closing Balance": balances})


def _build_inventory(rng, items, sales):
    recent = sales[(sales["Invoice Date"] > REPORT_DATE - pd.Timedelta(days=90))
                   & (sales["Quantity"] > 0)]
    daily = recent.groupby("Item")["Quantity"].sum() / 90.0

    lots = []
    n_items = len(items)
    perm = rng.permutation(n_items)
    stockout = set(perm[:5])                      # nothing in stock
    negative = set(perm[5:8])                     # book stock below zero
    missing_in_closing = set(perm[8:11])          # sold, but no stock record
    dead = {j for j in perm[11:17]}               # stock but no recent sales
    expired_budget = 7

    for j, it in enumerate(items.itertuples()):
        if j in stockout or j in missing_in_closing:
            continue
        d = float(daily.get(it.item, 0.0))
        if j in negative:
            lots.append((it.item, it.department, "LOT-NEG-01",
                         -int(rng.integers(3, 40)), it.cost, pd.NaT))
            continue
        if j in dead or d == 0:
            qty = int(rng.integers(40, 300))
        else:
            cover = float(np.clip(rng.lognormal(np.log(45), 0.7), 8, 400))
            qty = max(1, int(round(d * cover)))
        n_lots = int(rng.integers(1, 4)) if qty >= 6 else 1
        cuts = np.sort(rng.dirichlet(np.ones(n_lots)))
        for L in range(n_lots):
            q = max(1, int(round(qty * cuts[L])))
            cost = round(it.cost * rng.uniform(0.97, 1.03), 2)
            if pd.isna(it.shelf):
                exp = pd.NaT
            else:
                if expired_budget > 0 and rng.random() < 0.05:
                    remaining = -int(rng.integers(1, 60))
                    expired_budget -= 1
                else:
                    remaining = int(rng.uniform(0.1, 1.0) * it.shelf)
                    remaining = max(remaining, 2)
                exp = REPORT_DATE + pd.Timedelta(days=remaining)
            if pd.isna(it.shelf):
                received = REPORT_DATE - pd.Timedelta(
                    days=int(rng.integers(5, 200)))
            else:
                received = exp - pd.Timedelta(days=int(it.shelf))
            tag = received.strftime("%y%m")
            lots.append((it.item, it.department, f"LOT-{tag}-{chr(65 + L)}",
                         q, cost, exp))
    inventory = pd.DataFrame(lots, columns=[
        "Item", "Department", "Lot No", "Quantity", "Unit Cost", "Expiry Date"])

    # Opening snapshot: prior month-end, loosely related to closing.
    close_qty = inventory.groupby("Item")["Quantity"].sum()
    rows = []
    skip_new = set(rng.choice(items["item"], size=5, replace=False))
    for it in items.itertuples():
        if it.item in skip_new:
            continue
        base = float(close_qty.get(it.item, rng.integers(0, 80)))
        q = max(0, int(round(base * rng.uniform(0.75, 1.3))))
        rows.append((it.item, it.department, q,
                     round(it.cost * rng.uniform(0.97, 1.03), 2)))
    opening = pd.DataFrame(rows, columns=[
        "Item", "Department", "Quantity", "Unit Cost"])
    return inventory, opening


# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------

def generate_tables() -> dict[str, pd.DataFrame]:
    rng = np.random.default_rng(SEED)
    items = _build_items(rng)
    cust = _build_customers(rng)
    sales = _build_sales(rng, items, cust)
    receivables = _build_receivables(rng, cust, sales)
    inventory, opening = _build_inventory(rng, items, sales)

    customers = cust[["customer", "segment", "account_manager", "city",
                      "state", "terms"]].rename(columns={
        "customer": "Customer", "segment": "Segment",
        "account_manager": "Account Manager", "city": "City",
        "state": "State", "terms": "Credit Terms (Days)"})
    company = pd.DataFrame({
        "Setting": ["Company Name", "Report Date", "Currency",
                    "Fiscal Year Start Month", "Opening Stock Date"],
        "Value": [COMPANY_NAME, REPORT_DATE, "USD", FY_START_MONTH,
                  OPENING_DATE],
    })
    return {"Company": company, "Customers": customers, "Sales": sales,
            "Receivables": receivables, "Inventory": inventory,
            "Opening Inventory": opening}


ABOUT_LINES = [
    ("FinSight sample data", True),
    ("Synthetic data for a Walmart-style US business. Every customer, price, "
     "quantity and balance is randomly generated. None of it is real Walmart "
     "data.", False),
    ("", False),
    ("Sheet", True),
    ("Company: name, report date, currency, fiscal-year start month, "
     "opening-stock date.", False),
    ("Customers: one row per customer with segment, account manager, US city "
     "and state, and credit terms in days.", False),
    ("Sales: one row per invoice line. Credit notes (CN-) carry negative "
     "quantity and value.", False),
    ("Receivables: closing receivable balance per customer at the report date.",
     False),
    ("Inventory: closing stock by lot. Expiry Date is blank for items without "
     "shelf life.", False),
    ("Opening Inventory: stock snapshot at the prior month-end.", False),
    ("", False),
    ("To use your own data, keep the sheet names and column headings exactly "
     "as they appear in this file.", False),
]


def build_sample_workbook() -> bytes:
    tables = generate_tables()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter",
                        datetime_format="yyyy-mm-dd",
                        date_format="yyyy-mm-dd") as xw:
        wb = xw.book
        head = wb.add_format({"bold": True, "font_color": "#FFFFFF",
                              "bg_color": "#1F3A5F", "font_name": "Arial",
                              "font_size": 10, "border": 1})
        bold = wb.add_format({"bold": True, "font_name": "Arial",
                              "font_size": 12})
        plain = wb.add_format({"font_name": "Arial", "font_size": 10,
                               "text_wrap": True, "valign": "top"})

        about = wb.add_worksheet("About")
        xw.sheets["About"] = about
        about.set_column(0, 0, 110)
        for r, (text, is_head) in enumerate(ABOUT_LINES):
            about.write(r, 0, text, bold if is_head else plain)

        widths = {
            "Company": [26, 40], "Customers": [34, 26, 20, 18, 18, 18],
            "Sales": [12, 12, 34, 40, 24, 10, 13, 13],
            "Receivables": [34, 16],
            "Inventory": [40, 24, 14, 10, 11, 12],
            "Opening Inventory": [40, 24, 10, 11],
        }
        for name, df in tables.items():
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for c, col in enumerate(df.columns):
                ws.write(0, c, col, head)
                ws.set_column(c, c, widths[name][c])
            ws.freeze_panes(1, 0)
            if name != "Company":
                ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    return buf.getvalue()


def sample_path() -> Path:
    return Path(__file__).resolve().parent.parent / "sample_data" / SAMPLE_FILE_NAME


def sample_bytes() -> bytes:
    """The bundled file if present, otherwise generated on the fly."""
    p = sample_path()
    if p.exists():
        return p.read_bytes()
    return build_sample_workbook()


if __name__ == "__main__":
    path = sample_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(build_sample_workbook())
    print(f"written {path} ({path.stat().st_size / 1e6:.2f} MB)")
