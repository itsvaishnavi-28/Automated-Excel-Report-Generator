"""
data_generator.py
Generates realistic sample business data for the report.
"""

import random
from datetime import datetime, timedelta


PRODUCTS = [
    ("Laptop Pro X1",   "Electronics", 0.28),
    ("Wireless Headset","Electronics", 0.42),
    ("Office Chair",    "Furniture",   0.35),
    ("Standing Desk",   "Furniture",   0.31),
    ("Monitor 27\"",    "Electronics", 0.38),
    ("Keyboard MX",     "Accessories", 0.55),
    ("USB-C Hub",       "Accessories", 0.60),
    ("Webcam HD",       "Electronics", 0.45),
]

REGIONS    = ["North", "South", "East", "West", "Central"]
REPS       = ["Alice Johnson", "Bob Kumar", "Clara Mendes", "David Park",
               "Eva Rossi", "Frank Liu", "Grace Okafor", "Henry Shah"]
STATUSES   = ["Completed", "Completed", "Completed", "Pending", "Cancelled"]


def _rand_date(year=2024, month_range=(1, 12)):
    m = random.randint(*month_range)
    d = random.randint(1, 28)
    return datetime(year, m, d)


def generate_sales(n=120, seed=42):
    random.seed(seed)
    sales = []
    for i in range(1, n + 1):
        prod, cat, margin = random.choice(PRODUCTS)
        qty        = random.randint(1, 50)
        unit_price = round(random.uniform(20, 2000), 2)
        discount   = round(random.choice([0, 0.05, 0.10, 0.15, 0.20]), 2)
        sales.append({
            "order_id":    f"ORD-{10000+i}",
            "date":        _rand_date(),
            "salesperson": random.choice(REPS),
            "region":      random.choice(REGIONS),
            "product":     prod,
            "category":    cat,
            "qty":         qty,
            "unit_price":  unit_price,
            "discount":    discount,
            "revenue":     round(qty * unit_price * (1 - discount), 2),
            "status":      random.choice(STATUSES),
            "margin":      margin,
        })
    return sales


def generate_monthly_summary(sales):
    from collections import defaultdict
    monthly = defaultdict(lambda: {"revenue": 0.0, "units": 0})
    months_order = ["Jan","Feb","Mar","Apr","May","Jun",
                    "Jul","Aug","Sep","Oct","Nov","Dec"]
    for s in sales:
        m = s["date"].strftime("%b")
        monthly[m]["revenue"] += s["revenue"]
        monthly[m]["units"]   += s["qty"]

    result = []
    prev_rev = None
    for m in months_order:
        if m not in monthly:
            continue
        rev = round(monthly[m]["revenue"], 2)
        growth = round((rev - prev_rev) / prev_rev, 4) if prev_rev else 0.0
        result.append({"month": m, "revenue": rev,
                        "units": monthly[m]["units"], "growth": growth})
        prev_rev = rev
    return result


def generate_product_summary(sales):
    from collections import defaultdict
    prod_data = defaultdict(lambda: {"units": 0, "revenue": 0.0,
                                     "category": "", "margin": 0.0})
    for s in sales:
        p = s["product"]
        prod_data[p]["units"]    += s["qty"]
        prod_data[p]["revenue"]  += s["revenue"]
        prod_data[p]["category"]  = s["category"]
        prod_data[p]["margin"]    = s["margin"]

    ranked = sorted(prod_data.items(), key=lambda x: x[1]["revenue"], reverse=True)
    return [
        {"name": name, "category": v["category"],
         "units": v["units"], "revenue": round(v["revenue"], 2),
         "margin": v["margin"], "rank": idx + 1}
        for idx, (name, v) in enumerate(ranked)
    ]


def generate_regional_summary(sales):
    from collections import defaultdict
    reg_data = defaultdict(lambda: {"reps": set(), "revenue": 0.0,
                                    "highest": 0.0})
    for s in sales:
        r = s["region"]
        reg_data[r]["reps"].add(s["salesperson"])
        reg_data[r]["revenue"] += s["revenue"]
        if s["revenue"] > reg_data[r]["highest"]:
            reg_data[r]["highest"] = s["revenue"]

    total_rev = sum(v["revenue"] for v in reg_data.values())
    result = []
    for region, v in sorted(reg_data.items()):
        result.append({
            "region":  region,
            "reps":    len(v["reps"]),
            "revenue": round(v["revenue"], 2),
            "highest": round(v["highest"], 2),
            "target":  round(total_rev / len(reg_data) * 1.1, 2),
        })
    return result


def build_report_data(n_sales=120, seed=42):
    sales   = generate_sales(n_sales, seed)
    monthly = generate_monthly_summary(sales)
    products= generate_product_summary(sales)
    regions = generate_regional_summary(sales)

    total_rev = sum(s["revenue"] for s in sales)
    total_units = sum(s["qty"] for s in sales)
    completed = [s for s in sales if s["status"] == "Completed"]
    cancelled = [s for s in sales if s["status"] == "Cancelled"]

    return {
        "period": "FY 2024",
        "kpis": {
            "total_revenue":   round(total_rev, 2),
            "units_sold":      total_units,
            "avg_order_value": round(total_rev / len(sales), 2),
            "net_profit":      round(total_rev * 0.22, 2),
            "customers":       len(set(s["salesperson"] for s in sales)),
            "return_rate":     round(len(cancelled) / len(sales), 4),
        },
        "targets": {
            "revenue":     round(total_rev * 1.15, 2),
            "units":       int(total_units * 1.10),
            "profit":      round(total_rev * 0.25, 2),
            "aov":         round(total_rev / len(sales) * 1.05, 2),
            "customers":   10,
            "return_rate": 0.05,
        },
        "monthly_summary": monthly,
        "sales":    sales,
        "products": products,
        "regions":  regions,
    }
