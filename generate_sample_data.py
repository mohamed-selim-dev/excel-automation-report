"""
Creates 3 deliberately messy sales files (one per branch) in ./input
so the automation can be demonstrated without real client data.
Problems included on purpose: different column names, extra spaces,
mixed date formats, duplicates, empty rows and text in number columns.
"""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(7)
OUT = Path(__file__).parent / "input"
OUT.mkdir(exist_ok=True)

PRODUCTS = {"Laptop": 18500, "Monitor": 4200, "Keyboard": 650, "Mouse": 350, "Headset": 1200}
REPS = ["Ahmed", "Sara", "Omar", "Mona", "Youssef"]


def rows(n):
    start = date(2026, 9, 1)
    for _ in range(n):
        product = random.choice(list(PRODUCTS))
        yield {
            "date": start + timedelta(days=random.randint(0, 90)),
            "product": product,
            "qty": random.randint(1, 5),
            "price": PRODUCTS[product],
            "rep": random.choice(REPS),
        }


# Branch 1: clean-ish Excel, English headers
cairo = pd.DataFrame(rows(60))
cairo.columns = ["Date", "Product", "Quantity", "Unit Price", "Sales Rep"]
cairo = pd.concat([cairo, cairo.sample(4, random_state=1)])  # duplicates
cairo.to_excel(OUT / "cairo_branch.xlsx", index=False)

# Branch 2: different headers, extra spaces, dates as text dd/mm/yyyy
alex = pd.DataFrame(rows(45))
alex["date"] = alex["date"].apply(lambda d: d.strftime("%d/%m/%Y"))
alex["product"] = alex["product"].apply(lambda p: f"  {p.lower()} ")
alex.columns = ["order date", "item", "qty", "price", "salesman"]
empty = pd.DataFrame([[None] * 5] * 3, columns=alex.columns)
pd.concat([alex, empty]).to_excel(OUT / "alex_branch.xlsx", index=False)

# Branch 3: CSV, prices with "EGP" text
giza = pd.DataFrame(rows(50))
giza["price"] = giza["price"].apply(lambda p: f"{p:,} EGP")
giza.columns = ["Date", "Product Name", "Qty", "Price", "Rep"]
giza.to_csv(OUT / "giza_branch.csv", index=False)

print("Sample files created in", OUT)
