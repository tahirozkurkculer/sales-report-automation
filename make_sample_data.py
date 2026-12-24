"""Create the invented sample orders in sample_data/. The result is always the same."""

import csv
import datetime as dt
import os
import random

from openpyxl import Workbook

HEADER = ["order_id", "date", "customer", "email", "product", "quantity", "unit_price"]
PRODUCTS = [("Ceramic Mug", 14.50), ("Notebook A5", 9.90), ("Desk Lamp", 39.00), ("Water Bottle", 22.00),
            ("Canvas Bag", 18.75), ("Pen Set", 12.00), ("Wall Calendar", 16.40), ("Phone Stand", 24.90)]
FIRST = "Emma Liam Olivia Noah Sofia Lucas Mia Ethan Ella Leo Ava Jack Chloe Ryan Nora Adam".split()
LAST = "Baker Carter Davis Evans Foster Green Hughes Irving".split()


def make_orders(rng, first_id, count, people):
    rows = []
    for order_id in range(first_id, first_id + count):
        day = dt.date(2026, 1, 1) + dt.timedelta(days=int(rng.triangular(0, 333, 300)))
        name, email = rng.choice(people)
        for product, price in rng.sample(PRODUCTS, rng.choice([1, 1, 1, 2, 2, 3])):
            rows.append([order_id, day, name, email, product, rng.choice([1, 1, 1, 2, 2, 3]), price])
    return sorted(rows, key=lambda r: (r[1], r[0]))


def main():
    rng = random.Random(7)
    people = [(f"{f} {l}", f"{f}.{l}@example.com".lower()) for f in FIRST for l in rng.sample(LAST, 3)]
    people.append(("Emma Baker", "emma.b@example.com"))  # same name, another person
    people.append(("Emma Baker", "emma.baker@example.com"))
    web, shop = make_orders(rng, 1001, 180, people), make_orders(rng, 5001, 90, people)

    # Problems that real order files have
    web[20][1] = None
    web[45][6] = None
    web[70][3] = ""
    web[95][3] = "not-an-email"
    web[110][4] = web[110][4].upper()
    web[130][5] = 0
    web[150][1] = "2026-02-30"
    web[170][6] = "24,90"
    for i in (60, 100, 140):  # returns
        web.append([web[i][0], web[i][1] + dt.timedelta(days=6), *web[i][2:5], -1, web[i][6]])
    web += [list(web[i]) for i in (15, 80, 160)]  # identical copies
    changed = list(web[90])
    changed[5] += 1
    web.append(changed)  # same order and product, other quantity
    shop.append(list(web[30]))  # the same row in both files
    shop[25][4] = None

    folder = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_data")
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, "web_orders.csv"), "w", encoding="utf-8", newline="") as f:
        out = csv.writer(f)
        out.writerow(HEADER)
        for i, row in enumerate(web):
            day, price = row[1], row[6]
            if isinstance(day, dt.date):
                day = f"{day:%d/%m/%Y}" if i % 3 else day.isoformat()
            if isinstance(price, float):
                price = f"${price:.2f}" if i % 4 else f"{price:.2f}"
            out.writerow([row[0], day, *row[2:6], price])
    wb = Workbook()
    ws = wb.active
    ws.append(HEADER)
    for row in shop:
        ws.append(row)
    for cell in ws["B"][1:]:
        cell.number_format = "yyyy-mm-dd"
    for col, width in zip("ABCDEFG", (10, 12, 20, 30, 18, 10, 12)):
        ws.column_dimensions[col].width = width
    wb.save(os.path.join(folder, "shop_orders.xlsx"))


if __name__ == "__main__":
    main()
