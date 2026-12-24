"""Combine order files, clean them and create an Excel sales report.

Usage:
    python sales_report.py orders.csv more_orders.xlsx --out reports/sales_report.xlsx
"""

from __future__ import annotations

import argparse
import os
import sys
from collections import Counter, defaultdict
from decimal import Decimal
from typing import Any

import xlsxwriter

from cleaning import COLUMNS, Issue, Sale, Settings, clean, date_warnings, product_key, read_file, text

NAVY = "#1F3A5F"
NO_EMAIL = "(no valid e-mail)"


def month_range(first: str, last: str) -> list[str]:
    """All months from first to last, so months without sales are shown too."""
    year, month = map(int, first.split("-"))
    months = []
    while f"{year}-{month:02d}" <= last:
        months.append(f"{year}-{month:02d}")
        year, month = (year, month + 1) if month < 12 else (year + 1, 1)
    return months


def summarise(sales: list[Sale]) -> dict[str, list[tuple]]:
    """Group the sales by month, product and customer."""
    months, products, customers = defaultdict(list), defaultdict(list), defaultdict(list)
    for sale in sales:
        months[f"{sale.date:%Y-%m}"].append(sale)
        products[product_key(sale.product)].append(sale)
        customers[sale.email or NO_EMAIL].append(sale)

    def split(group: list[Sale]) -> tuple[Decimal, Decimal, Decimal]:
        gross = sum((s.total for s in group if s.quantity > 0), Decimal(0))
        returns = sum((s.total for s in group if s.quantity < 0), Decimal(0))
        return gross, returns, gross + returns

    def orders(group: list[Sale]) -> int:
        return len({s.order_id for s in group if s.quantity > 0})

    by_month = [
        (m, orders(months.get(m, [])), *split(months.get(m, []))) for m in month_range(min(months), max(months))
    ]
    by_product = [
        (
            Counter(s.product for s in g).most_common(1)[0][0],
            sum(s.quantity for s in g if s.quantity > 0),
            -sum(s.quantity for s in g if s.quantity < 0),
            split(g)[2],
        )
        for g in products.values()
    ]
    by_customer = [
        (
            email,
            "" if email == NO_EMAIL else Counter(s.customer for s in g).most_common(1)[0][0],
            orders(g),
            split(g)[2],
            max(s.date for s in g),
        )
        for email, g in customers.items()
    ]
    by_product.sort(key=lambda r: (-r[3], r[0]))
    by_customer.sort(key=lambda r: (-r[3], r[0]))
    return {"months": by_month, "products": by_product, "customers": by_customer}


def write_report(path: str, n_rows: int, sales: list[Sale], issues: list[Issue], settings: Settings,
                 warnings: list[str]) -> None:
    data = summarise(sales)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb = xlsxwriter.Workbook(path)
    base = {"font_name": "Arial", "font_size": 10}
    symbol = settings.currency.replace('"', "")
    money_code = f'"{symbol}"#,##0.00;[Red]-"{symbol}"#,##0.00'

    def style(**extra: Any):
        return wb.add_format({**base, **extra})

    formats = {
        "text": style(align="left"),
        "wrap": style(align="left", text_wrap=True),
        "int": style(align="right", num_format="#,##0"),
        "money": style(align="right", num_format=money_code),
        "date": style(align="right", num_format="yyyy-mm-dd"),
    }
    title, muted = style(bold=True, font_size=16), style(font_color="#595959")
    head = {"bold": True, "font_color": "white", "bg_color": NAVY, "valign": "vcenter", "text_wrap": True}
    head_left, head_right = style(**head), style(**head, align="right")
    total_formats = {
        kind: style(bold=True, top=1, num_format=code)
        for kind, code in (("text", "General"), ("int", "#,##0"), ("money", money_code))
    }

    def put(ws, row: int, col: int, value: Any, kind: str) -> None:
        fmt = formats[kind]
        if value is None or value == "":
            ws.write_blank(row, col, None, fmt)
        elif kind in ("text", "wrap"):
            ws.write_string(row, col, str(value), fmt)  # never read as a formula
        elif kind == "date":
            ws.write_datetime(row, col, value, fmt)
        else:
            ws.write_number(row, col, value, fmt)

    def table(ws, name: str, note: str, columns: list[tuple[str, int, str]], rows: list[tuple], totals=()) -> None:
        ws.hide_gridlines(2)
        ws.write(0, 0, name, title)
        ws.write(1, 0, note, muted)
        for c, (label, width, kind) in enumerate(columns):
            ws.set_column(c, c, width)
            ws.write(3, c, label, head_left if kind in ("text", "wrap") else head_right)
        ws.set_row(3, 22)
        for r, row in enumerate(rows, start=4):
            for c, value in enumerate(row):
                put(ws, r, c, value, columns[c][2])
        if totals:
            end = 4 + len(rows)
            ws.write(end, 0, "Total", total_formats["text"])
            for c in range(1, len(columns)):
                kind = columns[c][2]
                if c in totals:
                    letter = "ABCDEFGHIJ"[c]
                    ws.write_formula(end, c, f"=SUM({letter}5:{letter}{end})", total_formats[kind],
                                     sum(row[c] for row in rows))
                else:
                    ws.write_blank(end, c, None, total_formats["text"])
        if rows:
            ws.autofilter(3, 0, 3 + len(rows), len(columns) - 1)
        ws.freeze_panes(4, 0)
        ws.set_landscape()
        ws.fit_to_pages(1, 0)
        ws.repeat_rows(3)

    summary = wb.add_worksheet("Summary")
    months_ws, products_ws, customers_ws, review_ws, sales_ws = (
        wb.add_worksheet(n) for n in ("Monthly", "Products", "Customers", "Review", "Sales lines")
    )
    table(months_ws, "Sales by month", "An order is counted in the month of its sale. Returns count in their own month.",
          [("Month", 12, "text"), ("Orders", 10, "int"), ("Sales", 16, "money"), ("Returns", 16, "money"),
           ("Net sales", 16, "money")], data["months"], totals=(2, 3, 4))
    table(products_ws, "Sales by product", "Highest net sales first. Names that differ only in upper and lower case are one product.",
          [("Product", 34, "text"), ("Units sold", 12, "int"), ("Units returned", 15, "int"), ("Net sales", 16, "money")],
          data["products"], totals=(1, 2, 3))
    table(customers_ws, "Sales by customer", "Customers are identified by e-mail only, never by name.",
          [("E-mail", 34, "text"), ("Name", 26, "text"), ("Orders", 10, "int"), ("Net sales", 16, "money"),
           ("Last activity", 14, "date")], data["customers"], totals=(3,))
    table(review_ws, "Rows to review", "Every row that was left out, or counted with a doubt. Values are shown as in the file.",
          [("Reason", 50, "wrap"), ("In totals", 10, "text"), ("File", 20, "text"), ("Row", 8, "text")]
          + [(c.replace("_", " ").capitalize(), w, "text") for c, w in zip(COLUMNS, (10, 13, 18, 28, 22, 10, 12))],
          [(i.reason, "Yes" if i.counted else "No", i.row.source, i.row.number,
            *(text(i.row.values[c])[:10] if c == "date" and hasattr(i.row.values[c], "year") else text(i.row.values[c])
              for c in COLUMNS)) for i in sorted(issues, key=lambda i: i.counted)])
    table(sales_ws, "Sales lines", "Cleaned rows behind all totals.",
          [("Order", 10, "text"), ("Date", 13, "date"), ("Customer", 22, "text"), ("E-mail", 32, "text"),
           ("Product", 28, "text"), ("Quantity", 10, "int"), ("Unit price", 13, "money"), ("Total", 14, "money"),
           ("File", 20, "text"), ("Row", 7, "int")],
          [(s.order_id, s.date, s.customer, s.email, s.product, s.quantity, s.unit_price, s.total, s.row.source,
            s.row.number) for s in sorted(sales, key=lambda s: (s.date, s.order_id))])

    # Summary
    n_months, n_products, n_customers = (len(data[k]) for k in ("months", "products", "customers"))
    gross, returns, net = (sum(row[i] for row in data["months"]) for i in (2, 3, 4))
    duplicates = sum(1 for i in issues if i.reason.startswith("Duplicate"))
    excluded = sum(1 for i in issues if not i.counted) - duplicates
    doubtful = len({(i.row.source, i.row.number) for i in issues if i.counted})
    dates = [s.date for s in sales]
    summary.hide_gridlines(2)
    summary.set_column(0, 0, 30)
    summary.set_column(1, 1, 16)
    summary.set_column(2, 2, 4)
    summary.set_column(3, 3, 34)
    summary.set_column(4, 4, 12)
    summary.write(0, 0, "Sales report", title)
    summary.write(1, 0, f"{min(dates):%Y-%m-%d} to {max(dates):%Y-%m-%d}", muted)
    for col, label in ((0, "Overview"), (3, "Data quality")):
        summary.write(3, col, label, head_left)
        summary.write_blank(3, col + 1, None, head_left)
    last_month = 4 + n_months
    orders = len({s.order_id for s in sales if s.quantity > 0})
    known = sum(1 for c in data["customers"] if c[0] != NO_EMAIL)
    left = [
        ("Sales", f"=Monthly!C{last_month + 1}", gross, "money"),
        ("Returns", f"=Monthly!D{last_month + 1}", returns, "money"),
        ("Net sales", "=B5+B6", net, "money"),
        ("Orders", None, orders, "int"),
        ("Average sales per order", "=B5/B8" if orders else None, gross / orders if orders else 0, "money"),
        ("Customers with e-mail", None, known, "int"),
    ]
    right = [
        ("Rows read", None, n_rows, "int"),
        ("Rows in totals", "=E5-E7-E8", len(sales), "int"),
        ("Duplicates left out", None, duplicates, "int"),
        ("Incomplete or unclear, left out", None, excluded, "int"),
        ("In totals, but please check", None, doubtful, "int"),
        ("Totals agree on all sheets", f"=IF(AND(ROUND(Products!D{5 + n_products}-B7,2)=0,"
         f"ROUND(Customers!D{5 + n_customers}-B7,2)=0),\"Yes\",\"No\")", "Yes", "text"),
    ]
    for col, block in ((0, left), (3, right)):
        for r, (label, formula, value, kind) in enumerate(block, start=4):
            summary.write(r, col, label, formats["text"])
            fmt = style(align="right") if kind == "text" else formats[kind]
            if formula:
                summary.write_formula(r, col + 1, formula, fmt, value)
            else:
                summary.write_number(r, col + 1, value, fmt)

    warning = style(bold=True, font_color="#C00000")
    first_chart = 12 + len(warnings)
    for r, message in enumerate(warnings, start=11):
        summary.write_string(r, 0, message, warning)

    font = {"name": "Arial", "size": 9}

    def chart(kind: str, name: str, sheet: str, last: int, value_col: int, cell: str) -> None:
        c = wb.add_chart({"type": kind})
        c.add_series({"name": "Net sales", "categories": [sheet, 4, 0, last, 0],
                      "values": [sheet, 4, value_col, last, value_col], "fill": {"color": NAVY}, "gap": 60})
        c.set_title({"name": name, "name_font": {"name": "Arial", "size": 12}, "overlay": False})
        c.set_legend({"none": True})
        values = {"num_font": font, "num_format": f'"{symbol}"#,##0', "major_gridlines": {"visible": True, "line": {"color": "#E3E3E3"}}}
        labels = {"num_font": font, "label_position": "low"}
        if kind == "bar":
            c.set_y_axis({**labels, "reverse": True})
            c.set_x_axis({**values, "label_position": "high"})
        else:
            c.set_x_axis(labels)
            c.set_y_axis(values)
        c.set_size({"width": 700, "height": 270})
        summary.insert_chart(cell, c)

    chart("column", "Net sales by month", "Monthly", 3 + n_months, 4, f"A{first_chart + bool(warnings)}")
    chart("bar", "Top products by net sales", "Products", 3 + min(n_products, 8), 3, f"A{first_chart + bool(warnings) + 15}")
    summary.fit_to_pages(1, 1)
    wb.close()


def build(paths: list[str], out: str, settings: Settings) -> tuple[int, list[Sale], list[Issue], list[str]]:
    if os.path.abspath(out) in {os.path.abspath(p) for p in paths}:
        raise ValueError("The report would overwrite an input file. Choose another --out.")
    rows = [row for path in paths for row in read_file(path, settings)]
    sales, issues = clean(rows, settings)
    if not sales:
        raise ValueError("No usable rows found. Check the columns and the --dates and --decimal options.")
    warnings = date_warnings(rows, settings)
    write_report(out, len(rows), sales, issues, settings, warnings)
    return len(rows), sales, issues, warnings


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Create an Excel sales report from order files.")
    p.add_argument("files", nargs="+", help=".csv or .xlsx files")
    p.add_argument("--out", default=os.path.join("reports", "sales_report.xlsx"))
    p.add_argument("--dates", choices=("dmy", "mdy"), default="dmy", help="how to read 05/12/2026 (default: dmy)")
    p.add_argument("--decimal", choices=(".", ","), default=".", help="decimal mark in prices (default: .)")
    p.add_argument("--currency", default="$", help="currency symbol (default: $)")
    p.add_argument("--encoding", default="utf-8-sig", help="CSV encoding (default: utf-8)")
    a = p.parse_args(argv)
    try:
        n, sales, issues, warnings = build(a.files, a.out, Settings(a.dates, a.decimal, a.currency, a.encoding))
    except (OSError, ValueError, LookupError, xlsxwriter.exceptions.XlsxWriterException) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(f"Saved {a.out}: {n} rows read, {len(sales)} in totals, {n - len(sales)} left out, "
          f"{sum(i.counted for i in issues)} notes to check")
    for message in warnings:
        print(f"Warning: {message}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
