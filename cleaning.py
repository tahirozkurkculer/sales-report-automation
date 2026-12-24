"""Read order files and split their rows into sales lines and rows to review.

Rules:
    - Nothing is dropped silently. Every row that is left out, or counted with
      a doubt, is returned as an Issue with its file, row number and reason.
    - A row is a duplicate only if all of its fields are identical to an
      earlier row. The first copy is counted.
    - Customers are identified by e-mail only. Equal names are never merged.
    - A negative quantity is a return and lowers the revenue.
    - Values that can be read in two ways are not guessed. Dates such as
      05/12/2026 follow the setting, and a file that does not confirm the
      setting is reported.
"""

from __future__ import annotations

import csv
import datetime as dt
import os
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

from openpyxl import load_workbook

COLUMNS = ("order_id", "date", "customer", "email", "product", "quantity", "unit_price")
EMAIL = re.compile(r"[^@\s]+@[^@\s]+\.[^@\s]+")


@dataclass(frozen=True)
class Settings:
    date_order: str = "dmy"  # meaning of 05/12/2026: "dmy" or "mdy"
    decimal_mark: str = "."  # "." for 1,250.50 and "," for 1.250,50
    currency: str = "$"
    encoding: str = "utf-8-sig"


@dataclass(frozen=True)
class Row:
    source: str
    number: int  # row number as shown in Excel
    values: dict[str, Any]


@dataclass(frozen=True)
class Sale:
    row: Row
    order_id: str
    date: dt.date
    customer: str
    email: str | None  # None when missing or not valid
    product: str
    quantity: int
    unit_price: Decimal

    @property
    def total(self) -> Decimal:
        return self.quantity * self.unit_price


@dataclass(frozen=True)
class Issue:
    row: Row
    counted: bool
    reason: str


def text(value: Any) -> str:
    """Cell value as text with surrounding and repeated spaces removed."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # Excel stores order number 1001 as 1001.0
    return " ".join(str(value).split())


def product_key(name: str) -> str:
    """Key that ignores upper and lower case, including the Turkish i letters."""
    return name.translate(str.maketrans("İIı", "iii")).lower()


def parse_date(value: Any, settings: Settings) -> dt.date:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    raw = text(value)
    if re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", raw):
        year, month, day = map(int, raw.split("-"))
    elif re.fullmatch(r"\d{1,2}([./-])\d{1,2}\1\d{4}", raw):
        first, second, year = map(int, re.split(r"[./-]", raw))
        day, month = (first, second) if settings.date_order == "dmy" else (second, first)
    else:
        raise ValueError(f"Date not recognised: {raw}")
    try:
        return dt.date(year, month, day)
    except ValueError:
        raise ValueError(f"Date does not exist: {raw}") from None


def parse_price(value: Any, settings: Settings) -> Decimal:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        price = Decimal(str(value))
    else:
        raw = text(value)
        number = raw.replace(settings.currency, "").strip() if settings.currency else raw
        group, mark = (",", r"\.") if settings.decimal_mark == "." else (r"\.", ",")
        if not re.fullmatch(rf"-?(\d+|\d{{1,3}}({group}\d{{3}})+)({mark}\d+)?", number):
            raise ValueError(f"Price not recognised: {raw}")
        number = number.replace("," if settings.decimal_mark == "." else ".", "")
        price = Decimal(number.replace(",", "."))
    if not price.is_finite() or price < 0:
        raise ValueError(f"Price is not valid: {text(value)}")
    return price


def parse_quantity(value: Any) -> int:
    try:
        number = Decimal(text(value))
    except InvalidOperation:
        raise ValueError(f"Quantity not recognised: {text(value)}") from None
    if not number.is_finite() or number != number.to_integral_value():
        raise ValueError(f"Quantity is not a whole number: {text(value)}")
    if number == 0:
        raise ValueError("Quantity is zero")
    return int(number)


def read_file(path: str, settings: Settings) -> list[Row]:
    """Read a .csv or .xlsx file (first sheet). Empty rows are skipped."""
    name = os.path.basename(path)
    extension = os.path.splitext(path)[1].lower()
    if extension == ".csv":
        with open(path, encoding=settings.encoding, newline="") as f:
            header = f.readline()
            f.seek(0)
            delimiter = max(",;\t", key=header.count)
            table = [list(r) for r in csv.reader(f, delimiter=delimiter)]
    elif extension == ".xlsx":
        workbook = load_workbook(path, read_only=True, data_only=True)
        table = [list(r) for r in workbook.worksheets[0].iter_rows(values_only=True)]
        workbook.close()
    else:
        raise ValueError(f"{name}: only .csv and .xlsx files are supported")

    header = [text(h).lower().replace(" ", "_") for h in table[0]] if table else []
    missing = [c for c in COLUMNS if c not in header]
    if missing:
        raise ValueError(f"{name}: missing columns: {', '.join(missing)}")
    position = {c: header.index(c) for c in COLUMNS}
    rows = []
    for number, cells in enumerate(table[1:], start=2):
        if any(text(c) for c in cells):
            values = {c: cells[i] if i < len(cells) else None for c, i in position.items()}
            rows.append(Row(name, number, values))
    return rows


def parse_row(row: Row, settings: Settings) -> Sale:
    """Turn a raw row into a Sale. Raises ValueError listing every problem."""
    parsers = {
        "order_id": text,
        "date": lambda v: parse_date(v, settings),
        "product": text,
        "quantity": parse_quantity,
        "unit_price": lambda v: parse_price(v, settings),
    }
    parsed, problems = {}, []
    for column, parse in parsers.items():
        if not text(row.values[column]):
            problems.append(f"Missing {column.replace('_', ' ')}")
            continue
        try:
            parsed[column] = parse(row.values[column])
        except ValueError as exc:
            problems.append(str(exc))
    if problems:
        raise ValueError("; ".join(problems))
    email = text(row.values["email"]).lower()
    return Sale(
        row=row,
        customer=text(row.values["customer"]),
        email=email if EMAIL.fullmatch(email) else None,
        **parsed,
    )


def date_warnings(rows: Iterable[Row], settings: Settings) -> list[str]:
    """One warning per file whose dates may have been read in the wrong order.

    05/12/2026 is valid as day/month and as month/day. 25/12/2026 is not, so
    one such date shows which order the file uses.
    """
    names = {"dmy": "day/month", "mdy": "month/day"}
    other = "mdy" if settings.date_order == "dmy" else "dmy"
    found: dict[str, set[str]] = {}
    for row in rows:
        value = row.values["date"]
        match = re.fullmatch(r"(\d{1,2})([./-])(\d{1,2})\2(\d{4})", value and text(value) or "")
        if not match:
            continue
        fits = {}
        for order in names:
            try:
                fits[order] = parse_date(value, Settings(date_order=order))
            except ValueError:
                pass
        kinds = found.setdefault(row.source, set())
        if len(fits) == 1:
            kinds.update(fits)
        elif len(set(fits.values())) == 2:
            kinds.add("unclear")
    warnings = []
    for source, kinds in found.items():
        if "unclear" not in kinds:
            continue
        if other in kinds:
            warnings.append(f"{source}: some dates only fit {names[other]}, but unclear dates were read as "
                            f"{names[settings.date_order]}. Please check.")
        elif settings.date_order not in kinds:
            warnings.append(f"{source}: dates can be read two ways and were read as "
                            f"{names[settings.date_order]}. Please confirm.")
    return warnings


def clean(rows: Iterable[Row], settings: Settings) -> tuple[list[Sale], list[Issue]]:
    sales: list[Sale] = []
    issues: list[Issue] = []
    seen: dict[tuple, Row] = {}
    lines: dict[tuple, Row] = {}
    for row in rows:
        try:
            sale = parse_row(row, settings)
        except ValueError as exc:
            issues.append(Issue(row, False, str(exc)))
            continue

        raw_email = text(row.values["email"])
        identity = (sale.order_id, sale.date, sale.customer, raw_email, sale.product, sale.quantity, sale.unit_price)
        if identity in seen:
            first = seen[identity]
            issues.append(Issue(row, False, f"Duplicate of {first.source} row {first.number}"))
            continue
        seen[identity] = row

        # Same order and product but not identical: could be a real second
        # line, so it is counted and reported. Returns are expected to repeat.
        line = (sale.order_id, product_key(sale.product), sale.quantity > 0)
        if line in lines:
            first = lines[line]
            issues.append(Issue(row, True, f"Possible duplicate of {first.source} row {first.number}: details differ"))
        else:
            lines[line] = row
        if sale.email is None:
            issues.append(Issue(row, True, f"E-mail not valid: {raw_email}" if raw_email else "Missing e-mail"))
        sales.append(sale)
    return sales, issues
