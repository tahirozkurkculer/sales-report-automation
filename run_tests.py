"""Offline tests: python run_tests.py"""

import datetime as dt
import os
import tempfile
import unittest
from decimal import Decimal

from openpyxl import Workbook, load_workbook

from cleaning import COLUMNS, Row, Settings, clean, date_warnings, parse_date, parse_price, read_file
from sales_report import NO_EMAIL, build, main, summarise

DMY = Settings()
GOOD = (1001, "03.12.2026", "Emma B", "emma@example.com", "Mug", 2, "15.00")


def run(*rows, settings=DMY):
    return clean([Row("t.csv", i, dict(zip(COLUMNS, r))) for i, r in enumerate(rows, 2)], settings)


def changed(**values):
    return tuple({**dict(zip(COLUMNS, GOOD)), **values}.values())


class Duplicates(unittest.TestCase):
    def test_identical_row_is_counted_once_and_reported(self):
        sales, issues = run(GOOD, GOOD)
        self.assertEqual(len(sales), 1)
        self.assertEqual([(i.counted, i.reason) for i in issues], [(False, "Duplicate of t.csv row 2")])

    def test_same_values_in_another_format_are_identical(self):
        sales, _ = run(GOOD, changed(date=dt.datetime(2026, 12, 3), order_id=1001.0, unit_price=15))
        self.assertEqual(len(sales), 1)

    def test_any_difference_is_counted_and_reported(self):
        for difference in ({"quantity": 3}, {"customer": "Emma Baker"}, {"email": "other@example.com"}, {"product": "MUG"}):
            sales, issues = run(GOOD, changed(**difference))
            self.assertEqual(len(sales), 2, difference)
            self.assertTrue(issues[0].counted)

    def test_two_products_in_one_order_are_normal(self):
        sales, issues = run(GOOD, changed(product="Lamp"))
        self.assertEqual((len(sales), issues), (2, []))
        self.assertEqual(summarise(sales)["months"][0][1], 1)  # one order


class Customers(unittest.TestCase):
    def test_same_name_with_two_emails_is_two_customers(self):
        sales, _ = run(GOOD, changed(order_id=1002, email="emma.b@example.com"))
        self.assertEqual(len(summarise(sales)["customers"]), 2)

    def test_same_email_is_one_customer(self):
        sales, _ = run(GOOD, changed(order_id=1002, customer="EMMA", email=" Emma@Example.com "))
        self.assertEqual(len(summarise(sales)["customers"]), 1)

    def test_missing_email_is_counted_but_not_matched_by_name(self):
        sales, issues = run(GOOD, changed(order_id=1002, email=""), changed(order_id=1003, email="emma"))
        self.assertEqual({c[0] for c in summarise(sales)["customers"]}, {"emma@example.com", NO_EMAIL})
        self.assertEqual([i.reason for i in issues], ["Missing e-mail", "E-mail not valid: emma"])
        self.assertTrue(all(i.counted for i in issues))


class Values(unittest.TestCase):
    def test_return_lowers_revenue(self):
        sales, issues = run(GOOD, changed(quantity=-1))
        self.assertEqual(sum(s.total for s in sales), Decimal("15.00"))
        self.assertEqual(issues, [])

    def test_incomplete_or_invalid_rows_are_left_out(self):
        cases = {"date": None, "unit_price": "", "product": " ", "order_id": None, "quantity": 0}
        for column, value in cases.items():
            sales, issues = run(changed(**{column: value}))
            self.assertEqual((len(sales), len(issues), issues[0].counted), (0, 1, False), column)

    def test_all_problems_of_a_row_are_listed(self):
        _, issues = run(changed(date=None, quantity="two"))
        self.assertEqual(issues[0].reason, "Missing date; Quantity not recognised: two")

    def test_date_order_comes_from_the_setting(self):
        self.assertEqual(parse_date("05/12/2026", DMY), dt.date(2026, 12, 5))
        self.assertEqual(parse_date("05/12/2026", Settings(date_order="mdy")), dt.date(2026, 5, 12))
        self.assertEqual(parse_date("2026-12-05", Settings(date_order="mdy")), dt.date(2026, 12, 5))
        for bad in ("2026-02-30", "13/13/2026", "05/12/26", "soon"):
            with self.assertRaises(ValueError):
                parse_date(bad, DMY)

    def test_unclear_date_order_is_reported_once_per_file(self):
        def warn(*dates, settings=DMY):
            return date_warnings([Row("t.csv", i, {"date": d}) for i, d in enumerate(dates, 2)], settings)

        mdy = Settings(date_order="mdy")
        self.assertEqual(warn("05/12/2026", "03/04/2026"),
                         ["t.csv: dates can be read two ways and were read as day/month. Please confirm."])
        self.assertIn("read as month/day", warn("05/12/2026", settings=mdy)[0])
        self.assertIn("only fit month/day", warn("05/12/2026", "12/25/2026")[0])
        self.assertIn("only fit month/day", warn("05/12/2026", "25/12/2026", "12/25/2026")[0])

    def test_clear_dates_give_no_warning(self):
        for dates in (["05/12/2026", "25/12/2026"], ["05/05/2026"], ["2026-12-05"], [dt.datetime(2026, 12, 5)], [None, "soon"]):
            rows = [Row("t.csv", i, {"date": d}) for i, d in enumerate(dates, 2)]
            self.assertEqual(date_warnings(rows, DMY), [], dates)

    def test_prices_are_not_guessed(self):
        comma = Settings(decimal_mark=",", currency="₺")
        self.assertEqual(parse_price("$1,250.50", DMY), Decimal("1250.50"))
        self.assertEqual(parse_price("1.250,50 ₺", comma), Decimal("1250.50"))
        for bad, settings in (("24,90", DMY), ("€10", DMY), ("24.90", comma), ("-5", DMY), ("nan", DMY)):
            with self.assertRaises(ValueError, msg=bad):
                parse_price(bad, settings)


class Files(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = lambda name: os.path.join(self.tmp.name, name)

    def csv(self, name, lines):
        with open(self.path(name), "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        return self.path(name)

    def test_semicolon_file_and_other_column_order(self):
        path = self.csv("a.csv", ["Email;Order ID;Date;Customer;Product;Quantity;Unit Price", "a@b.co;1;2026-01-02;Ali;Çanta;1;5", ";;;;;;"])
        rows = read_file(path, DMY)
        self.assertEqual((len(rows), rows[0].number, rows[0].values["product"]), (1, 2, "Çanta"))

    def test_missing_column_gives_clear_error(self):
        with self.assertRaisesRegex(ValueError, "missing columns: unit_price"):
            read_file(self.csv("a.csv", ["order_id,date,customer,email,product,quantity"]), DMY)

    def test_input_file_is_never_overwritten(self):
        wb = Workbook()
        wb.active.append(list(COLUMNS))
        wb.active.append(list(GOOD))
        wb.save(self.path("orders.xlsx"))
        self.assertEqual(main([self.path("orders.xlsx"), "--out", self.path("orders.xlsx")]), 1)
        self.assertEqual(len(read_file(self.path("orders.xlsx"), DMY)), 1)

    def test_text_that_looks_like_a_formula_stays_text(self):
        path = self.csv("a.csv", [",".join(COLUMNS), "1,2026-01-02,=1+1,a@b.co,=2+2,1,5"])
        build([path], self.path("r.xlsx"), DMY)
        cell = load_workbook(self.path("r.xlsx"))["Products"]["A5"]
        self.assertEqual((cell.value, cell.data_type), ("=2+2", "s"))

    def test_date_warning_is_shown_in_the_report(self):
        path = self.csv("a.csv", [",".join(COLUMNS), "1,05/12/2026,Ali,a@b.co,Mug,1,5"])
        warnings = build([path], self.path("r.xlsx"), DMY)[3]
        self.assertEqual(len(warnings), 1)
        self.assertEqual(load_workbook(self.path("r.xlsx"))["Summary"]["A12"].value, warnings[0])

    def test_sample_report_adds_up(self):
        here = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_data")
        n, sales, issues, warnings = build([os.path.join(here, "web_orders.csv"), os.path.join(here, "shop_orders.xlsx")],
                                 self.path("r.xlsx"), DMY)
        self.assertEqual(warnings, [])
        self.assertEqual(n, len(sales) + sum(not i.counted for i in issues))
        self.assertEqual(sum(i.reason.startswith("Duplicate") for i in issues), 4)
        wb = load_workbook(self.path("r.xlsx"), data_only=True)
        net = float(sum(s.total for s in sales))
        self.assertAlmostEqual(wb["Summary"]["B7"].value, net, places=2)
        for sheet, col in (("Monthly", "E"), ("Products", "D"), ("Customers", "D")):
            values = [c.value for c in wb[sheet][col][4:] if c.value is not None]
            self.assertAlmostEqual(sum(values[:-1]), net, places=2)
            self.assertAlmostEqual(values[-1], net, places=2)


if __name__ == "__main__":
    unittest.main()
