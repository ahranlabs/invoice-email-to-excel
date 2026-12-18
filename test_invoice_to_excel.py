"""Run with:  python -m unittest -v"""
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

import invoice_to_excel as tool

INBOX = Path(__file__).parent / "sample_inbox"


class ExtractionTests(unittest.TestCase):
    def check(self, fname, **expected):
        inv = tool.process_file(INBOX / fname)
        for key, value in expected.items():
            self.assertEqual(getattr(inv, key), value, f"{fname}: {key}")
        return inv

    def test_plain_invoice(self):
        self.check("01 northline-supply.eml", vendor="Northline Supply", invoice_no="INV-20418",
                   amount=18284.50, due=date(2026, 11, 15))

    def test_terms_net_30_and_po(self):
        self.check("02 harbourview-packaging.eml", invoice_no="HP-7731", po_no="PO-55120",
                   amount=4960.00, currency="CAD", due=date(2026, 11, 19))

    def test_iso_due_date_and_spaced_number(self):
        self.check("03 maple-freight.eml", invoice_no="INV-99102", amount=2315.75, due=date(2026, 11, 2))

    def test_missing_due_date_goes_to_review(self):
        inv = self.check("04 lakeshore-office.eml", invoice_no="LOS-4410", amount=612.40, due=None)
        self.assertEqual(inv.missing, ["due date"])

    def test_html_email_and_usd(self):
        self.check("06 summit-forklift.eml", vendor="Summit Forklift Services", invoice_no="SFS-1180",
                   amount=1240.00, currency="USD", due=date(2026, 11, 30))


class AmountTests(unittest.TestCase):
    """Short invoices with one difficulty each. An unclear amount goes to review, never into a normal row."""

    def read(self, *lines, number="INV-1001", due="Due date: 2026-11-30"):
        inv = tool.Invoice(source_file="test.eml", received=date(2026, 10, 19))
        text = "\n".join([f"Subject: Invoice number {number}", *lines, due])
        return tool.extract(inv, "Test Vendor", "test-vendor.example", text)

    def check(self, amount, currency, *lines):
        inv = self.read(*lines)
        self.assertEqual((inv.amount, inv.currency, inv.missing), (amount, currency, []), lines)

    def check_review(self, missing, *lines):
        self.assertEqual(self.read(*lines).missing, [missing], lines)

    def test_amount_without_a_comma(self):
        self.check(1500.00, "CAD", "Amount due: $1500.00 CAD")
        self.check(18284.50, "CAD", "Total due: CAD 18284.50")

    def test_every_way_to_write_the_currency(self):
        for amount in ("USD $1,240.00", "US$1,240.00", "US $1,240.00", "1,240.00 USD", "$1,240.00 usd", "$1,240 (USD)",
                       "$1,240.00 US", "1,240.00 US dollars"):
            self.check(1240.00, "USD", f"Total: {amount}")
        for amount in ("CAD $1,240.00", "C$1,240.00", "CA$1,240.00", "CDN 1,240.00", "1240 CAD", "$1,240.00", "1240 dollars"):
            self.check(1240.00, "CAD", f"Total: {amount}")
        self.check(1240.00, "USD", "Amount due (USD): $1,240.00")

    def test_currency_named_once_for_all_amounts(self):
        self.check(1240.00, "USD", "Total: 1,240.00", "Currency: USD")
        self.check(1240.00, "USD", "Total: $1,240.00", "All prices in US dollars")

    def test_total_and_not_the_subtotal(self):
        self.check(565.00, "CAD", "Subtotal: $500.00 CAD", "HST: $65.00 CAD", "Total: $565.00 CAD")
        self.check(565.00, "CAD", "Sub-total $500.00, HST $65.00, total $565.00")

    def test_balance_after_a_payment(self):
        self.check(465.00, "CAD", "Total: $565.00", "Amount paid: $100.00", "Balance due: $465.00")
        self.check(465.00, "CAD", "Total: $565.00", "Deposit: $100.00", "Balance: $465.00")
        self.check(465.00, "CAD", "Total: $565.00", "Discount: $100.00", "Net payable: $465.00")

    def test_one_amount_in_a_sentence(self):
        for sentence in ("Our invoice for $565.00 is attached.", "Please arrange payment of $565.00.", "Consulting: $565.00"):
            self.check(565.00, "CAD", sentence)

    def test_numbers_that_are_not_the_amount(self):
        self.check(2315.75, "CAD", "Total pallets: 14", "Total weight: 1,200.50 kg", "Rate: $2.15/km", "Total: $2,315.75")
        self.check(565.00, "CAD", "Previous balance: $0.00", "Total (incl. 13.00% HST): $565.00")
        self.check(565.00, "CAD", "The total is $565.00 (includes HST of $65.00). A late fee of $25.00 applies after 30 days.")
        self.check(565.00, "CAD", "Payment due in 30 days, then a late fee of $25.00 applies.", "Total: $565.00")

    def test_spaces_and_line_breaks(self):
        for text in (
            "Total:  $565.00\nAmount  due:  $465.00",
            "Total:\n$565.00\n\nAmount due:\n\n$465.00",        # the amount below the words
            "Thank you for your order in October, the total is $565.00. After your deposit the balance\ndue is $465.00.",
            "Total: $565.00\nAmount due:" + "\n" * 5000 + "$465.00",
        ):
            self.check(465.00, "CAD", tool.clean(text))
        self.check(565.00, "CAD", tool.clean("Paper    2    500.00\nTotal    2    565.00\nCurrency: CAD"))

    def test_html_tables(self):
        rows = (("Subtotal", "$500.00"), ("HST", "$65.00"), ("Total", "$565.00"))
        for cell in ("<td>{}</td>", "\n  <td>\n    {}\n  </td>", "<td><p class=MsoNormal>{}<o:p></o:p></p></td>"):
            code = "\n".join(f"<tr>{cell.format(name)}{cell.format(amount)}</tr>" for name, amount in rows)
            self.check(565.00, "CAD", tool.html_to_text(f"<table>{code}</table>"))
        code = "<tr><td>Subtotal<br>HST<br>Total</td><td>$500.00<br>$65.00<br>$565.00</td></tr>"  # all in two big cells
        self.check(565.00, "CAD", tool.html_to_text(f"<table>{code}</table>"))
        code = "<tr><th>Date</th><th>Amount due</th></tr><tr><td>Oct 19</td><td>$465.00</td></tr>"  # not the same as the total
        self.check_review("amount", tool.html_to_text(f"<table>{code}</table><p>Total: $565.00</p>"))
        self.check(565.00, "CAD", tool.html_to_text("<p>Total: $565.00</p><!-- <p>Total: $999.00</p> -->"))
        code = "<tr><td>Labels<br>$500.00</td><td>Total<br>$565.00</td><td>Due date<br>Nov 30, 2026</td></tr>"  # words on top
        inv = self.read(tool.html_to_text(f"<table>{code}</table>"), due="")
        self.assertEqual((inv.amount, inv.due), (565.00, date(2026, 11, 30)))

    def test_unclear_number_goes_to_review(self):
        for lines in (
            ["Paper: $100.00", "Toner: $200.00"],               # two amounts and no total
            ["Total before tax: $500.00", "Total: $565.00"],    # two different totals
            ["Subtotal: $500.00", "Total: 565"],                # is 565 the amount?
            ["Total: $1.500,00"],                               # European way to write 1,500.00
            ["Total: $1 500.00"],
            ["Total: $500.00 + HST"],                           # the tax comes on top
            ["Total: $500.00", "HST is not included."],
            ["Total: -$500.00"],                                # three ways to write a credit
            ["Total CAD: (500.00)"],
            ["Balance due: $500.00 CR"],
        ):
            self.check_review("amount", *lines)

    def test_other_amount_goes_to_review(self):
        for lines in (
            ["Contract total: $50,000.00", "This invoice: $5,000.00"],
            ["Invoice for $565.00.", "Your account balance is $9,000.00."],
            ["This invoice: $565.00", "Total outstanding: $9,000.00"],
            ["Previous balance: $300.00", "New charges: $565.00", "Total due: $865.00"],
            ["Total: $565.00", "Less deposit: $100.00"],        # what is left to pay is not written
            ["Total: $5,650.00", "First payment: $1,412.50"],
            ["Total: $5,650.00", "Please pay $1,412.50 now."],
            ["The invoice is attached.", "A late fee of $25.00 applies after 30 days."],
            ["The invoice is attached.", "Get $20.00 off your next order!"],
            ["The invoice is attached.", "You paid $300.00 for your last order."],
            ["Quote Q-118: $5,650.00", "The invoice follows."],
        ):
            self.check_review("amount", *lines)

    def test_no_open_invoice_goes_to_review(self):
        for lines in (
            ["Total: $565.00", "Balance due: $0.00"],
            ["Total: $565.00", "Paid by credit card on 2026-10-18."],
            ["Total: $565.00", "This invoice has been paid."],
            ["Total: $565.00", "Status: Paid"],
            ["Amount due: $565.00 PAID"],
            ["Total: $565.00", "This invoice is cancelled."],
            ["Total: $565.00", "This is not an invoice."],
            ["Statement of account", "Total: $565.00"],
        ):
            self.check_review("amount", *lines)
        self.check(565.00, "CAD", "Total: $565.00", "The goods stay ours until the invoice has been paid.")

    def test_unclear_currency_goes_to_review(self):
        for lines in (
            ["Total: 1,240.00"],
            ["Total: AUD $1,240.00"],
            ["Total: $1,240.00", "We also accept USD."],        # so the $ may not be Canadian
            ["Total: $1,240.00", "12 Dock Street, Buffalo, NY, USA"],
        ):
            self.check_review("currency", *lines)
            self.assertEqual(self.read(*lines).amount, 1240.00)

    def test_net_amount_is_not_a_payment_term(self):
        self.assertIsNone(self.read("Net 750.00", "Total: $847.50", due="").due)
        self.assertIsNone(self.read("Gross 50 kg, net 45 kg", "Total: $847.50", due="").due)
        self.assertEqual(self.read("Total: $847.50", due="Net 30").due, date(2026, 11, 18))

    def test_long_invoice_numbers_stay_complete(self):
        for number in ("INV-2026-0415", "INV-26-0415", "INV-20418-B", "2026/0415", "ABCD1234-0001"):
            self.assertEqual(self.read("Total: $565.00", number=number).invoice_no, number)

    def test_unclear_invoice_number_goes_to_review(self):
        self.assertEqual(self.read("Total: $565.00", number="will follow").missing, ["invoice number"])
        self.assertEqual(self.read("Invoice INV-1002 is also open.", "Total: $565.00").missing, ["invoice number"])


@mock.patch("builtins.print", lambda *args, **options: None)  # only the test results on the screen
class RegisterTests(unittest.TestCase):
    def run_emails(self, folder, *emails):
        """Put emails into a folder, run the tool and return the rows of the register."""
        for i, lines in enumerate(emails, start=1):
            (Path(folder) / f"{i}.eml").write_text(
                "From: Test Vendor <ar@test-vendor.example>\nSubject: Your invoice\n\n" + "\n".join(lines), encoding="utf-8")
        reg = Path(folder) / "AP_register.xlsx"
        self.assertEqual(tool.run(Path(folder), reg), 0)
        rows = load_workbook(reg)[tool.REGISTER_SHEET].iter_rows(min_row=2, values_only=True)
        return [dict(zip(tool.HEADERS, row)) for row in rows]

    def test_run_twice_adds_nothing_twice(self):
        with tempfile.TemporaryDirectory() as tmp:
            reg = Path(tmp) / "AP_register.xlsx"
            self.assertEqual(tool.run(INBOX, reg), 0)
            self.assertEqual(tool.run(INBOX, reg), 0)
            ws = load_workbook(reg)[tool.REGISTER_SHEET]
            invoices = [row[2] for row in ws.iter_rows(min_row=2, values_only=True)]
            self.assertEqual(len(invoices), 5)          # 6 emails, 1 duplicate re-send
            self.assertEqual(len(set(invoices)), 5)

    def test_unclear_amount_is_marked_in_the_register(self):
        with tempfile.TemporaryDirectory() as tmp:
            row, = self.run_emails(tmp, ["Invoice INV-1001", "Paper: $100.00", "Toner: $200.00", "Due date: 2026-11-30"])
            self.assertEqual((row["Invoice #"], row["Amount"], row["Status"], row["Review note"]),
                             ("INV-1001", None, "Needs review", "missing amount; more than one amount found"))

    def test_text_from_an_email_is_never_a_formula(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.run_emails(tmp, ["Invoice INV-1001", "Total: $565.00", "Due date: 2026-11-30", "Regards,", "=1+1"])
            wb = load_workbook(Path(tmp) / "AP_register.xlsx")
            for cell in (wb[tool.REGISTER_SHEET]["B2"], wb[tool.LOG_SHEET]["D2"]):
                self.assertTrue(cell.value.startswith("=1+1"))
                self.assertEqual(cell.data_type, "s")

    def test_next_invoice_of_the_same_year_is_no_duplicate(self):
        with tempfile.TemporaryDirectory() as tmp:
            rows = self.run_emails(tmp, *([f"Invoice {number}", "Total: $565.00", "Due date: 2026-11-30"]
                                          for number in ("INV-2026-0415", "INV-2026-0416", "INV-2026-0416")))
            self.assertEqual([row["Invoice #"] for row in rows], ["INV-2026-0415", "INV-2026-0416"])


if __name__ == "__main__":
    unittest.main()
