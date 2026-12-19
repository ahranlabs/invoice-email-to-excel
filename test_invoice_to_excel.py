"""Run with:  python -m unittest -v"""
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

import invoice_to_excel as tool
import make_sample_pdfs as samples
from make_sample_pdfs import amount, text

INBOX = Path(__file__).parent / "sample_inbox"
PDFS = Path(__file__).parent / "sample_pdfs"


def read(*lines, due="Due date: 2026-11-30"):
    """Read a short invoice email, received on 2026-10-19."""
    inv = tool.Invoice(source_file="test.eml", received=date(2026, 10, 19))
    return tool.extract(inv, "Test Vendor", "test-vendor.example", "\n".join(["Subject: Invoice INV-1001", *lines, due]))


def read_pdf_invoice(*pages):
    """Read a PDF made of the given pages, each a list of steps from make_sample_pdfs."""
    return tool.read_document(tool.Document("test.pdf", "test", samples.pdf_bytes(list(pages)), None))


class ExtractionTests(unittest.TestCase):
    def check(self, fname, **expected):
        inv = tool.process_file(INBOX / fname)
        for key, value in expected.items():
            self.assertEqual(getattr(inv, key), value, f"{fname}: {key}")
        return inv

    def test_plain_invoice(self):
        self.check("01 northline-supply.eml", vendor="Northline Supply", invoice_no="INV-20418",
                   amount=18284.50, due=date(2026, 11, 15))
        # the sender's "Billing", "Accounts" or "AR" is dropped, but only as a whole word
        for sender, vendor in [("Harbourview AR", "Harbourview"), ("Cedar Freight", "Cedar Freight"),
                               ("Polar Logistics Accounts", "Polar Logistics")]:
            self.assertEqual(tool.email_vendor(sender, "", "Invoice attached."), vendor, sender)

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


class TaxTests(unittest.TestCase):
    def tax(self, *lines):
        inv = read(*lines)
        return inv.tax, [note for note in inv.notes if note.startswith("tax")], inv.doubts

    def test_one_tax(self):
        for lines in (["Subtotal: $500.00", "HST (13%): $65.00", "Total: $565.00"],
                      ["Sub-total $500.00, HST $65.00, total $565.00"],
                      ["The total is $565.00 (includes HST of $65.00)."],
                      ["Subtotal\t$500.00", "Sales tax 13% on $500.00\t$65.00", "Total\t$565.00"]):
            self.assertEqual(self.tax(*lines), (65.00, [], []), lines)

    def test_two_taxes_are_added_up(self):
        for lines in (["Subtotal: $500.00", "GST 5%: $25.00", "PST 7%: $35.00", "Total: $560.00"],
                      ["GST: $25.00", "PST: $35.00", "Total tax: $60.00", "Total: $560.00"]):
            self.assertEqual(self.tax(*lines), (60.00, ["tax GST 25.00 + PST 35.00"], []), lines)

    def test_tax_named_without_its_amount(self):
        for lines in (["Total (incl. 13% HST): $565.00"], ["Total incl. HST: $565.00"], ["HST # 123456789 RT0001"],
                      ["Tax rate: 13%"], ["We charge tax at 13% on all orders over $100.00.", "Total: $565.00"]):
            self.assertEqual(self.tax(*lines)[:2], (None, []), lines)

    def test_unclear_tax_goes_to_review(self):
        for lines in (["HST: $65.00, $70.00", "Total: $565.00"],
                      ["GST: $25.00", "PST: $35.00", "Total tax: $65.00", "Total: $560.00"]):
            self.assertEqual(self.tax(*lines), (None, [], ["tax not clear"]), lines)


class TotalsTests(unittest.TestCase):
    def test_totals_that_add_up(self):
        for lines in (["Subtotal: $500.00", "Discount: -$50.00", "Shipping: $25.00", "HST: $61.75", "Total: $536.75"],
                      ["Subtotal: $500.00", "Discount (10%): $50.00", "HST: $58.50", "Total: $508.50"],
                      ["Subtotal: $500.00", "HST: $65.00", "Total: $565.00", "Deposit: $100.00", "Balance due: $465.00"],
                      ["Total: $565.00"]):  # no subtotal, nothing to check
            self.assertEqual(read(*lines).doubts, [], lines)

    def test_totals_that_dont_add_up_go_to_review(self):
        inv = read("Subtotal: $500.00", "HST: $65.00", "Total: $556.00")
        self.assertEqual((inv.amount, inv.doubts),
                         (556.00, ["totals don't add up: 565.00 expected, total says 556.00"]))


class DateAndTermsTests(unittest.TestCase):
    def test_invoice_date_in_any_format(self):
        for line in ("Invoice date: 2026-10-15", "Date: Oct 15, 2026", "Dated 15 October 2026", "Issue date: 15-Oct-2026",
                     "Invoice Date\t2026-10-15", "Date:\n2026-10-15"):
            self.assertEqual(read(line).invoice_date, date(2026, 10, 15), line)

    def test_day_or_month_first(self):
        self.assertEqual(read("Invoice date: 25/10/2026").invoice_date, date(2026, 10, 25))
        self.assertEqual(read("Invoice date: 10/25/2026").invoice_date, date(2026, 10, 25))
        inv = read("Invoice date: 11/02/2026")
        self.assertEqual((inv.invoice_date, inv.notes), (None, ["invoice date 11/02/2026 not clear (day or month first?)"]))
        with mock.patch.object(tool, "DATE_ORDER", "DMY"):
            self.assertEqual(read("Invoice date: 11/02/2026").invoice_date, date(2026, 2, 11))

    def test_terms_count_from_the_invoice_date(self):
        for terms, short in (("Terms: Net 30", "Net 30"), ("Terms: 2/10 Net 30", "2/10 Net 30"),
                             ("Payment is due within 30 days.", "Net 30")):
            inv = read("Invoice date: 2026-10-01", terms, "Total: $565.00", due="")
            self.assertEqual((inv.terms, inv.due), (short, date(2026, 10, 31)), terms)
        inv = read("Terms: Net 15", "Total: $565.00", due="")  # no invoice date: from the day the email came
        self.assertEqual((inv.due, inv.notes[-1]), (date(2026, 11, 3), "due date: email date + 15 days"))

    def test_due_on_receipt(self):
        inv = read("Invoice date: 2026-10-01", "Due on receipt", "Total: $565.00", due="")
        self.assertEqual((inv.terms, inv.due), ("Due on receipt", date(2026, 10, 1)))
        inv = read("Please pay on receipt.", "Total: $565.00", due="")  # no invoice date: a person sets the due date
        self.assertEqual((inv.terms, inv.due, inv.missing), ("Due on receipt", None, ["due date"]))

    def test_dates_under_a_row_of_labels_are_never_swapped(self):
        table = tool.html_to_text("<table><tr><th>Invoice date</th><th>Due date</th></tr>"
                                  "<tr><td>2026-10-31</td><td>2026-11-30</td></tr></table>")
        inv = read(table, "Total: $565.00", due="")
        self.assertEqual((inv.invoice_date, inv.due), (None, None))


class PdfTests(unittest.TestCase):
    """The invented samples in sample_pdfs, each in another layout."""

    def check(self, fname, **expected):
        inv = tool.process_file(PDFS / fname)
        for key, value in expected.items():
            self.assertEqual(getattr(inv, key), value, f"{fname}: {key}")
        return inv

    def test_labels_over_values_and_a_table_of_items(self):
        self.check("01 ridgeway-pallets.pdf", vendor="Ridgeway Pallets Ltd.", invoice_no="RP-2026-118",
                   invoice_date=date(2026, 10, 28), po_no="PO-48812", amount=2265.65, tax=260.65, currency="CAD",
                   terms="Net 30", due=date(2026, 11, 27), reasons=[])

    def test_labels_beside_values_and_two_taxes(self):
        inv = self.check("02 cobalt-cleaning.pdf", vendor="Cobalt Commercial Cleaning", invoice_no="CC-5521",
                         invoice_date=date(2026, 11, 3), amount=1884.20, tax=199.20, currency="CAD", terms="Net 15",
                         due=date(2026, 11, 18), reasons=[])
        self.assertIn("tax GST 83.00 + PST 116.20", inv.notes)

    def test_two_pages_in_us_dollars_after_a_deposit(self):
        self.check("03 northbay-electrical.pdf", invoice_no="NB-77120", invoice_date=date(2026, 10, 30), po_no="PO-55871",
                   amount=3995.00, tax=0.0, currency="USD", terms="2/10 Net 30", due=date(2026, 11, 29), reasons=[])

    def test_totals_that_dont_add_up_go_to_review(self):
        self.check("04 ironleaf-logistics.pdf", invoice_no="IL-40518", amount=1365.00, tax=156.00, due=date(2026, 12, 5),
                   reasons=["totals don't add up: 1,356.00 expected, total says 1,365.00"])

    def test_scan_goes_to_review(self):
        self.check("05 granite-bay-staffing-scan.pdf", amount=None, reasons=["scanned PDF: no text to read (needs OCR)"])

    def test_pdf_attached_to_an_email(self):
        self.check("06 pinecrest-fuel.eml", source_file="06 pinecrest-fuel.eml > PF-30215.pdf", vendor="Pinecrest Fuel",
                   received=date(2026, 11, 9), invoice_no="PF-30215", invoice_date=date(2026, 11, 8), amount=2320.66,
                   tax=266.98, due=date(2026, 11, 18), reasons=[])


class PdfLayoutTests(unittest.TestCase):
    """Small PDFs with one difficulty each."""

    def test_each_value_stays_with_its_own_label(self):
        page = [text(56, 60, "Test Vendor Ltd.", 16, True)]
        for x, label, value in ((56, "Due date", "2026-11-30"), (200, "Invoice date", "2026-10-31"),
                                (340, "Invoice #", "TV-1001")):
            page += [text(x, 120, label, 9, True), text(x, 135, value)]
        page += [text(380, 200, "Total"), amount(556, 200, "$565.00")]
        inv = read_pdf_invoice(page)
        self.assertEqual((inv.vendor, inv.invoice_no, inv.invoice_date, inv.due, inv.amount),
                         ("Test Vendor Ltd.", "TV-1001", date(2026, 10, 31), date(2026, 11, 30), 565.00))

    def test_the_head_of_a_table_of_items_stays_one_row(self):
        page = [text(56, 120, "Description", 9, True), text(300, 120, "Qty", 9, True), text(522, 120, "Amount", 9, True),
                text(56, 135, "Freight"), text(300, 135, "1"), amount(556, 135, "565.00")]
        self.assertEqual(tool.read_pdf(samples.pdf_bytes([page]))[0], "Description\tQty\tAmount\nFreight\t1\t565.00")

    def test_the_vendor_is_the_biggest_name_at_the_top(self):
        page = [text(56, 50, "INVOICE", 24, True), text(56, 80, "Test Vendor Ltd.", 14, True), text(56, 94, "12 Example Road", 9),
                text(56, 140, "Bill to", 9, True), text(56, 154, "Sample Customer Inc.")]
        self.assertEqual(tool.read_pdf(samples.pdf_bytes([page]))[1], "Test Vendor Ltd.")

    def test_a_file_that_is_not_a_pdf_goes_to_review(self):
        inv = tool.read_document(tool.Document("broken.pdf", "test", b"not a PDF at all", None))
        self.assertEqual(inv.reasons, ["PDF could not be opened (damaged or password-protected)"])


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

    def test_pdf_samples_run_twice(self):
        with tempfile.TemporaryDirectory() as tmp:
            reg = Path(tmp) / "AP_register.xlsx"
            self.assertEqual(tool.run(PDFS, reg), 0)
            self.assertEqual(tool.run(PDFS, reg), 0)  # the second run adds nothing
            wb = load_workbook(reg)
            rows = [dict(zip(tool.HEADERS, row)) for row in wb[tool.REGISTER_SHEET].iter_rows(min_row=2, values_only=True)]
            self.assertEqual([(row["Invoice #"], row["Status"] == "Needs review") for row in rows],
                             [("RP-2026-118", False), ("CC-5521", False), ("NB-77120", False), ("IL-40518", True),
                              (None, True), ("PF-30215", False)])
            log = list(wb[tool.LOG_SHEET].iter_rows(min_row=2, values_only=True))
            self.assertEqual(log[6][1:4], ("07 ridgeway-pallets-copy.eml > RP-2026-118.pdf", "Skipped",
                                           "file already processed (same file as 01 ridgeway-pallets.pdf)"))
            self.assertEqual({row[2] for row in log[7:]}, {"Skipped"})

    def test_options_for_currency_and_date_order(self):
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(tool, "DEFAULT_CURRENCY", "CAD"), \
                mock.patch.object(tool, "DATE_ORDER", ""):
            (Path(tmp) / "1.eml").write_text("From: Test Vendor <ar@test-vendor.example>\nSubject: Invoice INV-1001\n\n"
                                             "Total: $565.00\nDue date: 11/02/2026\n", encoding="utf-8")
            reg = Path(tmp) / "AP_register.xlsx"
            args = ["--inbox", tmp, "--register", str(reg), "--currency", "usd", "--date-order", "dmy"]
            self.assertEqual(tool.main(args), 0)
            row = dict(zip(tool.HEADERS, next(load_workbook(reg)[tool.REGISTER_SHEET].iter_rows(min_row=2, values_only=True))))
            self.assertEqual((row["Currency"], row["Due date"].date()), ("USD", date(2026, 2, 11)))

    def test_a_register_with_other_columns_is_left_alone(self):
        with tempfile.TemporaryDirectory() as tmp:
            reg = Path(tmp) / "AP_register.xlsx"
            wb = Workbook()
            wb.active.title = tool.REGISTER_SHEET
            wb.active.append(["Received", "Vendor", "Invoice #", "PO #", "Amount"])  # made by an earlier version
            wb.create_sheet(tool.LOG_SHEET).append(["Run at", "Source file", "Result", "Detail"])
            wb.save(reg)
            with self.assertRaises(SystemExit):
                tool.run(INBOX, reg)
            self.assertEqual(load_workbook(reg)[tool.REGISTER_SHEET].max_row, 1)


if __name__ == "__main__":
    unittest.main()
