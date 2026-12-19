"""
Invoice emails and PDFs to an Excel AP register.

Reads invoice emails (.eml) and PDF invoices from a folder, PDFs attached to the
emails included, and extracts the vendor, invoice number, invoice date, PO number,
amount, tax, currency, payment terms and due date. Each invoice becomes one row in
an Excel accounts-payable (AP) register. Rows with missing or unclear details, or
with totals that don't add up, are marked "Needs review" instead of guessed, and
invoices already in the register are skipped as duplicates.

Usage (Windows, macOS or Linux):
    pip install openpyxl pdfplumber
    python invoice_to_excel.py --inbox sample_inbox --register output/AP_register.xlsx

Run it again on the same inbox and nothing is added twice. Emails alone need only
openpyxl; PDF invoices also need pdfplumber.
"""

from __future__ import annotations

import argparse
import hashlib
import html
import io
import logging
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from email import policy
from email.parser import BytesParser
from email.utils import parseaddr, parsedate_to_datetime
from pathlib import Path
from typing import NamedTuple

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:  # pragma: no cover - friendly message for first-time users
    sys.exit("openpyxl is not installed. Run:  pip install openpyxl")

REGISTER_SHEET = "AP Register"
LOG_SHEET = "Run log"
HEADERS = [
    "Received", "Vendor", "Invoice #", "Invoice date", "PO #", "Amount", "Tax", "Currency", "Terms",
    "Due date", "Remind on", "Days to due", "Status", "Review note", "Source file",
]
COL = {name: i for i, name in enumerate(HEADERS, start=1)}  # the column number of each heading
FORMULAS = ("Remind on", "Days to due", "Status")             # the columns that hold live formulas
LOG_HEADERS = ["Run at", "Source file", "Result", "Detail", "File ID"]
REMIND_DAYS_BEFORE = 2  # payment reminder goes out this many days before the due date
DEFAULT_CURRENCY = "CAD"  # CAD or USD, for an amount that only says "$" (--currency changes it)
DATE_ORDER = ""  # "DMY" or "MDY": how to read 11/02/2026, where the date itself doesn't tell (--date-order)

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], start=1)}


@dataclass
class Invoice:
    source_file: str
    received: date | None = None
    vendor: str = ""
    invoice_no: str = ""
    invoice_date: date | None = None
    po_no: str = ""
    amount: float | None = None
    tax: float | None = None
    currency: str = ""
    terms: str = ""
    due: date | None = None
    notes: list[str] = field(default_factory=list)   # for the review note, such as where the due date came from
    doubts: list[str] = field(default_factory=list)  # what a person must check, besides a missing detail
    unread: bool = False                             # the file itself could not be read
    file_id: str = ""                                # fingerprint of the file the invoice came from

    @property
    def missing(self) -> list[str]:
        if self.unread:  # a doubt already says why
            return []
        out = []
        if not self.vendor:
            out.append("vendor")
        if not self.invoice_no:
            out.append("invoice number")
        if not self.amount:  # with 0.00 there is nothing to pay
            out.append("amount")
        elif not self.currency:
            out.append("currency")
        if self.due is None:
            out.append("due date")
        return out

    @property
    def reasons(self) -> list[str]:
        """Why the row needs review: empty when it doesn't."""
        return ([f"missing {', '.join(self.missing)}"] if self.missing else []) + self.doubts


# ---------------------------------------------------------------- reading files

class Email(NamedTuple):
    from_name: str
    from_domain: str
    text: str                       # the subject and the body as plain text
    received: date | None
    pdfs: list[tuple[str, bytes]]   # the PDFs attached: (file name, content)
    forwarded: bool                 # sent on by someone else, so the sender is not the vendor


class Document(NamedTuple):
    """One invoice to read: an email, a PDF attached to an email, or a PDF file."""
    source: str           # the file name, or "email.eml > attached.pdf"
    file_id: str          # a fingerprint of the content: the same file under another name is still the same file
    pdf: bytes | None     # None when the invoice is the email itself
    email: Email | None


def fingerprint(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


def documents(path: Path) -> list[Document]:
    """The invoices in one file. An email with PDFs attached holds one invoice per PDF."""
    data = path.read_bytes()
    if path.suffix.lower() == ".pdf":
        return [Document(path.name, fingerprint(data), data, None)]
    email = read_email(data)
    if not email.pdfs:
        return [Document(path.name, fingerprint(data), None, email)]
    return [Document(f"{path.name} > {name}", fingerprint(pdf), pdf, email) for name, pdf in email.pdfs]


def read_email(data: bytes) -> Email:
    msg = BytesParser(policy=policy.default).parsebytes(data)
    name, addr = parseaddr(msg.get("From", ""))
    domain = addr.split("@")[-1] if "@" in addr else ""
    received = None
    if msg.get("Date"):
        try:
            received = parsedate_to_datetime(msg["Date"]).date()
        except (TypeError, ValueError):
            received = None
    subject = str(msg.get("Subject", ""))
    # Read both the plain-text and the HTML part: many senders put the real
    # details only in the HTML version.
    parts = [f"Subject: {subject}"]
    for kind in ("plain", "html"):
        part = msg.get_body(preferencelist=(kind,))
        if part is not None:
            content = part.get_content()
            parts.append((html_to_text(content) if kind == "html" else content).strip())
    pdfs = []
    for part in msg.walk():
        filename = part.get_filename() or ""
        if part.get_content_type() == "application/pdf" or filename.lower().endswith(".pdf"):
            pdfs.append((filename or f"attachment {len(pdfs) + 1}.pdf", part.get_payload(decode=True) or b""))
    forwarded = bool(re.match(r"\s*fwd?\s*:", subject, re.I))
    return Email(name.strip(), domain, clean("\n\n".join(parts)), received, pdfs, forwarded)


def read_document(doc: Document) -> Invoice:
    """Read one invoice: from the email's own text, or from a PDF."""
    email = doc.email
    inv = Invoice(source_file=doc.source, received=email.received if email else None, file_id=doc.file_id)
    if doc.pdf is None:
        return extract(inv, email.from_name, email.from_domain, email.text)
    # With a PDF attached, the sender is the vendor, unless someone else forwarded the email.
    sender = email_vendor(email.from_name, email.from_domain, email.text) if email and not email.forwarded else ""
    pdf = read_pdf(doc.pdf)
    text = clean(pdf[0]) if pdf else ""
    if not text.strip() or text.count("(cid:") >= 10:  # "(cid:12)": a font whose letters can't be read as text
        inv.vendor, inv.unread = sender, True
        inv.doubts.append("PDF could not be opened (damaged or password-protected)" if pdf is None else
                          "scanned PDF: no text to read (needs OCR)" if not text.strip() else
                          "PDF text can't be read (needs OCR)")
        return inv
    payee = PAYEE.search(text)
    return extract(inv, "", "", text, vendor=sender or pdf[1] or (payee[1].strip() if payee else ""))


def process_file(path: Path) -> Invoice:
    """The first invoice in a file (most files hold one)."""
    return read_document(documents(path)[0])


def clean(text: str) -> str:
    text = re.sub("[\u200b-\u200d\u2060\ufeff\u00ad]", "", text)  # characters nobody sees
    text = re.sub(r"[^\S\n\t]", " ", text)                        # one kind of space
    text = re.sub(r"\n\s*\n", "\n\n", re.sub(r"\t[ \t]*", "\t", text))  # one empty line, one tab
    text = re.sub(r"(?m)^(?!.*(?:  |\t))(.{50,}[a-z,]) ?\n(?=[a-z$\d])", r"\1 ", text)  # a sentence in two lines
    text = re.sub(r"(?<!\d) {2,}| {2,}(?!\d)", " ", text)         # one space, but columns of numbers stay apart
    return re.sub(r"https?://\S+", " ", text)                     # numbers in a web address mean nothing


def html_to_text(raw: str) -> str:
    text = re.sub(r"(?is)<(script|style)\b.*?(?:</\1>|$)|<!--.*?(?:-->|$)", " ", raw)  # nobody sees these parts
    text = re.sub(r"\s+", " ", text)                 # a line break in HTML code is only a space
    text = re.sub(r"(?i)</t[dh]>", "\t", text)       # a tab between two cells
    text = re.sub(r"(?i)<br\s*/?>|</(?:p|li|div|h\d)>", "\n", text)
    rows = [html.unescape(re.sub(r"<[^<>]+>", " ", row)) for row in re.split(r"(?i)</?tr\b[^<>]*>", text)]
    return re.sub(r" +", " ", "\n".join(filter(None, map(read_row, rows))))


def read_row(row: str) -> str:
    """One row of a table. Cells with one line stand side by side. A cell that holds several values is read line by
    line, together with the labels in the cell before it."""
    parts: list[list[str]] = [[]]
    for cell in filter(str.strip, row.split("\t")):
        lines = [line.strip() for line in cell.split("\n")]
        last, full = list(filter(None, parts[-1])), list(filter(None, lines))
        if len(last) == len(full) and (len(full) == 1 or re.search(r"\d", full[0])):
            parts[-1] = ["\t".join(pair) for pair in zip(last, full)]
        else:
            parts.append(lines)
    return "\n".join(line for part in parts for line in part).strip()


# ---------------------------------------------------------------- reading PDFs

class Cell(NamedTuple):
    """Words on one line that stand close together: one cell of a table, a label or a value."""
    x0: float
    x1: float
    text: str
    size: float


INFO_LABEL = re.compile(r"\b(?:invoice|date|due|terms|p\.?o\.?|purchase order|number|no|account|customer|reference"
                        r"|ref|order|currency)\b|#", re.I)
ITEM_LABEL = re.compile(r"\b(?:description|qty|quantity|unit|price|rate|hours|items?|sku|product|service|details"
                        r"|shipment|route|lane|load|charge|weight|pieces)\b", re.I)
NOT_A_NAME = re.compile(r"^\W*(?:(?:tax |sales |commercial )?invoice|bill(?:ed)? to|ship(?:ped)? to|sold to|remit"
                        r"|statement|page\b|date|terms|attn|attention|phone|tel|fax|e-?mail|web)|@|www\.|https?:|\d|:$",
                        re.I)
PAYEE = re.compile(r"(?im)^[^\S\n]*(?:vendor|supplier|remit(?:tance)?[^\S\n]+to|(?:make[^\S\n]+)?(?:cheques?|checks?"
                   r"|payments?)[^\S\n]+payable[^\S\n]+to|payable[^\S\n]+to)\b[^\S\n]*[:\t-]?\s*([A-Za-z][^\n\t,]{1,58})")


def read_pdf(data: bytes) -> tuple[str, str] | None:
    """Return the text of a PDF and the name at the top of its first page, or None when the file can't be opened.
    The text is empty for a scan, which is only a picture."""
    try:
        import pdfplumber
    except ImportError:
        sys.exit("PDF invoices need pdfplumber. Run:  pip install pdfplumber")
    logging.getLogger("pdfminer").setLevel(logging.ERROR)  # no warnings about small flaws that don't matter here
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            pages, letterhead = [], ""
            for number, page in enumerate(pdf.pages):
                lines = page_lines(page.extract_words(extra_attrs=["size"]))
                if number == 0:
                    letterhead = find_letterhead(lines, page.height)
                pages.append("\n".join(pair_labels(lines)))
    except Exception:  # damaged, or locked with a password: the row says so
        return None
    return "\n\n".join(pages).strip(), letterhead


def page_lines(words: list[dict]) -> list[tuple[float, list[Cell]]]:
    """The words of a page as lines from top to bottom, each line as cells from left to right. Words far apart on a
    line are separate cells: the columns of a table, or a label and its value."""
    rows: list[list[dict]] = []
    for word in sorted(words, key=lambda w: w["top"]):
        if rows and word["top"] - rows[-1][0]["top"] <= 3:  # big and small text on one line start a little apart
            rows[-1].append(word)
        else:
            rows.append([word])
    lines = []
    for row in rows:
        cells: list[list[dict]] = []
        for word in sorted(row, key=lambda w: w["x0"]):
            if cells and word["x0"] - cells[-1][-1]["x1"] <= max(6.0, 0.8 * word["size"]):
                cells[-1].append(word)
            else:
                cells.append([word])
        lines.append((row[0]["top"], [Cell(c[0]["x0"], c[-1]["x1"], " ".join(w["text"] for w in c),
                                           max(w["size"] for w in c)) for c in cells]))
    return lines


def is_label_row(cells: list[Cell]) -> bool:
    """A row of labels for the row of values below it ("Invoice # | Invoice date | Terms"), not the head of a list
    of items."""
    texts = [cell.text for cell in cells]
    return (len(texts) >= 2 and not any(re.search(r"\d", t) for t in texts) and all(len(t) <= 30 for t in texts)
            and any(INFO_LABEL.search(t) for t in texts) and not any(ITEM_LABEL.search(t) for t in texts))


def pair_labels(lines: list[tuple[float, list[Cell]]]) -> list[str]:
    """The lines as text, cells joined by tabs. A row of labels over a row of values becomes one "Label: value" line
    per column, so each value stays with its own label."""
    out: list[str] = []
    i = 0
    while i < len(lines):
        top, cells = lines[i]
        below = lines[i + 1] if i + 1 < len(lines) else None
        size = max(cell.size for cell in cells)  # labels are about as big as their values: a letterhead is not a label
        if (below and below[0] - top <= 3 * size and size <= 1.5 * min(cell.size for cell in below[1])
                and is_label_row(cells) and not is_label_row(below[1])):
            values: list[list[str]] = [[] for _ in cells]
            for value in below[1]:  # the label it overlaps most, or the nearest one
                k = max(range(len(cells)), key=lambda k: min(cells[k].x1, value.x1) - max(cells[k].x0, value.x0))
                values[k].append(value.text)
            out += [f"{cell.text.rstrip(': ')}: {' '.join(v)}" for cell, v in zip(cells, values) if v]
            i += 2
        else:
            out.append("\t".join(cell.text for cell in cells))
            i += 1
    return out


def find_letterhead(lines: list[tuple[float, list[Cell]]], height: float) -> str:
    """The vendor's name at the top of the first page: the biggest text in its top third that is not a heading such
    as "Invoice", a label, an address or a number."""
    names = [cell for top, cells in lines if top < height / 3 for cell in cells
             if re.search(r"[A-Za-z]{2}", cell.text) and not NOT_A_NAME.search(cell.text)]
    if not names:
        return ""
    biggest = max(cell.size for cell in names)
    return next(cell.text for cell in names if cell.size == biggest)


# ---------------------------------------------------------------- dates

def parse_date(text: str) -> date | None:
    text = text.strip().rstrip(".")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        return safe_date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r"([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})", text)
    if m and m[1][:3].lower() in MONTHS:
        return safe_date(int(m[3]), MONTHS[m[1][:3].lower()], int(m[2]))
    m = re.fullmatch(r"(\d{1,2})[-\s]+([A-Za-z]{3,9})\.?,?[-\s]+(\d{4})", text)
    if m and m[2][:3].lower() in MONTHS:
        return safe_date(int(m[3]), MONTHS[m[2][:3].lower()], int(m[1]))
    m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", text)
    if m:  # 25/11/2026 is day first and 11/25/2026 month first; 11/02/2026 could be either, so it goes to review
        a, b, year = int(m[1]), int(m[2]), int(m[3])
        if a > 12 or (DATE_ORDER == "DMY" and b <= 12):
            return safe_date(year, b, a)
        if b > 12 or a == b or DATE_ORDER == "MDY":
            return safe_date(year, a, b)
    return None


def safe_date(y: int, mth: int, d: int) -> date | None:
    try:
        return date(y, mth, d)
    except ValueError:
        return None


MONTH = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*"
DATE_PATTERN = (rf"(\d{{4}}-\d{{1,2}}-\d{{1,2}}|{MONTH}\.?\s+\d{{1,2}},?\s+\d{{4}}|\d{{1,2}}[-\s]+{MONTH}\.?,?[-\s]+\d{{4}}"
                rf"|\d{{1,2}}[/.-]\d{{1,2}}[/.-]\d{{4}})")
INVOICE_DATE = (r"\b(?:invoice|issue|billing|bill)[^\S\n]*date|\bdate[^\S\n]+(?:of[^\S\n]+)?issued?"
                r"|\bissued(?:[^\S\n]+on)?|\bdated|(?<![^\n])[^\S\n]*date(?=[^\S\n]*[:\t\n])")  # "Date:" starting a line
DUE_DATE = r"\bdue(?:[^\S\n]*date)?(?:[^\S\n]+(?:by|on))?"


def find_date(label: str, text: str) -> re.Match | None:
    """A date behind its label: on the same line, or on the line below when the label ends its line with no other
    label beside it. Under a row of several labels, the date below may belong to another label."""
    return (re.search(rf"(?:{label})[^\S\n]*[:#.]?[^\S\n]*{DATE_PATTERN}", text, re.I)
            or re.search(rf"(?<![^\n])[^\t\n]*?(?:{label})[^\S\n]*:?[^\S\n]*\n\s*{DATE_PATTERN}", text, re.I))


def date_note(what: str, written: str) -> str:
    hint = " (day or month first?)" if re.fullmatch(r"\d{1,2}[/.-]\d{1,2}[/.-]\d{4}", written) else ""
    return f"{what} {written} not clear{hint}"


TERMS = (
    r"\b(\d{1,2}(?:\.\d+)?)\s*%?\s*/\s*(\d{1,2})\s*,?\s*n(?:et)?\s*/?\s*(\d{1,3})\b",          # 2/10 Net 30
    r"\bnet\s*(\d{1,3})\b(?![.,]\d|\s?(?:kg|lbs?|t|tons?)\b)",                                  # not "Net 750.00", "net 45 kg"
    r"\b(?:terms|payment|payable|pay|due)\b[^.\n]{0,25}?\b(?:in|within)\s+(\d{1,3})\s+days\b",  # due within 30 days
    r"\bterms\W+(\d{1,3})\s+days\b",                                                            # Terms: 30 days
)


def read_terms(text: str) -> tuple[str, int | None]:
    """Return the payment terms in short ("Net 30", "2/10 Net 30", "Due on receipt") and the days until due."""
    for i, pattern in enumerate(TERMS):
        m = re.search(pattern, text, re.I)
        if m and int(m[m.lastindex]) <= 120:
            days = int(m[m.lastindex])
            return (f"{m[1]}/{m[2]} Net {days}" if i == 0 else f"Net {days}"), days
    if re.search(r"\b(?:due|payable|pay(?:ment)?|terms)\b[^.\n]{0,15}\b(?:up)?on\s+receipt\b", text, re.I):
        return "Due on receipt", None
    return "", None


# ---------------------------------------------------------------- the amount to pay

# Every way to write a currency is turned into one code first, "500 dollars" into "500$" and "(500.00)" into "-500.00)".
CODE = r"(?<![A-Za-z])(?:CAD|USD)(?![A-Za-z])"
SPELLINGS = {
    "USD": r"(?i:\busd\b|\b(?:u\.?s\.?|american)[- ]dollars?\b)|\b(?:U\.?S\.?|American) (?i:funds|currency)\b"
           r"|(?<!PAY )(?<!OWE )(?<!SEND )\bU\.?S\.?(?= ?\$)"                  # US$500
           r"|(?:(?<=[\d$])|(?<=[\d$] ))(?:U\.?S\.?|American)(?!\w| [a-z])",   # $500 US, but not 200 US gallons
    "CAD": r"(?i:\bcad\b|\bcdn\b|\bcanadian[- ](?:dollars?|funds|currency)\b)|\bC(?:AN?)?(?= ?\$)",
    "$": r"(?i:(?<=\d)(?<!/100) dollars?\b)",
    "-": r"\((?=[\d,]+\.\d\d\))",
}
ALL_IN = re.compile(rf"(?:\bcurrency\W*|\b(?:prices|amounts) (?:are |shown )?in )({CODE})", re.I)  # Currency: USD
OTHER_DOLLAR = re.compile(r"[A-Za-z]\$|\b(?:AUD|HKD|MXN|NZD|SGD|U\.?S)\b")                        # A$500
OTHER_COUNTRY = {"CAD": r"\bUSA\b|\bU\.S\b", "USD": r"\bCanada\b"}

TAX = r"(?:tax(?:es)?|[ghpq]st|vat)\b"
LATER = r"(?! (?:if\b|after (?!tax|disc|[ghpq]st)))"  # "amount due after November 30" is not what to pay now
DUE = (r"\b(?:(?:amount|balance|payment|total|net) (?:now )?(?:due|owing|owed|payable|outstanding|remaining|to (?:pay|be paid))"
       r"|(?:due|payable) (?:now|today|(?:up)?on receipt))\b" + LATER)
BALANCE = r"\bbalance\b(?! sheet)"
TOTAL = (rf"(?<!sub )(?<![a-z]-)(?<!tax )(?<![ghpq]st )\btotal\b(?! (?:{TAX}|hours|hrs|weight|quantity|qty|units|pieces"
         r"|pallets|skids|distance|km|savings?|discounts?))" + LATER)


class Place(NamedTuple):
    """A place where the amount to pay can stand."""
    label: str        # the words in front of the amount
    before: str = ""  # words that may stand right before the label. Not "account balance": it can be another amount
    behind: str = ""  # words that may stand right behind it. Not "total to date"
    against: str = ""  # if an amount stands next to these words, the label alone does not tell how much to pay


PLACES = (  # the best place first
    Place(DUE, before="a and the your our this full net total invoice final remaining",
          # an older balance can be part of the amount due
          against=r"\b(?:previous|prior|last|opening|old) (?:amount|balance|total|invoice)\b"
                  r"|\bpast due\b(?! (?:invoice|account|payment|bill))|\bbalance (?:\w+ )?forward\b"
                  r"|\bon (?:your |the |this )?account\b"),
    Place(BALANCE, before="a and the invoice final remaining", behind="is of left"),
    Place(TOTAL, before="a and in the my your our this invoice order grand final",
          behind="is comes of for in this amount invoice price cost charge charges incl including inclusive with after",
          # after a payment the total is not what is left to pay
          against=r"(?<!be )\bpaid\b|(?<!direct )\bdeposits?\b(?! (?:it|the|to|into)\b)|\bcredit(?:s|ed)?\b(?! (?:card|limit))"
                  r"|(?<!in )\badvance\b|\bless\b(?! than)|\b(?:prepaid|retainer|received|holdback|up[- ]?front|to[- ]date)\b"
                  r"|(?<!late )(?<!arrange )(?<!send )(?<!make )(?<!remit )(?<!process )\b(?:payments?|instal+ments?)\b"
                  r".*?(?:(?:\$|CAD|USD) ?\d|\d\.\d\d)"),
    Place("",  # no label: the whole email must hold one amount only, and not a tax, fee, offer, limit or price
          against=rf"^\W*(?:total )?{TAX}(?! invoice)|\d%? off\b|\b(?:late (?:fees?|payments?|charges?)|overdue|interest"
                  r"|penalty|nsf|returned cheques?|discount|refund|sav(?:ed?|ings?)|gift|refer(?: a|rals?)|shipping on"
                  r"|orders? over|insur\w+|liab\w+|coverage|up to|minimum|maximum|limit|declared|value of|hourly|daily rate"
                  r"|unit (?:price|cost)|approx\w*|estimat\w+|quot\w+|(?<!be )paid|received|credits?(?! card)|raised|donat\w+"
                  r"|earn|win|won|prizes?|bonus|rewards?|worth|(?<!toll.)(?<!feel )free|start(?:s|ing)? (?:at|from)|as low as"
                  r"|last (?:invoice|order|payment)|bank (?:fees?|charges?)|fines?)\b"),
)
# An amount behind these words must be the same one: "This invoice: $500", "Invoice 1 of 3: $500", "Please pay $500",
# "Due November 30: $500".
SAME = re.compile(
    r"(?:^\W*(?:this|current) invoice(?: \w+)?|\b\d+ of \d+"
    r"|\b(?:please|kindly|to|you|now|must) (?:pay|remit|send|owe|arrange|make|process)|(?<!tax )(?<![ghpq]st )\b(?:due|payable))"
    r"(?: (?:us|the|this|a|total|full|net|amount|sum|balance|payment|for|of|is|by|on|now))*"
    rf"(?:\W*(?:(?:{'|'.join(MONTHS)})[a-z]*\.? \d\d?(?:,? \d{{4}})?|\d{{4}}-\d\d-\d\d))?"
    r"[^\w$]*(?=(?:\$|CAD|USD)\W*\d|\d[\d,]*\.\d\d)", re.I)
LATE_FEE = re.compile(  # "Payment due in 30 days, then a late fee of $25.00 applies"
    r"\b(?:late|overdue|nsf)(?: payment)? (?:fees?|charges?|penalty|interest)\b[^\d.]{0,20}[\d.,]+"
    r"|(?<![\d.,])[\d.,]+ (?:late|overdue|nsf)\b", re.I)
# Sentences that make every amount doubtful: the tax comes on top, it is a credit or a statement, the invoice is paid or
# cancelled, or "Amount due" has no amount.
DOUBT = re.compile(
    rf"\b{TAX}[^.]{{0,12}}\b(?:extra|not incl|excl|on top|(?:to|will) be added)|(?:\bnot|n['\u2019]t) incl\w* (?:\w+ )?{TAX}"
    r"|\b(?:prices|rates|amounts) (?:are )?excl|\bcredit (?:note|memo)\b|^\W*paid\b(?!.*(?:\$|CAD|USD|\d\.\d\d))"
    r"|^(?!.*\b(?:until|unless|if|once|when)\b).*\b(?:invoice\b.*(?: (?:been|is|was|already)|\d\W*) paid|paid in full)\b"
    r"|\bstatus\W*paid\b|^(?:\w+: *)*(?:(?:your|payment|monthly|account) )*(?:receipt|statement)\b(?! (?:date|period))"
    r"|\bstatement of account\b|\b(?:draft|not an?) (?:invoice|bill)\b|\binvoice\b.* (?<!be )(?:cancel+ed|void)\b"
    r"|^\W*void\b(?! che)|\b(?:card|account)\b.* (?:was|been) charged\b|^\W*thank(?:s| you) for your payment\b"
    r"|\bno payment (?:is )?(?:due|needed|required|necessary)\b|\bdo not pay\b(?! (?:by|in|with|cash)\b)"
    r"|^\W*(?:total )?(?:amount|balance|total) (?:now )?(?:due|owing|owed|payable|outstanding|remaining|to pay)\W*$", re.I)
ONLY_AMOUNT = r"\W*(?:(?:CAD|USD)\W*)?\d[\d,.]*\W*(?:CAD|USD)?\W*$"  # a line that holds only an amount
BELOW = re.compile(rf"(?<=[a-z:)])\s*\n(?={ONLY_AMOUNT}(?!\n{ONLY_AMOUNT}))", re.I | re.M)  # belongs to the words above it
SENTENCE_END = re.compile(r"(?<=[a-z\d)][.!?])(?<!cl\.)\s+(?=[A-Z])")  # but not after "incl."
INCLUDED = re.compile(r"\((?:incl|of which)[^()]*\)", re.I)          # (includes HST of $65.00)

NUMBER = re.compile(r"\d{1,3}(?:[.,]? \d{3}(?!\d))+(?:[.,]\d+)?|\d[\d.,]*")  # any way to write one, also 1 500,00
CLEAR_NUMBER = re.compile(r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d\d)?")          # 1,500.00 or 1500
CURRENCY_BEFORE = re.compile(rf"(?:\$|{CODE})[\s):]*$")                      # $500, CAD 500, (CAD): 500
CURRENCY_BEHIND = re.compile(rf"[\s(]*(?:\$|{CODE})(?![\s):]*\$?\s*\d)")     # 500 CAD, 500$
RATE = re.compile(rf"/(?!{CODE})[a-z]|(?:\s?{CODE})?\s?(?:per|each|ea)\b", re.I)  # 2.15/km, 80.00 per hour
UNCLEAR_BEFORE = re.compile(                                                 # -$500, 1'500, excl. HST: $500
    rf"[-\u2013\u2212](?:(?:{CODE}\s?)?\$\s?|{CODE}\s?)?$|\d['\u2019]$|\bexcl|\bbefore {TAX}", re.I)
UNCLEAR_BEHIND = re.compile(                                                 # 500-, 15k, 500 .50, 500 75, 500 CR, 500 + HST
    rf"[-\u2013\u2212]|(?!{CODE})[a-z]|\s?[.,]\d| \d\d(?![\d.,%/:-]| ?[a-z])"
    rf"|(?:\s?{CODE})?[\s(]*(?:\+|cr\b|plus\b|excl|before {TAX})", re.I)
NOT_OPEN = re.compile(rf"[\s:]*\((?:{CODE} ?\$?|\$) ?[\d,.]+\)|.*\d\W*paid\b", re.I)  # Total: ($500), Total: $500 PAID
NO_MONEY = re.compile(                                                       # a date, 14 pallets
    rf"\W*(?:\d{{4}}-\d|\d\d?[./-]\d\d?[./-]\d|\d\d? (?:{'|'.join(MONTHS)})|[\d.,]+ ?(?:%|(?:pallets?|skids?|pieces|pcs"
    r"|units?|items?|boxes|cartons|loads?|shipments?|hours?|hrs?|days?|km|kg|lbs?)\b))", re.I)


def money_at(text: str) -> list[tuple[int, float | None]]:
    """Every number with a currency, or with cents and no unit behind it, but no rates, with where it starts.
    None: an unclear amount."""
    found: list[tuple[int, float | None]] = []
    for m in NUMBER.finditer(text):
        number = m[0].rstrip(".,")
        before, behind = text[max(0, m.start() - 40):m.start()], text[m.end():m.end() + 20]
        cents = re.search(r"[.,]\d\d$", number) and not re.match(r"\s?[A-Za-z%]", behind)
        if (cents or CURRENCY_BEFORE.search(before) or CURRENCY_BEHIND.match(behind)) and not RATE.match(behind):
            unclear = UNCLEAR_BEFORE.search(before) or UNCLEAR_BEHIND.match(behind) or not CLEAR_NUMBER.fullmatch(number)
            found.append((m.start(), None if unclear else float(number.replace(",", ""))))
    return found


def amounts_in(text: str) -> list[float | None]:
    """Every number with a currency, or with cents and no unit behind it, but no rates. None: an unclear amount."""
    return [amount for _, amount in money_at(text)]


def amounts_at(place: Place, sentence: str) -> list[float | None]:
    """The amounts behind the label. None: there is an amount, but it is not certain that it is the one to pay."""
    if place.label:
        sentence = LATE_FEE.sub("", sentence)
    doubtful = [None] if any(amount != 0 for amount in amounts_in(sentence)) else []  # 0.00 changes nothing
    if place.against and re.search(place.against, sentence, re.I):
        return doubtful
    m = re.search(place.label, sentence, re.I)
    if not m:
        return []
    before, behind = sentence[:m.start()], sentence[m.end():]
    amounts = amounts_in(behind)
    if place.label and NOT_OPEN.match(behind):
        return doubtful
    for fine, word in ((place.before, re.search(r"([a-z]+) $", before, re.I)),
                       (place.behind, re.match(r" ([a-z]+)", behind, re.I))):
        if amounts and fine and word and word[1].lower() not in f"cad usd {fine}".split():
            return doubtful
    if place.label and not amounts and re.match(r"\W*\d", behind) and not NO_MONEY.match(behind):  # "Total: 565"
        return [None]
    return amounts


def read_amount(text: str) -> tuple[float | None, str, str]:
    """Return (amount, currency, note). Whatever is not certain stays empty, so the invoice goes to review."""
    for code, spelling in SPELLINGS.items():
        text = re.sub(spelling, code, text)
    text = INCLUDED.sub(lambda m: re.sub(r"\d", "", m[0]), text)
    text = BELOW.sub("\t", text)
    sentences = [part for line in text.splitlines() for part in SENTENCE_END.split(line)]
    found: list[tuple[str, float | None]] = []
    for place in PLACES:
        found = [(sentence, amount) for sentence in sentences for amount in amounts_at(place, sentence)]
        if found:
            found += [(sentence, amount) for sentence in sentences for m in SAME.finditer(sentence)
                      for amount in amounts_in(sentence[m.end():])[:1] if amount != 0]
            break
    amounts = {amount for _, amount in found}
    if not amounts:
        return None, "", ""
    if len(amounts - {None}) > 1:
        return None, "", "more than one amount found"
    if None in amounts or any(DOUBT.search(sentence) for sentence in sentences):
        return None, "", "amount not clear"
    amount = amounts.pop()
    lines = [line for line in text.splitlines() if line.strip()]
    for head, row in zip(lines, lines[1:]):  # "Amount due" in the head of a table: the row below must hold the same amount
        in_head = "\t" in head and not re.search(r"\d", head) and re.search(DUE, head, re.I)
        if in_head and amount not in (amounts_in(row) or [amount]):
            return None, "", "amount not clear"

    where = " ".join(sentence for sentence, _ in found)
    codes = set(re.findall(CODE, where)) or set(ALL_IN.findall(text))
    if len(codes) == 1:
        return amount, codes.pop(), ""
    other = (set(re.findall(CODE, text)) - {DEFAULT_CURRENCY} or OTHER_DOLLAR.search(where)
             or re.search(OTHER_COUNTRY[DEFAULT_CURRENCY], text))
    if "$" in where and not other:
        return amount, DEFAULT_CURRENCY, f"$ read as {DEFAULT_CURRENCY}"
    return amount, "", ""


# ---------------------------------------------------------------- tax and totals

TAX_NAME = re.compile(r"(?<![\w-])(?:sales tax|gst/hst|gst/pst|tps/tvq|[ghpq]st|vat|tps|tvq|tvh|tax(?:es)?)(?![\w-])", re.I)
TAX_SKIP = re.compile(r"\b(?:incl\w*|excl\w*|inclusive|exclusive|before|after|plus|pre|without|ex)\W*(?:of\W*)?$", re.I)
TAX_NO_AMOUNT = re.compile(r"\W{0,3}(?:id|number|no\b|#|reg\w*|account|acct|exempt|invoice|rate|code|status|incl)", re.I)
TAX_END = re.compile(rf"\n|[,;](?=\s+[A-Za-z])|\t(?!\s*(?:{CODE}|\$|-|\d))|(?<![\w-])(?:sub[- ]?total|total|balance"
                     rf"|amount|shipping|freight|delivery|discount|deposit|fees?|charges?)\b|{TAX_NAME.pattern}", re.I)


def read_tax(text: str) -> tuple[float | None, str, bool]:
    """Return (tax, note, unclear). Kinds of tax such as GST and PST are added up; an amount written twice counts
    once. No tax line: no tax and nothing unclear. A tax line whose amount is not clear makes the tax unclear."""
    for code, spelling in SPELLINGS.items():
        text = re.sub(spelling, code, text)
    parts: dict[float, str] = {}
    totals: set[float] = set()
    for m in TAX_NAME.finditer(text):
        before, rest = text[text.rfind("\n", 0, m.start()) + 1:m.start()], text[m.end():]
        if before.count("(") > before.count(")"):  # "(includes HST of $65.00)": only what the brackets hold
            segment = rest.split(")", 1)[0]
        elif TAX_SKIP.search(before) or TAX_NO_AMOUNT.match(rest):  # "incl. HST", "HST # 123456789 RT0001"
            continue
        else:  # up to the next label; "(13%)" in between holds no amount
            rest = re.sub(r"\([^()\n]*\)", lambda g: " " * len(g[0]), rest)
            end = TAX_END.search(rest)
            segment = rest[:end.start()] if end else rest
        segment = re.sub(rf"\bon\s+(?:{CODE}\s?)?\$?\s?[\d,]+\.\d\d", " ", segment, flags=re.I)  # 13% on $500.00
        found = money_at(segment)
        if not found or len(re.findall(r"[A-Za-z]{2,}", re.sub(CODE, "", segment[:found[0][0]]))) > 2:
            continue  # no amount, or one too far from the label to be the tax
        amounts = {amount for _, amount in found}
        if None in amounts or len(amounts) > 1:
            return None, "", True
        amount = amounts.pop()
        if re.search(r"\btotal\W*$", before, re.I) or re.match(r"[^\S\n]*total\b", rest, re.I):  # Total tax, Tax total
            totals.add(amount)
        else:
            parts.setdefault(amount, m[0].capitalize() if "tax" in m[0].lower() else m[0].upper())
    if totals:
        total = totals.pop()
        if totals or (parts and total not in parts and abs(sum(parts) - total) > 0.005):
            return None, "", True
        parts = {amount: name for amount, name in parts.items() if amount != total} or {total: ""}
    if not parts:
        return None, "", False
    note = "tax " + " + ".join(f"{name} {amount:,.2f}" for amount, name in parts.items()) if len(parts) > 1 else ""
    return round(sum(parts), 2), note, False


SUBTOTAL = re.compile(r"(?<![\w-])sub[- ]?total\b", re.I)
SUMS_END = re.compile(f"{TOTAL}|{DUE}", re.I)
MONEY = re.compile(rf"(?<![\d.,])(?P<minus>[-\u2013\u2212]\s?)?(?:{CODE}\s?)?\$?\s?"
                   r"(?P<number>(?:\d{1,3}(?:,\d{3})+|\d+)\.\d\d)(?![\d%]|\s%)")
TAKEN_OFF = re.compile(r"\b(?:discount|credit|rebate|less|deduct\w*|deposit|paid|payment)\b", re.I)


def money_value(m: re.Match) -> float:
    return float(m["number"].replace(",", ""))


def money_after(text: str, start: int) -> re.Match | None:
    """The amount right behind a label: on its line, or alone on the next line."""
    m = MONEY.search(text, start)
    if m:
        between = re.sub(rf"\([^()]*\)|{CODE}", "", text[start:m.start()])
        if between.count("\n") <= 1 and not re.search(r"[A-Za-z]{2}", between):
            return m
    return None


def check_totals(text: str, tax: float | None) -> str:
    """The subtotal, tax and other charges must add up to the total. Returns what doesn't add up; "" when it does, or
    when there is no subtotal to start from."""
    for code, spelling in SPELLINGS.items():
        text = re.sub(spelling, code, text)
    sub = SUBTOTAL.search(text)
    first = sub and money_after(text, sub.end())
    end = first and SUMS_END.search(text, first.end())
    last = end and money_after(text, end.end())
    if not last:
        return ""
    subtotal, total, added, label_start = money_value(first), money_value(last), 0.0, first.end()
    for m in MONEY.finditer(text, first.end(), end.start()):  # every amount between the subtotal and the total
        label, label_start = text[label_start:m.start()], m.end()
        if re.search(r"\btotal\b", label, re.I):  # "Total tax": the lines above it, added up
            continue
        added += -money_value(m) if m["minus"] or TAKEN_OFF.search(label) else money_value(m)
    if abs(subtotal + added - total) < 0.005 or (tax is not None and abs(subtotal + tax - total) < 0.005):
        return ""
    return f"totals don't add up: {subtotal + added:,.2f} expected, total says {total:,.2f}"


# ---------------------------------------------------------------- all details

def email_vendor(from_name: str, from_domain: str, text: str) -> str:
    """The name under the sign-off, else the sender's display name, else the domain."""
    m = re.search(r"(?:thanks|thank you|regards|best|sincerely),?\s*\n+\s*([^\n]{2,60})", text, re.I)
    if m and not re.search(r"@|\d{3}", m[1]):
        return m[1].strip()
    name = re.sub(r"\s+via\s+\S.*$", "", from_name, flags=re.I)  # "Ridgeway Pallets via an invoicing service"
    if name:
        # whole words only: "Northline Supply Billing" loses "Billing", "Cedar Freight" keeps its "ar"
        return re.sub(r"\s*\b(billing|accounts|ar|invoices?)\b.*$", "", name, flags=re.I).strip() or name
    if from_domain:
        return from_domain.split(".")[0].replace("-", " ").title()
    return ""


def extract(inv: Invoice, from_name: str, from_domain: str, text: str, vendor: str | None = None) -> Invoice:
    """Fill in the invoice from its text. For an email the vendor comes from the sender; for a PDF it is given."""
    # Invoice number: "INV-20418", "INV 99102", "INV-2026-0415", "Invoice #HP-7731", "Invoice No. SFS-1180",
    # "Invoice: NB-77120"
    numbers = re.findall(r"\bINV[-\s]?(?=[\d/-]*\d{3})\d+[A-Z]?(?:[-/](?:\d+[A-Z]?|[A-Z]))*\b", text, re.I)
    numbers += re.findall(r"invoice\s*(?:#|no\.?|number|id|:)\s*:?\s*((?=[A-Z/-]*\d)[A-Z0-9][A-Z0-9/-]+[A-Z0-9])",
                          text, re.I)
    numbers = [re.sub(r"\s", "-", number.upper()) for number in numbers]
    if len({re.sub(r"^INV|[^A-Z0-9]", "", number) for number in numbers}) == 1:
        inv.invoice_no = numbers[0]
    elif numbers:
        inv.notes.append("more than one invoice number found")

    m = re.search(r"\b(?:PO|P\.O\.|purchase order)\s*(?:#|no\.?|number)?[-\s#:.]*(\d{4,})\b", text, re.I)
    if m:
        inv.po_no = f"PO-{m[1]}"

    inv.amount, inv.currency, note = read_amount(text)
    if note:
        inv.notes.append(note)

    m = find_date(INVOICE_DATE, text)
    if m:
        inv.invoice_date = parse_date(m[1])
        if inv.invoice_date is None:
            inv.notes.append(date_note("invoice date", m[1]))

    # Due date: the date written on the invoice, else from the terms ("Net 30") and the invoice date or email date.
    m = find_date(DUE_DATE, text)
    if m:
        inv.due = parse_date(m[1])
        if inv.due is None:
            inv.notes.append(date_note("due date", m[1]))
    inv.terms, days = read_terms(text)
    if not m:
        start, since = (inv.invoice_date, "invoice date") if inv.invoice_date else (inv.received, "email date")
        if days is not None and start:
            inv.due = start + timedelta(days=days)
            inv.notes.append(f"due date: {since} + {days} days")
        elif inv.terms == "Due on receipt" and inv.invoice_date:
            inv.due = inv.invoice_date
            inv.notes.append("due date: invoice date (due on receipt)")

    inv.tax, note, unclear = read_tax(text)
    if unclear:
        inv.doubts.append("tax not clear")
    elif note:
        inv.notes.append(note)
    if inv.amount is not None:
        doubt = check_totals(text, inv.tax)
        if doubt:
            inv.doubts.append(doubt)

    inv.vendor = email_vendor(from_name, from_domain, text) if vendor is None else vendor
    return inv


# ---------------------------------------------------------------- Excel register

COMPANY_ENDINGS = {"inc", "incorporated", "ltd", "limited", "ltee", "llc", "llp", "lp", "co", "corp", "corporation",
                   "company", "plc"}


def vendor_key(vendor: str) -> str:
    """The vendor's name for finding duplicates: "Ridgeway Pallets Ltd." and "RIDGEWAY PALLETS" are the same vendor."""
    plain = unicodedata.normalize("NFKD", vendor).encode("ascii", "ignore").decode().lower()
    words = re.sub(r"[^a-z0-9&]+", " ", plain).split()
    while len(words) > 1 and words[-1] in COMPANY_ENDINGS:
        words.pop()
    return " ".join(words)


def open_register(path: Path):
    if not path.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = REGISTER_SHEET
        ws.append(HEADERS)
        log = wb.create_sheet(LOG_SHEET)
        log.append(LOG_HEADERS)
        return wb, ws, log
    wb = load_workbook(path)
    if REGISTER_SHEET not in wb.sheetnames or LOG_SHEET not in wb.sheetnames:
        sys.exit(f"{path} is not an AP register made by this tool. Give another file name with --register.")
    ws, log = wb[REGISTER_SHEET], wb[LOG_SHEET]
    if [c.value for c in ws[1]][:len(HEADERS)] != HEADERS or [c.value for c in log[1]][:len(LOG_HEADERS)] != LOG_HEADERS:
        sys.exit(f"{path} has other columns: an earlier version of this tool made it. "
                 "Give a new file name with --register, or move the old file to another folder.")
    return wb, ws, log


def existing_keys(ws) -> set[tuple[str, str]]:
    """Invoices already in the register: vendor and invoice number."""
    keys = set()
    vendor, number = COL["Vendor"] - 1, COL["Invoice #"] - 1
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[vendor] and row[number]:
            keys.add((vendor_key(str(row[vendor])), str(row[number]).strip().upper()))
    return keys


def processed_files(log) -> dict[str, str]:
    """Files read in earlier runs, from the run log: File ID and the name it had the first time."""
    done: dict[str, str] = {}
    for row in log.iter_rows(min_row=2, values_only=True):
        if len(row) > 4 and row[4]:
            done.setdefault(row[4], row[1])
    return done


def append_text(ws, values: list) -> None:
    """Add a row in which text stays text, also when it starts with "=" (text from an invoice is never a formula)."""
    ws.append(values)
    for cell in ws[ws.max_row]:
        if cell.data_type == "f":
            cell.data_type = "s"


def add_row(ws, inv: Invoice) -> None:
    r = ws.max_row + 1
    due = f"{get_column_letter(COL['Due date'])}{r}"
    values = {
        "Received": inv.received, "Vendor": inv.vendor or None, "Invoice #": inv.invoice_no or None,
        "Invoice date": inv.invoice_date, "PO #": inv.po_no or None, "Amount": inv.amount, "Tax": inv.tax,
        "Currency": inv.currency or None, "Terms": inv.terms or None, "Due date": inv.due,
        # Live formulas, so the register stays current every time it is opened.
        "Remind on": f'=IF({due}="","",WORKDAY({due},-{REMIND_DAYS_BEFORE}))',
        "Days to due": f'=IF({due}="","",{due}-TODAY())',
        "Status": "Needs review" if inv.reasons else
                  f'=IF({due}<TODAY(),"Overdue",IF({due}-TODAY()<=7,"Due this week","Open"))',
        "Review note": "; ".join(inv.reasons + inv.notes) or None,
        "Source file": inv.source_file,
    }
    for name, value in values.items():
        cell = ws.cell(r, COL[name], value)
        if cell.data_type == "f" and name not in FORMULAS:  # text from an invoice stays text, also when it starts with "="
            cell.data_type = "s"


WIDTHS = {"Received": 12, "Vendor": 30, "Invoice #": 14, "Invoice date": 14, "PO #": 12, "Amount": 13, "Tax": 11,
          "Currency": 11, "Terms": 14, "Due date": 12, "Remind on": 12, "Days to due": 13, "Status": 15,
          "Review note": 78, "Source file": 40}


def format_register(ws) -> None:
    for name, width in WIDTHS.items():
        ws.column_dimensions[get_column_letter(COL[name])].width = width
    last = ws.max_row
    for row in ws.iter_rows(min_row=1, max_row=last, max_col=len(HEADERS)):
        for c in row:
            c.font = Font(name="Arial", size=10, bold=(c.row == 1))
            c.alignment = Alignment(vertical="center")
    for r in range(2, last + 1):
        for name in ("Received", "Invoice date", "Due date", "Remind on"):
            ws.cell(r, COL[name]).number_format = "yyyy-mm-dd"
        for name in ("Amount", "Tax"):
            ws.cell(r, COL[name]).number_format = "#,##0.00"
        ws.cell(r, COL["Days to due"]).number_format = "0"
    ws.freeze_panes = "A2"
    # Rebuild the table so it always covers every row.
    end, rows = get_column_letter(len(HEADERS)), max(last, 2)
    for name in list(ws.tables):
        del ws.tables[name]
    table = Table(displayName="APRegister", ref=f"A1:{end}{rows}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    amber = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
    red = PatternFill("solid", start_color="F8CBAD", end_color="F8CBAD")
    status = get_column_letter(COL["Status"])
    ws.conditional_formatting.add(f"A2:{end}{rows}", FormulaRule(formula=[f'${status}2="Needs review"'], fill=amber))
    ws.conditional_formatting.add(f"A2:{end}{rows}", FormulaRule(formula=[f'${status}2="Overdue"'], fill=red))


def run(inbox: Path, register: Path) -> int:
    files = sorted(path for path in inbox.glob("*") if path.suffix.lower() in (".eml", ".pdf"))
    if not files:
        print(f"No .eml or .pdf files found in {inbox}")
        return 1
    register.parent.mkdir(parents=True, exist_ok=True)
    wb, ws, log = open_register(register)
    seen, done = existing_keys(ws), processed_files(log)
    stamp = datetime.now().replace(microsecond=0)
    added = review = dupes = 0
    for path in files:
        for doc in documents(path):
            if doc.file_id in done:
                dupes += 1
                same = "" if done[doc.file_id] == doc.source else f" (same file as {done[doc.file_id]})"
                append_text(log, [stamp, doc.source, "Skipped", f"file already processed{same}", doc.file_id])
                print(f"  skipped   {doc.source}: already processed{same}")
                continue
            done[doc.file_id] = doc.source
            inv = read_document(doc)
            key = (vendor_key(inv.vendor), inv.invoice_no.strip().upper())
            if all(key) and key in seen:
                dupes += 1
                append_text(log, [stamp, inv.source_file, "Skipped", f"duplicate of {inv.invoice_no} from {inv.vendor}",
                                  inv.file_id])
                print(f"  skipped   {inv.source_file}: already in the register ({inv.invoice_no})")
                continue
            add_row(ws, inv)
            seen.add(key)
            if inv.reasons:
                review += 1
                append_text(log, [stamp, inv.source_file, "Needs review", "; ".join(inv.reasons), inv.file_id])
                print(f"  REVIEW    {inv.source_file}: {'; '.join(inv.reasons)}")
            else:
                added += 1
                detail = f"{inv.vendor} {inv.invoice_no} {inv.currency} {inv.amount:,.2f} due {inv.due}"
                append_text(log, [stamp, inv.source_file, "Added", detail, inv.file_id])
                print(f"  added     {inv.source_file}: {inv.vendor}, {inv.invoice_no}, {inv.currency} {inv.amount:,.2f},"
                      f" due {inv.due}")
    format_register(ws)
    for c in log[1]:
        c.font = Font(name="Arial", size=10, bold=True)
    for col, w in zip("ABCDE", (20, 44, 14, 70, 18)):
        log.column_dimensions[col].width = w
    # Excel recalculates every formula (due-date status, reminders) when the file opens.
    wb.calculation.fullCalcOnLoad = True
    try:
        wb.save(register)
    except PermissionError:
        print(f"\nCould not save {register}: close it in Excel and run again. Nothing was added.")
        return 1
    needs = "needs" if review == 1 else "need"
    duplicates = "duplicate" if dupes == 1 else "duplicates"
    print(f"\n{added} added, {review} {needs} review, {dupes} {duplicates} skipped -> {register}")
    return 0


def main(argv: list[str] | None = None) -> int:
    global DEFAULT_CURRENCY, DATE_ORDER
    p = argparse.ArgumentParser(description="Add invoice emails (.eml) and PDF invoices to an Excel AP register.")
    p.add_argument("--inbox", type=Path, default=Path("sample_inbox"), help="folder with .eml and .pdf files")
    p.add_argument("--register", type=Path, default=Path("output/AP_register.xlsx"), help="Excel file to create or update")
    p.add_argument("--currency", type=str.upper, choices=("CAD", "USD"), default=DEFAULT_CURRENCY,
                   help="the currency of an amount that only says $ (default: %(default)s)")
    p.add_argument("--date-order", type=str.upper, choices=("DMY", "MDY"),
                   help="read a date like 11/02/2026 day first (DMY) or month first (MDY); without it, such dates go "
                        "to review")
    args = p.parse_args(argv)
    DEFAULT_CURRENCY, DATE_ORDER = args.currency, args.date_order or ""
    return run(args.inbox, args.register)


if __name__ == "__main__":
    raise SystemExit(main())
