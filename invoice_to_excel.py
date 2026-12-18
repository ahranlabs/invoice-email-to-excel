"""
Invoice email to Excel AP register.

Reads invoice emails (.eml files) from a folder, extracts the vendor, invoice
number, PO number, amount, currency and due date, and adds one row per invoice
to an Excel accounts-payable (AP) register. Rows with missing or unclear details
are marked "Needs review" instead of guessed, and invoices already in the
register are skipped as duplicates.

Usage (Windows, macOS or Linux):
    pip install openpyxl
    python invoice_to_excel.py --inbox sample_inbox --register output/AP_register.xlsx

Run it again on the same inbox and nothing is added twice.
"""

from __future__ import annotations

import argparse
import html
import re
import sys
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
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:  # pragma: no cover - friendly message for first-time users
    sys.exit("openpyxl is not installed. Run:  pip install openpyxl")

REGISTER_SHEET = "AP Register"
LOG_SHEET = "Run log"
HEADERS = [
    "Received", "Vendor", "Invoice #", "PO #", "Amount", "Currency",
    "Due date", "Remind on", "Days to due", "Status", "Review note", "Source file",
]
REMIND_DAYS_BEFORE = 2  # payment reminder goes out this many days before the due date
DEFAULT_CURRENCY = "CAD"  # CAD or USD, for an amount that only says "$"

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], start=1)}


@dataclass
class Invoice:
    source_file: str
    received: date | None = None
    vendor: str = ""
    invoice_no: str = ""
    po_no: str = ""
    amount: float | None = None
    currency: str = ""
    due: date | None = None
    notes: list[str] = field(default_factory=list)

    @property
    def missing(self) -> list[str]:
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


# ---------------------------------------------------------------- reading email

def read_email(path: Path) -> tuple[str, str, str, date | None]:
    """Return (from_name, from_domain, plain_text_body, received_date)."""
    with path.open("rb") as fh:
        msg = BytesParser(policy=policy.default).parse(fh)
    name, addr = parseaddr(msg.get("From", ""))
    domain = addr.split("@")[-1] if "@" in addr else ""
    received = None
    if msg.get("Date"):
        try:
            received = parsedate_to_datetime(msg["Date"]).date()
        except (TypeError, ValueError):
            received = None
    # Read both the plain-text and the HTML part: many senders put the real
    # details only in the HTML version.
    parts = [f"Subject: {msg.get('Subject', '')}"]
    for kind in ("plain", "html"):
        part = msg.get_body(preferencelist=(kind,))
        if part is not None:
            content = part.get_content()
            parts.append((html_to_text(content) if kind == "html" else content).strip())
    return name.strip(), domain, clean("\n\n".join(parts)), received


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


# ---------------------------------------------------------------- extraction

def parse_date(text: str) -> date | None:
    text = text.strip().rstrip(".")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        return safe_date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r"([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})", text)
    if m and m[1][:3].lower() in MONTHS:
        return safe_date(int(m[3]), MONTHS[m[1][:3].lower()], int(m[2]))
    m = re.fullmatch(r"(\d{1,2})\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})", text)
    if m and m[2][:3].lower() in MONTHS:
        return safe_date(int(m[3]), MONTHS[m[2][:3].lower()], int(m[1]))
    return None  # numeric dates like 11/02/2026 are ambiguous, so they go to review


def safe_date(y: int, mth: int, d: int) -> date | None:
    try:
        return date(y, mth, d)
    except ValueError:
        return None


DATE_PATTERN = r"(\d{4}-\d{1,2}-\d{1,2}|[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4}|\d{1,2}\s+[A-Za-z]{3,9}\.?,?\s+\d{4})"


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


def amounts_in(text: str) -> list[float | None]:
    """Every number with a currency, or with cents and no unit behind it, but no rates. None: an unclear amount."""
    found: list[float | None] = []
    for m in NUMBER.finditer(text):
        number = m[0].rstrip(".,")
        before, behind = text[max(0, m.start() - 40):m.start()], text[m.end():m.end() + 20]
        cents = re.search(r"[.,]\d\d$", number) and not re.match(r"\s?[A-Za-z%]", behind)
        if (cents or CURRENCY_BEFORE.search(before) or CURRENCY_BEHIND.match(behind)) and not RATE.match(behind):
            unclear = UNCLEAR_BEFORE.search(before) or UNCLEAR_BEHIND.match(behind) or not CLEAR_NUMBER.fullmatch(number)
            found.append(None if unclear else float(number.replace(",", "")))
    return found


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
        return amount, DEFAULT_CURRENCY, f"currency assumed {DEFAULT_CURRENCY} ($ with no code)"
    return amount, "", ""


# ---------------------------------------------------------------- all details

def extract(inv: Invoice, from_name: str, from_domain: str, text: str) -> Invoice:
    # Invoice number: "INV-20418", "INV 99102", "INV-2026-0415", "Invoice #HP-7731", "Invoice No. SFS-1180"
    numbers = re.findall(r"\bINV[-\s]?(?=[\d/-]*\d{3})\d+[A-Z]?(?:[-/](?:\d+[A-Z]?|[A-Z]))*\b", text, re.I)
    numbers += re.findall(r"invoice\s*(?:#|no\.?|number)\s*:?\s*((?=[A-Z/-]*\d)[A-Z0-9][A-Z0-9/-]+[A-Z0-9])", text, re.I)
    numbers = [re.sub(r"\s", "-", number.upper()) for number in numbers]
    if len({re.sub(r"^INV|[^A-Z0-9]", "", number) for number in numbers}) == 1:
        inv.invoice_no = numbers[0]
    elif numbers:
        inv.notes.append("more than one invoice number found")

    m = re.search(r"\bPO[-\s#:]*(\d{4,})\b", text, re.I)
    if m:
        inv.po_no = f"PO-{m[1]}"

    inv.amount, inv.currency, note = read_amount(text)
    if note:
        inv.notes.append(note)

    # Due date: explicit date first, then payment terms like "Net 30" from the received date.
    m = re.search(r"due\s*(?:date)?\s*(?:by|on|:)?\s*:?\s*" + DATE_PATTERN, text, re.I)
    if m:
        inv.due = parse_date(m[1])
    if inv.due is None:
        m = re.search(r"\bnet\s*(\d{1,3})\b(?![.,]\d|\s?(?:kg|lbs?|t|tons?)\b)", text, re.I)  # not "Net 750.00", "net 45 kg"
        if m and int(m[1]) <= 120 and inv.received:
            inv.due = inv.received + timedelta(days=int(m[1]))
            inv.notes.append(f"due date from terms Net {m[1]}")

    # Vendor: the name under the sign-off, else the sender's display name, else the domain.
    m = re.search(r"(?:thanks|thank you|regards|best|sincerely),?\s*\n+\s*([^\n]{2,60})", text, re.I)
    if m and not re.search(r"@|\d{3}", m[1]):
        inv.vendor = m[1].strip()
    elif from_name:
        inv.vendor = re.sub(r"\s*(billing|accounts|ar|invoices?)\b.*$", "", from_name, flags=re.I).strip() or from_name
    elif from_domain:
        inv.vendor = from_domain.split(".")[0].replace("-", " ").title()
    return inv


def process_file(path: Path) -> Invoice:
    from_name, from_domain, text, received = read_email(path)
    inv = Invoice(source_file=path.name, received=received)
    return extract(inv, from_name, from_domain, text)


# ---------------------------------------------------------------- Excel register

def open_register(path: Path):
    if path.exists():
        wb = load_workbook(path)
        return wb, wb[REGISTER_SHEET], wb[LOG_SHEET]
    wb = Workbook()
    ws = wb.active
    ws.title = REGISTER_SHEET
    ws.append(HEADERS)
    log = wb.create_sheet(LOG_SHEET)
    log.append(["Run at", "Source file", "Result", "Detail"])
    return wb, ws, log


def existing_keys(ws) -> tuple[set[tuple[str, str]], set[str]]:
    """Invoices already in the register (vendor + number) and files already processed."""
    keys, files = set(), set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] and row[2]:
            keys.add((str(row[1]).strip().lower(), str(row[2]).strip().upper()))
        if row[11]:
            files.add(str(row[11]))
    return keys, files


def add_row(ws, inv: Invoice) -> None:
    r = ws.max_row + 1
    ws.cell(r, 1, inv.received)
    ws.cell(r, 2, inv.vendor or None)
    ws.cell(r, 3, inv.invoice_no or None)
    ws.cell(r, 4, inv.po_no or None)
    ws.cell(r, 5, inv.amount)
    ws.cell(r, 6, inv.currency or None)
    ws.cell(r, 7, inv.due)
    # Live formulas, so the register stays current every time it is opened.
    ws.cell(r, 8, f'=IF(G{r}="","",WORKDAY(G{r},-{REMIND_DAYS_BEFORE}))')
    ws.cell(r, 9, f'=IF(G{r}="","",G{r}-TODAY())')
    note = "; ".join(([f"missing {', '.join(inv.missing)}"] if inv.missing else []) + inv.notes)
    if inv.missing:
        ws.cell(r, 10, "Needs review")
    else:
        ws.cell(r, 10, f'=IF(G{r}<TODAY(),"Overdue",IF(G{r}-TODAY()<=7,"Due this week","Open"))')
    ws.cell(r, 11, note or None)
    ws.cell(r, 12, inv.source_file)


def format_register(ws) -> None:
    widths = [12, 26, 14, 11, 13, 9, 12, 12, 11, 15, 58, 34]  # the review note fits on one line
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    last = ws.max_row
    for row in ws.iter_rows(min_row=1, max_row=last):
        for c in row:
            c.font = Font(name="Arial", size=10, bold=(c.row == 1))
            c.alignment = Alignment(vertical="center")
    for r in range(2, last + 1):
        for col in (1, 7, 8):
            ws.cell(r, col).number_format = "yyyy-mm-dd"
        ws.cell(r, 5).number_format = "#,##0.00"
        ws.cell(r, 9).number_format = "0"
    ws.freeze_panes = "A2"
    # Rebuild the table so it always covers every row.
    for name in list(ws.tables):
        del ws.tables[name]
    table = Table(displayName="APRegister", ref=f"A1:L{max(last, 2)}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    amber = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
    red = PatternFill("solid", start_color="F8CBAD", end_color="F8CBAD")
    ws.conditional_formatting.add(f"A2:L{last}", FormulaRule(formula=[f'$J2="Needs review"'], fill=amber))
    ws.conditional_formatting.add(f"A2:L{last}", FormulaRule(formula=[f'$J2="Overdue"'], fill=red))


def run(inbox: Path, register: Path) -> int:
    files = sorted(inbox.glob("*.eml"))
    if not files:
        print(f"No .eml files found in {inbox}")
        return 1
    register.parent.mkdir(parents=True, exist_ok=True)
    wb, ws, log = open_register(register)
    seen, done_files = existing_keys(ws)
    stamp = datetime.now().replace(microsecond=0)
    added = review = dupes = 0
    for path in files:
        if path.name in done_files:
            dupes += 1
            log.append([stamp, path.name, "Skipped", "file already processed"])
            print(f"  skipped   {path.name}: already processed")
            continue
        inv = process_file(path)
        key = (inv.vendor.strip().lower(), inv.invoice_no.strip().upper())
        if inv.vendor and inv.invoice_no and key in seen:
            dupes += 1
            log.append([stamp, path.name, "Skipped", f"duplicate of {inv.invoice_no} from {inv.vendor}"])
            print(f"  skipped   {path.name}: already in the register ({inv.invoice_no})")
            continue
        add_row(ws, inv)
        seen.add(key)
        if inv.missing:
            review += 1
            log.append([stamp, path.name, "Needs review", "missing " + ", ".join(inv.missing)])
            print(f"  REVIEW    {path.name}: missing {', '.join(inv.missing)}")
        else:
            added += 1
            log.append([stamp, path.name, "Added", f"{inv.vendor} {inv.invoice_no} {inv.currency} {inv.amount:,.2f} due {inv.due}"])
            print(f"  added     {path.name}: {inv.vendor}, {inv.invoice_no}, {inv.currency} {inv.amount:,.2f}, due {inv.due}")
    format_register(ws)
    for c in log[1]:
        c.font = Font(name="Arial", size=10, bold=True)
    for col, w in zip("ABCD", (20, 34, 14, 60)):
        log.column_dimensions[col].width = w
    # Text from an email stays text, also when it starts with "=".
    for cell in (*ws["B"], *ws["L"], *log["B"], *log["D"]):
        if cell.data_type == "f":
            cell.data_type = "s"
    # Excel recalculates every formula (due-date status, reminders) when the file opens.
    wb.calculation.fullCalcOnLoad = True
    wb.save(register)
    needs = "needs" if review == 1 else "need"
    duplicates = "duplicate" if dupes == 1 else "duplicates"
    print(f"\n{added} added, {review} {needs} review, {dupes} {duplicates} skipped -> {register}")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Add invoice emails (.eml) to an Excel AP register.")
    p.add_argument("--inbox", type=Path, default=Path("sample_inbox"), help="folder with .eml files")
    p.add_argument("--register", type=Path, default=Path("output/AP_register.xlsx"), help="Excel file to create or update")
    args = p.parse_args(argv)
    return run(args.inbox, args.register)


if __name__ == "__main__":
    raise SystemExit(main())
