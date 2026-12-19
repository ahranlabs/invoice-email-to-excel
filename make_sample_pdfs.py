"""
Builds the invented sample invoices in sample_pdfs/: five PDF invoices in different layouts, one of them a scan
with no text layer, and two emails with a PDF attached, the second a copy of an invoice already sent.
Every company, address, number and amount is invented.

    python make_sample_pdfs.py

The tests also use pdf_bytes() to make small PDFs of their own. Only the scanned sample needs Pillow.
"""

from __future__ import annotations

import io
from email.message import EmailMessage
from pathlib import Path

FOLDER = Path(__file__).parent / "sample_pdfs"
HEIGHT = 792  # a US Letter page is 612 x 792 points; every y below is measured from the top of the page


def text(x: float, y: float, words: str, size: float = 10, bold: bool = False) -> tuple:
    return ("text", x, y, words, size, bold)


def amount(right: float, y: float, figure: str, size: float = 10, bold: bool = False) -> tuple:
    """A figure such as "$1,240.00" that ends at x = right. In Helvetica, digits and $ are 0.556 of the size wide."""
    width = sum(278 if ch in ",. " else 333 if ch in "-()" else 556 for ch in figure) * size / 1000
    return text(right - width, y, figure, size, bold)


def rule(x0: float, y: float, x1: float) -> tuple:
    return ("line", x0, y, x1, y)


def shade(x: float, y: float, w: float, h: float) -> tuple:
    return ("fill", x, y, w, h)


NOTE = text(56, 770, "Sample with invented data - not a real company.", 7)


def pdf_bytes(pages: list[list[tuple]]) -> bytes:
    """A small PDF in Helvetica. Each page is a list of steps from text(), amount(), rule() and shade(), or
    ("image", jpeg, width, height) for a picture that fills the page."""
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", b"",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"]
    kids = []
    for steps in pages:
        content, images = [], []
        for step in steps:
            if step[0] == "text":
                _, x, y, words, size, bold = step
                words = words.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
                content.append(f"BT /F{2 if bold else 1} {size} Tf {x:.2f} {HEIGHT - y:.2f} Td ({words}) Tj ET")
            elif step[0] == "line":
                _, x0, y0, x1, y1 = step
                content.append(f"0.6 w {x0} {HEIGHT - y0} m {x1} {HEIGHT - y1} l S")
            elif step[0] == "fill":
                _, x, y, w, h = step
                content.append(f"0.93 g {x} {HEIGHT - y - h} {w} {h} re f 0 g")
            else:  # a picture over the whole page
                _, jpeg, w, h = step
                objects.append(b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceGray "
                               b"/BitsPerComponent 8 /Filter /DCTDecode /Length %d >>\nstream\n%s\nendstream"
                               % (w, h, len(jpeg), jpeg))
                images.append(len(objects))
                content.append(f"q 612 0 0 {HEIGHT} 0 0 cm /Im{len(images)} Do Q")
        stream = "\n".join(content).encode("cp1252")
        objects.append(b"<< /Length %d >>\nstream\n%s\nendstream" % (len(stream), stream))
        pictures = " ".join(f"/Im{i} {n} 0 R" for i, n in enumerate(images, start=1))
        objects.append((f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 {HEIGHT}] /Contents {len(objects)} 0 R "
                        "/Resources << /Font << /F1 3 0 R /F2 4 0 R >>"
                        + (f" /XObject << {pictures} >>" if images else "") + " >> >>").encode())
        kids.append(len(objects))
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(f'{k} 0 R' for k in kids)}] /Count {len(kids)} >>".encode()
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out += b"%d 0 obj\n%s\nendobj\n" % (number, body)
    start = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objects) + 1)
    out += b"".join(b"%010d 00000 n \n" % offset for offset in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objects) + 1, start)
    return bytes(out)


# ---------------------------------------------------------------- the samples

def ridgeway() -> bytes:
    """A row of labels over a row of values, a table of items, one tax."""
    page = [text(56, 64, "Ridgeway Pallets Ltd.", 20, True), text(448, 64, "INVOICE", 22, True),
            text(56, 82, "18 Sample Mill Road, Sampletown ON", 9), text(56, 94, "ar@ridgeway-pallets.example", 9),
            shade(50, 128, 512, 34)]
    for x, label, value in ((56, "Invoice #", "RP-2026-118"), (170, "Invoice date", "2026-10-28"),
                            (280, "Due date", "2026-11-27"), (390, "Terms", "Net 30"), (480, "PO #", "PO-48812")):
        page += [text(x, 140, label, 9, True), text(x, 155, value)]
    page += [text(56, 192, "Bill to", 9, True), text(56, 206, "Sample Distribution Inc."),
             text(56, 219, "400 Example Parkway, Sampleville ON"),
             text(56, 262, "Description", 9, True), text(334, 262, "Qty", 9, True), text(404, 262, "Unit price", 9, True),
             text(522, 262, "Amount", 9, True), rule(56, 268, 556)]
    for i, (what, qty, price, total) in enumerate((("48x40 pallets, heat treated", "120", "14.50", "1,740.00"),
                                                   ("Pallet repairs", "30", "6.00", "180.00"),
                                                   ("Delivery to your dock", "1", "85.00", "85.00"))):
        y = 284 + 16 * i
        page += [text(56, y, what), amount(350, y, qty), amount(446, y, price), amount(556, y, total)]
    page += [rule(380, 340, 556), text(380, 356, "Subtotal"), amount(556, 356, "2,005.00"),
             text(380, 372, "HST 13%"), amount(556, 372, "260.65"),
             text(380, 390, "Total CAD", 11, True), amount(556, 390, "2,265.65", 11, True),
             text(56, 440, "Thank you for your business. Payment by EFT or cheque.", 9), NOTE]
    return pdf_bytes([page])


def cobalt() -> bytes:
    """Labels beside their values, two taxes, a delivery charge, no due date: Net 15 from the invoice date."""
    page = [text(56, 64, "Cobalt Commercial Cleaning", 18, True),
            text(56, 82, "Unit 5, 880 Example Avenue, Sampleville BC", 9), text(56, 94, "billing@cobalt-cleaning.example", 9),
            text(56, 136, "INVOICE", 14, True)]
    for i, (label, value) in enumerate((("Invoice No.:", "CC-5521"), ("Date:", "November 3, 2026"), ("Terms:", "Net 15"),
                                        ("Customer:", "Sample Distribution Inc."))):
        page += [text(56, 162 + 14 * i, label, 10, True), text(150, 162 + 14 * i, value)]
    page += [text(56, 240, "Service", 9, True), text(522, 240, "Amount", 9, True), rule(56, 246, 556),
             text(56, 262, "Warehouse floor cleaning, October"), amount(556, 262, "$1,450.00"),
             text(56, 278, "Washroom supplies"), amount(556, 278, "$210.00"), rule(380, 300, 556)]
    for i, (label, value) in enumerate((("Subtotal", "$1,660.00"), ("GST 5%", "$83.00"), ("PST 7%", "$116.20"),
                                        ("Supplies delivery", "$25.00"))):
        page += [text(380, 316 + 16 * i, label), amount(556, 316 + 16 * i, value)]
    page += [text(380, 384, "Total", 11, True), amount(556, 384, "$1,884.20", 11, True),
             text(56, 430, "Please pay within 15 days of the invoice date.", 9), NOTE]
    return pdf_bytes([page])


def northbay() -> bytes:
    """Two pages, US dollars, early-payment terms, a deposit taken off the total."""
    one = [text(56, 62, "NORTHBAY ELECTRICAL SUPPLY", 16, True), text(56, 78, "2200 Example Boulevard, Sample City, NY", 9),
           text(452, 118, "INVOICE", 20, True)]
    for x, label, value in ((56, "Invoice", "NB-77120"), (180, "Date", "Oct 30, 2026"), (300, "Terms", "2/10 Net 30"),
                            (430, "PO Number", "55871")):
        one += [text(x, 150, label, 9, True), text(x, 165, value)]
    one += [text(56, 200, "Ship to", 9, True), text(56, 214, "Sample Distribution Inc., Dock 4"),
            text(56, 252, "Item", 9, True), text(120, 252, "Description", 9, True), text(350, 252, "Qty", 9, True),
            text(400, 252, "Unit price", 9, True), text(522, 252, "Amount", 9, True), rule(56, 258, 556)]
    for i, (item, what, qty, price, total) in enumerate((
            ("CB-20", "Circuit breaker, 20 A", "40", "38.50", "1,540.00"),
            ("LT-4FT", "LED tube, 4 ft", "200", "9.75", "1,950.00"),
            ("WR-12", "Wire, 12 AWG, 250 ft roll", "8", "170.00", "1,360.00"))):
        y = 274 + 16 * i
        one += [text(56, y, item), text(120, y, what), amount(366, y, qty), amount(446, y, price), amount(556, y, total)]
    one += [text(56, 340, "Continued on page 2", 9), NOTE]
    two = [text(56, 62, "Northbay Electrical Supply - invoice NB-77120 - page 2 of 2", 9)]
    for i, (label, value) in enumerate((("Subtotal", "$4,850.00"), ("Sales tax", "$0.00"), ("Freight", "$145.00"))):
        two += [text(380, 110 + 16 * i, label), amount(556, 110 + 16 * i, value)]
    two += [text(380, 162, "Total (USD)", 10, True), amount(556, 162, "$4,995.00", 10, True),
            text(380, 178, "Deposit received"), amount(556, 178, "-$1,000.00"),
            shade(374, 186, 188, 22), text(380, 201, "Amount due (USD)", 11, True), amount(556, 201, "$3,995.00", 11, True),
            text(56, 250, "2% discount if paid within 10 days of the invoice date.", 9), NOTE]
    return pdf_bytes([one, two])


def ironleaf() -> bytes:
    """Invoice details beside the bill-to address, and a total that doesn't match the lines above it."""
    page = [text(56, 64, "Ironleaf Logistics Inc.", 18, True), text(56, 82, "900 Sample Terminal Road, Sampleton ON", 9)]
    for i, (left, label, value) in enumerate((("Bill to:", "Invoice Number:", "IL-40518"),
                                              ("Sample Distribution Inc.", "Invoice Date:", "2026-11-05"),
                                              ("400 Example Parkway", "Due Date:", "2026-12-05"),
                                              ("Sampleville ON", "Payment Terms:", "Net 30"))):
        y = 124 + 14 * i
        page += [text(56, y, left, 10, i == 0), text(350, y, label, 10, True), text(470, y, value)]
    page += [text(56, 210, "Date", 9, True), text(140, 210, "Shipment", 9, True), text(230, 210, "Route", 9, True),
             text(524, 210, "Charge", 9, True), rule(56, 216, 556)]
    for i, (day, shipment, route, charge) in enumerate((
            ("2026-10-06", "SHP-1102", "Sampleton ON to Example City QC", "450.00"),
            ("2026-10-14", "SHP-1137", "Sampleton ON to Sample Harbour ON", "380.00"),
            ("2026-10-27", "SHP-1180", "Sampleton ON to Example Falls ON", "370.00"))):
        y = 232 + 16 * i
        page += [text(56, y, day), text(140, y, shipment), text(230, y, route), amount(556, y, charge)]
    page += [rule(380, 290, 556), text(380, 306, "Subtotal"), amount(556, 306, "$1,200.00"),
             text(380, 322, "HST (13%)"), amount(556, 322, "$156.00"),
             text(380, 340, "Total", 11, True), amount(556, 340, "$1,365.00", 11, True),  # 1,356.00 would be right
             text(56, 380, "Remit to: Ironleaf Logistics Inc., 900 Sample Terminal Road, Sampleton ON", 9), NOTE]
    return pdf_bytes([page])


def scanned() -> bytes:
    """A scan: only a picture of an invoice, with no text in the PDF to read."""
    from PIL import Image, ImageDraw, ImageFilter, ImageFont  # only this sample needs Pillow

    zoom = 150 / 72  # 150 dots per inch
    page = Image.new("L", (round(612 * zoom), round(HEIGHT * zoom)), 244)
    draw = ImageDraw.Draw(page)

    def font(size: float, bold: bool):
        for name in ("arialbd.ttf" if bold else "arial.ttf", "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf"):
            try:
                return ImageFont.truetype(name, round(size * zoom))
            except OSError:
                pass
        return ImageFont.load_default()

    for x, y, words, size, bold in (
            (56, 64, "Granite Bay Staffing", 18, True), (448, 64, "INVOICE", 18, True),
            (56, 82, "Suite 300, 12 Example Square, Sampleton ON", 9, False),
            (56, 130, "Invoice no.  GB-2291", 10, False), (56, 146, "Date:  2026-11-02", 10, False),
            (56, 162, "Terms:  Net 14", 10, False),
            (56, 214, "Warehouse associates, week of Oct 26: 96 hours at $31.25", 10, False), (500, 214, "3,000.00", 10, False),
            (380, 262, "Subtotal", 10, False), (500, 262, "3,000.00", 10, False),
            (380, 278, "HST 13%", 10, False), (512, 278, "390.00", 10, False),
            (380, 296, "Total", 11, True), (488, 296, "$3,390.00", 11, True),
            (56, 770, "Sample with invented data - not a real company.", 7, False)):
        draw.text((x * zoom, (y - size) * zoom), words, fill=35, font=font(size, bold))
    for y in (196, 246):
        draw.line((56 * zoom, y * zoom, 556 * zoom, y * zoom), fill=90, width=2)
    page = page.rotate(0.4, resample=Image.Resampling.BICUBIC, fillcolor=244).filter(ImageFilter.GaussianBlur(0.6))
    jpeg = io.BytesIO()
    page.save(jpeg, "JPEG", quality=70)
    return pdf_bytes([[("image", jpeg.getvalue(), page.width, page.height)]])


def pinecrest() -> bytes:
    """Invoice details in a box beside the sold-to address; "Amount due" at the bottom."""
    page = [text(56, 62, "PINECREST FUEL", 22, True), text(56, 78, "Fuel and lubricant delivery", 10),
            text(56, 90, "55 Example Depot Lane, Sample Falls ON", 9), shade(370, 116, 192, 64)]
    for i, (left, label, value) in enumerate((("Sold to", "Invoice #", "PF-30215"),
                                              ("Sample Distribution Inc.", "Invoice date", "Nov 8, 2026"),
                                              ("Yard 2, 400 Example Parkway", "Terms", "Net 10"),
                                              ("Sampleville ON", "Account", "SD-1009"))):
        y = 130 + 14 * i
        page += [text(56, y, left, 10, i == 0), text(380, y, label, 10, True), text(470, y, value)]
    page += [text(56, 222, "Product", 9, True), text(300, 222, "Litres", 9, True), text(390, 222, "Price/L", 9, True),
             text(522, 222, "Amount", 9, True), rule(56, 228, 556)]
    for i, (product, litres, price, total) in enumerate((("Diesel, clear", "1,450", "1.3149", "1,906.61"),
                                                         ("Diesel exhaust fluid", "60", "2.4512", "147.07"))):
        y = 244 + 16 * i
        page += [text(56, y, product), amount(326, y, litres), amount(424, y, price), amount(556, y, total)]
    page += [rule(380, 280, 556), text(380, 296, "Subtotal"), amount(556, 296, "2,053.68"),
             text(380, 312, "HST 13%"), amount(556, 312, "266.98"),
             text(380, 328, "Total"), amount(556, 328, "2,320.66"),
             shade(370, 340, 192, 24), text(380, 356, "Amount due (CAD)", 11, True),
             amount(556, 356, "$2,320.66", 11, True), NOTE]
    return pdf_bytes([page])


def email_with_pdf(sender: str, subject: str, sent: str, body: str, filename: str, pdf: bytes, boundary: str) -> bytes:
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = "Accounts Payable <ap@sample-distributor.example>"
    msg["Subject"] = subject
    msg["Date"] = sent
    msg.set_content(body)
    msg.add_attachment(pdf, maintype="application", subtype="pdf", filename=filename)
    msg.set_boundary(boundary)  # a fixed boundary, so the file is the same every time it is built
    return bytes(msg)


def main() -> None:
    FOLDER.mkdir(exist_ok=True)
    ridgeway_pdf = ridgeway()
    files = {
        "01 ridgeway-pallets.pdf": ridgeway_pdf,
        "02 cobalt-cleaning.pdf": cobalt(),
        "03 northbay-electrical.pdf": northbay(),
        "04 ironleaf-logistics.pdf": ironleaf(),
        "05 granite-bay-staffing-scan.pdf": scanned(),
        "06 pinecrest-fuel.eml": email_with_pdf(
            "Pinecrest Fuel Billing <billing@pinecrest-fuel.example>", "Invoice PF-30215", "Mon, 09 Nov 2026 07:45:00 -0500",
            "Hello,\n\nPlease find invoice PF-30215 attached.\n\nThank you,\nPinecrest Fuel\n", "PF-30215.pdf",
            pinecrest(), "sample-boundary-06"),
        "07 ridgeway-pallets-copy.eml": email_with_pdf(
            "Ridgeway Pallets <ar@ridgeway-pallets.example>", "Copy of invoice RP-2026-118",
            "Tue, 10 Nov 2026 14:05:00 -0500",
            "Hi,\n\nAs requested, a copy of invoice RP-2026-118 is attached.\n\nRegards,\nRidgeway Pallets\n",
            "RP-2026-118.pdf", ridgeway_pdf, "sample-boundary-07"),
    }
    for name, data in files.items():
        (FOLDER / name).write_bytes(data)
        print(f"  wrote  {FOLDER.name}/{name}")


if __name__ == "__main__":
    main()
