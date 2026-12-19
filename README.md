# Invoice emails and PDFs to an Excel AP register (Python)

A working automation: it reads invoice emails and PDF invoices, pulls out the details,
checks them, and keeps an accounts-payable (AP) register in Excel up to date. Built as a
portfolio sample with AI-assisted development, then tested.

## What it does

| Step | Result |
|---|---|
| Reads every `.eml` email and `.pdf` invoice in a folder | Plain-text and HTML emails, PDFs attached to emails, and PDF files. In a PDF, a row of labels over a row of values ("Invoice # · Date · Terms") keeps each value with its own label |
| Extracts the invoice details | Vendor, invoice #, invoice date, PO #, amount, tax, currency, payment terms, due date |
| Finds the amount to pay | The total or the balance due, not the subtotal, the tax or a late fee. In CAD or USD: a plain $ counts as CAD, the row says so, and one setting changes it |
| Reads the tax | GST, HST, PST, QST, VAT or sales tax. Two kinds, such as GST and PST, are added up and listed in the row |
| Checks the totals | Subtotal + tax + charges must equal the invoice total. If they don't, the row goes to review with both figures |
| Works out a due date from terms | "Net 30" or "2/10 Net 30" becomes a date 30 days after the invoice date, or after the email arrived when the invoice shows no date. "Due on receipt" uses the invoice date |
| Adds a row to `AP_register.xlsx` | With a live reminder date (2 business days before due), days to due and status |
| Flags problems instead of guessing | A missing or unclear detail, totals that don't add up, or a scanned PDF with no text goes to "Needs review", highlighted in amber, with the reason |
| Skips duplicates | A re-sent invoice, the same PDF under another name, or a file already processed is never added twice |
| Keeps a run log | The "Run log" sheet records what happened to each email and PDF |

Sample run on the 6 emails in `sample_inbox`:

```
  added     01 northline-supply.eml: Northline Supply, INV-20418, CAD 18,284.50, due 2026-11-15
  added     02 harbourview-packaging.eml: Harbourview Packaging, HP-7731, CAD 4,960.00, due 2026-11-19
  added     03 maple-freight.eml: Maple Freight Lines, INV-99102, CAD 2,315.75, due 2026-11-02
  REVIEW    04 lakeshore-office.eml: missing due date
  skipped   05 northline-supply-resend.eml: already in the register (INV-20418)
  added     06 summit-forklift.eml: Summit Forklift Services, SFS-1180, USD 1,240.00, due 2026-11-30

4 added, 1 needs review, 1 duplicate skipped -> output/AP_register.xlsx
```

Then on the 7 files in `sample_pdfs`, into the same register:

```
  added     01 ridgeway-pallets.pdf: Ridgeway Pallets Ltd., RP-2026-118, CAD 2,265.65, due 2026-11-27
  added     02 cobalt-cleaning.pdf: Cobalt Commercial Cleaning, CC-5521, CAD 1,884.20, due 2026-11-18
  added     03 northbay-electrical.pdf: NORTHBAY ELECTRICAL SUPPLY, NB-77120, USD 3,995.00, due 2026-11-29
  REVIEW    04 ironleaf-logistics.pdf: totals don't add up: 1,356.00 expected, total says 1,365.00
  REVIEW    05 granite-bay-staffing-scan.pdf: scanned PDF: no text to read (needs OCR)
  added     06 pinecrest-fuel.eml > PF-30215.pdf: Pinecrest Fuel, PF-30215, CAD 2,320.66, due 2026-11-18
  skipped   07 ridgeway-pallets-copy.eml > RP-2026-118.pdf: already processed (same file as 01 ridgeway-pallets.pdf)

4 added, 2 need review, 1 duplicate skipped -> output/AP_register.xlsx
```

## Run it on Windows (free)

1. Install Python 3.10 or newer from python.org (tick "Add python.exe to PATH" during setup).
2. Open this folder, click the address bar, type `cmd` and press Enter.
3. Install the two libraries it needs:
   ```
   pip install -r requirements.txt
   ```
4. `output\AP_register.xlsx` is already there from the sample runs. To watch the script build it
   from scratch, delete that file first, then run the emails and then the PDFs:
   ```
   python invoice_to_excel.py --inbox sample_inbox --register output\AP_register.xlsx
   python invoice_to_excel.py --inbox sample_pdfs --register output\AP_register.xlsx
   ```
5. Open `output\AP_register.xlsx` in Excel. Run step 4 again (without deleting the file):
   nothing is added twice.

Two settings, for invoices that need them:

| Setting | What it changes |
|---|---|
| `--currency USD` | A plain $ counts as US dollars instead of Canadian |
| `--date-order DMY` or `--date-order MDY` | A date like 11/02/2026 is read day first or month first. Without it, such a date goes to review (25/11/2026 and 11/25/2026 are clear either way) |

To check that everything works, run the tests:
```
python -m unittest -v
```

## Files

| File | What it is |
|---|---|
| `invoice_to_excel.py` | The automation (about 930 lines, standard Python plus openpyxl and pdfplumber) |
| `sample_inbox\` | 6 sample invoice emails: plain text, HTML, payment terms, a missing due date, a duplicate |
| `sample_pdfs\` | 5 sample PDF invoices in different layouts (labels over values, two taxes, two pages in US dollars, totals that don't add up, a scan with no text) and 2 emails with a PDF attached, one a copy of an invoice already read |
| `make_sample_pdfs.py` | Builds the files in `sample_pdfs\` (the scan also needs `pip install pillow`) |
| `output\AP_register.xlsx` | The register produced by the two sample runs |
| `test_invoice_to_excel.py` | 49 automated tests |
| `requirements.txt` | The library list for `pip install -r requirements.txt` |
| `screenshots\` | The email runs live in the terminal, and the AP register in Excel after both sample runs |
| `video\` | A 72-second recording with captions of the email sample run, made with the earlier email-only version: the sample emails, both runs live and the Excel register |

## How a client version would connect

- **Mailbox:** read new emails straight from Microsoft 365 (Microsoft Graph) or Gmail (Gmail API) instead of a folder, or use a Power Automate flow that saves invoice emails to a folder this script watches.
- **Scanned invoices:** add OCR for PDFs that are only a picture, then run the same extraction rules. Until then, a scan goes to review.
- **Vendors' layouts:** every vendor writes invoices a little differently, so the rules are first tried on the client's own past invoices and adjusted. Whatever stays unclear goes to a person.
- **Destination:** write to a shared Excel file in SharePoint or OneDrive, Google Sheets, or the client's accounting system instead of a local file.
- **Schedule:** run every 15 minutes with Windows Task Scheduler, or as a cloud job.

All sample vendors, emails, invoices and amounts are invented. The email addresses use the
reserved `.example` domain.
