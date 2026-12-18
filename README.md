# Invoice email to Excel AP register (Python)

A working automation: it reads invoice emails, pulls out the details, and keeps an
accounts-payable (AP) register in Excel up to date. Built as a portfolio sample with
AI-assisted development, then tested.

## What it does

| Step | Result |
|---|---|
| Reads every `.eml` email in a folder | Plain-text and HTML emails both work |
| Extracts the invoice details | Vendor, invoice #, PO #, amount, currency, due date |
| Finds the amount to pay | The total or the balance due, not the subtotal, the tax or a late fee. In CAD or USD: a plain $ counts as CAD, the row says so, and one setting changes it |
| Works out a due date from terms | "Net 30" becomes a date 30 days after the email was received |
| Adds a row to `AP_register.xlsx` | With a live reminder date (2 business days before due), days to due and status |
| Flags problems instead of guessing | A detail that is missing or unclear, such as two amounts and no total, goes to "Needs review", highlighted in amber, with the reason |
| Skips duplicates | A re-sent invoice, or a file already processed, is never added twice |
| Keeps a run log | The "Run log" sheet records what happened to each email |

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

## Run it on Windows (free)

1. Install Python 3.10 or newer from python.org (tick "Add python.exe to PATH" during setup).
2. Open this folder, click the address bar, type `cmd` and press Enter.
3. Install the one library it needs:
   ```
   pip install openpyxl
   ```
4. `output\AP_register.xlsx` is already there from the sample run. To watch the script build it
   from scratch, delete that file first, then run:
   ```
   python invoice_to_excel.py --inbox sample_inbox --register output\AP_register.xlsx
   ```
5. Open `output\AP_register.xlsx` in Excel. Run step 4 again (without deleting the file):
   nothing is added twice.

To check that everything works, run the tests:
```
python -m unittest -v
```

## Files

| File | What it is |
|---|---|
| `invoice_to_excel.py` | The automation (about 500 lines, standard Python plus openpyxl) |
| `sample_inbox\` | 6 sample invoice emails: plain text, HTML, payment terms, a missing due date, a duplicate |
| `output\AP_register.xlsx` | The register produced by the sample run |
| `test_invoice_to_excel.py` | 25 automated tests |
| `requirements.txt` | The library list for `pip install -r requirements.txt` |
| `screenshots\` | 2 pictures for the portfolio: both runs live in the terminal, and the AP register in Excel |
| `video\` | A 72-second recording with captions: the sample emails, both runs live and the Excel register |

## How a client version would connect

- **Mailbox:** read new emails straight from Microsoft 365 (Microsoft Graph) or Gmail (Gmail API) instead of a folder, or use a Power Automate flow that saves invoice emails to a folder this script watches.
- **PDF invoices:** add text extraction for PDF attachments (for example with `pdfplumber`), then run the same extraction rules.
- **Vendors' wording:** every vendor writes invoices a little differently, so the rules are first tried on the client's own past emails and adjusted. Whatever stays unclear goes to a person.
- **Destination:** write to a shared Excel file in SharePoint or OneDrive, Google Sheets, or the client's accounting system instead of a local file.
- **Schedule:** run every 15 minutes with Windows Task Scheduler, or as a cloud job.

All sample vendors, emails and amounts are invented. The email addresses use the
reserved `.example` domain.
