# Bulk PDF Generator — Invoices & Certificates

**Turn one Excel sheet into hundreds of professional, branded PDFs in seconds — invoices for every customer or certificates for every participant.**

Writing 60 invoices or 200 certificates by hand takes a full day and invites typos. Here you fill in an Excel sheet (or export one from your system) and run one command.

| Invoice | Certificate |
|---|---|
| ![Invoice](docs/invoice.png) | ![Certificate](docs/certificate.png) |

## Invoices — `make_invoices.py`

- Rows with the same **Invoice No** become one invoice with all its lines
- Company details, currency, tax rate (e.g. 14% VAT), payment terms and brand colour come from a **Settings** sheet — no code changes needed
- Calculates subtotal, tax, total and due date
- Produces **one PDF per invoice** (named `INV-2026-0001_Customer.pdf`), **one combined PDF** for printing, and an **Excel log** with every total
- **Safety first:** an invoice with a non-numeric quantity/price, no customer, or two different customers is **not generated** — it's listed in the log with the exact row and reason, so a wrong invoice is never sent

```
Generated 59 invoices (997,842.00 EGP incl. tax)
  SKIPPED INV-2026-0007: row 19: qty/price not a number ('two', 2500)
```

## Certificates — `make_certificates.py`

- One personalised certificate per name, with completion date and optional grade
- Long names shrink automatically to fit
- Every certificate gets a **unique ID** (e.g. `CERT-2026-7FE22CC4`) and is recorded in an Excel **register**, so certificates can be verified later
- One PDF per person + one combined PDF for printing

## Quick start

```bash
pip install -r requirements.txt
python generate_sample_data.py          # creates data/invoices_input.xlsx and data/certificates_input.xlsx
python make_invoices.py                 # -> output/invoices/
python make_certificates.py             # -> output/certificates/
```

Use your own files with `--input your_file.xlsx --output some/folder`.

## Input format

**Invoices** — `Lines` sheet: `Invoice No, Date, Customer, Email, Address, Description, Qty, Unit Price`
**Certificates** — `Participants` sheet: `Name, Completion Date, Grade`
Both workbooks have a `Settings` sheet with two columns: `Setting | Value`.

## Tech

Python · ReportLab (PDF) · pandas

## Author

Mohamed Gohar — Python automation, document generation and Excel reporting.

More projects: [mo-gohar.github.io](https://mo-gohar.github.io)
