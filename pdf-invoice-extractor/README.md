# PDF Invoice Extractor

A clean, modular Python 3.11+ tool that **generates realistic GST invoice PDFs** and **batch-extracts their data into a formatted Excel workbook**.

---

## Project Structure

```
EarnWork/
├── pdf-invoice-extractor/        ← project root
│   ├── .venv/                    ← virtual environment
│   ├── generate_samples.py       ← generates 5 sample GST invoice PDFs
│   ├── extract_invoices.py       ← extracts data → Excel + error log
│   └── README.md
│
├── input_pdfs/                   ← input PDFs (generated or your own)
│   ├── invoice_01.pdf
│   ├── invoice_02.pdf
│   ├── invoice_03.pdf
│   ├── invoice_04.pdf
│   └── invoice_05_malformed.pdf  ← intentionally incomplete (error handling demo)
│
└── output/
    ├── extracted_invoices.xlsx   ← formatted Excel workbook
    └── errors.log                ← clean log of skipped/partial files
```

---

## Requirements

- Python 3.11+
- Dependencies (auto-installed in `.venv`):

| Package | Purpose |
|---|---|
| `fpdf2` | Generate sample invoice PDFs |
| `pdfplumber` | Extract text from PDFs |
| `pandas` | Tabular data handling |
| `openpyxl` | Write & style the Excel workbook |

---

## Setup

```powershell
# From the project root
cd pdf-invoice-extractor

# Create and activate the virtual environment
python -m venv .venv
.venv\Scripts\Activate.ps1      # Windows PowerShell
# source .venv/bin/activate     # macOS / Linux

# Install dependencies
pip install fpdf2 pdfplumber pandas openpyxl
```

---

## Usage

### Step 1 — Generate sample invoices

```powershell
python generate_samples.py
```

Creates **5 GST invoice PDFs** in `../input_pdfs/`:

| File | Description |
|---|---|
| `invoice_01.pdf` | Sharma Tech Solutions — cloud services |
| `invoice_02.pdf` | Patel Office Supplies — stationery |
| `invoice_03.pdf` | Reddy Infrastructure Works — civil work |
| `invoice_04.pdf` | Mehra Digital Marketing Agency |
| `invoice_05_malformed.pdf` | Intentionally incomplete (missing fields) |

---

### Step 2 — Extract invoice data

```powershell
python extract_invoices.py
```

Scans **all `.pdf` files** in `../input_pdfs/` and produces:

#### `../output/extracted_invoices.xlsx`

**Sheet 1 — Invoices**

| Column | Description |
|---|---|
| File Name | Source PDF filename |
| Invoice Number | e.g. `INV-2024-0011` |
| Invoice Date | e.g. `01-Apr-2024` |
| Vendor Name | Extracted vendor / supplier name |
| Taxable Amount | Base amount (Rs.) — currency formatted |
| GST Amount | 18% GST (Rs.) — currency formatted |
| Grand Total | Final payable (Rs.) — currency formatted |

- Bold dark-blue headers, alternating row fills
- Auto-adjusted column widths
- Currency number format (`#,##0.00`)
- Frozen first row

**Sheet 2 — Summary**

| Metric | Value |
|---|---|
| Total Invoices Processed | 5 |
| Total Taxable Value (Rs.) | Sum of all taxable amounts |
| Total GST Amount (Rs.) | Sum of all GST amounts |
| Grand Total Sum (Rs.) | Sum of all grand totals |
| Report Generated At | Timestamp |

#### `../output/errors.log`

Lists any files with missing or unreadable fields — the script **never crashes**, it logs and continues.

```
2026-11-27 18:40:54  WARNING   PARTIAL/ERROR  'invoice_05_malformed.pdf' — missing fields: Invoice Date, Vendor Name, Taxable Amount, GST Amount, Grand Total
```

---

## Using Your Own PDFs

Drop any GST-formatted `.pdf` files into `../input_pdfs/` and re-run:

```powershell
python extract_invoices.py
```

The extractor looks for these patterns in the PDF text:

| Field | Pattern matched |
|---|---|
| Invoice Number | `Invoice No: INV-XXXX-XXXX` |
| Invoice Date | `Invoice Date: DD-Mon-YYYY` |
| Vendor Name | Line containing company suffix (Pvt. Ltd., Co., Agency, Works…) |
| Taxable Amount | `Taxable Amount Rs. X,XXX.XX` |
| GST Amount | `GST @ 18% Rs. X,XXX.XX` |
| Grand Total | `Grand Total Rs. X,XXX.XX` |

> **Tip:** If your PDFs use different field labels, edit the `RE_*` regex constants near the top of `extract_invoices.py`.

---

## Error Handling

| Scenario | Behaviour |
|---|---|
| PDF cannot be opened / corrupted | Logged to `errors.log`, row included with `NaN` values |
| PDF has no extractable text (image-only/scanned) | Logged as warning, skipped |
| One or more fields missing | Logged with field names, partial row still written to Excel |
| No PDFs in input folder | Script exits with a clear error message |

---

## Extending the Project

- **Add more field extractions** — edit the `RE_*` constants in `extract_invoices.py`
- **Support scanned PDFs** — integrate `pytesseract` + `pdf2image` for OCR
- **Email the report** — pipe `EXCEL_PATH` into `smtplib` after extraction
- **Schedule it** — use Windows Task Scheduler or cron to run nightly

---

## License

MIT — free to use and modify.
