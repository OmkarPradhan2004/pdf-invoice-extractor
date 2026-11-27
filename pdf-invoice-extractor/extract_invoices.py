"""
extract_invoices.py
--------------------
Batch-extracts GST invoice data from PDFs in ../input_pdfs/
and exports a formatted Excel workbook to ../output/extracted_invoices.xlsx.

Fields extracted per invoice:
  File Name | Invoice Number | Invoice Date | Vendor Name |
  Taxable Amount | GST Amount | Grand Total

Errors are written cleanly to ../output/errors.log.
"""

from __future__ import annotations

import logging
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, numbers
from openpyxl.utils import get_column_letter

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent.parent
INPUT_DIR  = BASE_DIR / "input_pdfs"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
EXCEL_PATH = OUTPUT_DIR / "extracted_invoices.xlsx"
LOG_PATH   = OUTPUT_DIR / "errors.log"

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_PATH, mode="w", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger(__name__)

# ── Regex patterns ────────────────────────────────────────────────────────────
RE_INVOICE_NO   = re.compile(
    r"Invoice\s*No[.:]?\s*([A-Z0-9\-/]+)", re.IGNORECASE)
RE_INVOICE_DATE = re.compile(
    r"Invoice\s*Date[.:]?\s*(\d{1,2}[-/]\w{2,3}[-/]\d{2,4})", re.IGNORECASE)
RE_VENDOR = re.compile(
    r"([A-Z][A-Za-z\s&.,()'\-]{5,80}(?:Pvt\.?\s*Ltd\.?|Co\.|Agency|Works|Solutions|Services|Ltd\.))"
)
RE_TAXABLE      = re.compile(
    r"Taxable\s*Amount\s*[:\|]?\s*Rs\.?\s*([\d,]+\.?\d*)", re.IGNORECASE)
RE_GST          = re.compile(
    r"GST\s*@?\s*[\d.]+%?\s*[:\|]?\s*Rs\.?\s*([\d,]+\.?\d*)", re.IGNORECASE)
RE_GRAND_TOTAL  = re.compile(
    r"Grand\s*Total\s*[:\|]?\s*Rs\.?\s*([\d,]+\.?\d*)", re.IGNORECASE)


def _parse_amount(raw: str) -> Optional[float]:
    try:
        return float(raw.replace(",", "").strip())
    except (ValueError, AttributeError):
        return None


def extract_from_pdf(pdf_path: Path) -> dict:
    """Extract invoice fields from a single PDF.  Returns a dict."""
    result: dict = {
        "File Name":       pdf_path.name,
        "Invoice Number":  None,
        "Invoice Date":    None,
        "Vendor Name":     None,
        "Taxable Amount":  None,
        "GST Amount":      None,
        "Grand Total":     None,
    }

    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = "\n".join(
                page.extract_text() or "" for page in pdf.pages
            )
    except Exception as exc:
        logger.error("Cannot open PDF '%s': %s", pdf_path.name, exc)
        return result

    if not full_text.strip():
        logger.warning("'%s' produced no extractable text.", pdf_path.name)
        return result

    # Invoice Number
    m = RE_INVOICE_NO.search(full_text)
    result["Invoice Number"] = m.group(1).strip() if m else None

    # Invoice Date
    m = RE_INVOICE_DATE.search(full_text)
    result["Invoice Date"] = m.group(1).strip() if m else None

    # Vendor Name — may appear on same line as "Invoice No:" (pdfplumber merges columns)
    # Strategy 1: find line containing "Invoice No:" and take the left-side text
    vendor_found = False
    for line in full_text.splitlines():
        if re.search(r"Invoice\s*No", line, re.IGNORECASE):
            left_part = re.split(r"Invoice\s*No", line, flags=re.IGNORECASE)[0].strip()
            m2 = RE_VENDOR.search(left_part)
            if m2:
                result["Vendor Name"] = m2.group(1).strip()
                vendor_found = True
                break
    # Strategy 2: standalone line before GSTIN block
    if not vendor_found:
        gstin_pos = full_text.find("GSTIN:")
        search_text = full_text[:gstin_pos] if gstin_pos != -1 else full_text
        m2 = RE_VENDOR.search(search_text)
        if m2:
            result["Vendor Name"] = m2.group(1).strip()

    # Amounts
    m = RE_TAXABLE.search(full_text)
    result["Taxable Amount"] = _parse_amount(m.group(1)) if m else None

    m = RE_GST.search(full_text)
    result["GST Amount"] = _parse_amount(m.group(1)) if m else None

    m = RE_GRAND_TOTAL.search(full_text)
    result["Grand Total"] = _parse_amount(m.group(1)) if m else None

    return result


def _has_missing_fields(record: dict) -> list[str]:
    critical = ["Invoice Number", "Invoice Date", "Vendor Name",
                "Taxable Amount", "GST Amount", "Grand Total"]
    return [f for f in critical if record.get(f) is None]


# ── Excel Formatting ──────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT   = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
ALT_ROW_FILL  = PatternFill("solid", fgColor="DCE6F1")
CURRENCY_FMT  = '#,##0.00'
TOTAL_FONT    = Font(name="Calibri", bold=True, size=11)
TOTAL_FILL    = PatternFill("solid", fgColor="BDD7EE")


def _style_invoices_sheet(ws, num_rows: int) -> None:
    """Apply formatting to the Invoices sheet."""
    # Bold coloured header
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    currency_cols = {"Taxable Amount", "GST Amount", "Grand Total"}
    header_map = {cell.value: cell.column for cell in ws[1]}

    for row_idx in range(2, num_rows + 2):
        is_alt = (row_idx % 2 == 0)
        for cell in ws[row_idx]:
            col_name = ws.cell(1, cell.column).value
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if col_name in currency_cols and cell.value is not None:
                cell.number_format = CURRENCY_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            if is_alt:
                cell.fill = ALT_ROW_FILL

    # Auto-fit column widths
    for col in ws.columns:
        max_len = max(
            (len(str(c.value)) if c.value is not None else 0) for c in col
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

    # Freeze header row
    ws.freeze_panes = "A2"


def _add_summary_sheet(wb, records: list[dict]) -> None:
    """Create a Summary sheet."""
    ws = wb.create_sheet("Summary")

    df = pd.DataFrame(records)
    total_invoices  = len(df)
    total_taxable   = df["Taxable Amount"].sum()
    total_gst       = df["GST Amount"].sum()
    total_grand     = df["Grand Total"].sum()

    rows = [
        ("Metric", "Value"),
        ("Total Invoices Processed", total_invoices),
        ("Total Taxable Value (₹)", total_taxable),
        ("Total GST Amount (₹)", total_gst),
        ("Grand Total Sum (₹)", total_grand),
        ("Report Generated At", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]

    for r_idx, (label, value) in enumerate(rows, 1):
        c1 = ws.cell(r_idx, 1, label)
        c2 = ws.cell(r_idx, 2, value)
        if r_idx == 1:
            # Header row
            for c in (c1, c2):
                c.font = HEADER_FONT
                c.fill = HEADER_FILL
                c.alignment = Alignment(horizontal="center")
        elif isinstance(value, float):
            c2.number_format = CURRENCY_FMT
            c2.font = TOTAL_FONT
            c2.fill = TOTAL_FILL
            c2.alignment = Alignment(horizontal="right")
            c1.font = TOTAL_FONT
        else:
            c1.font = Font(name="Calibri", bold=True, size=11)
            c2.alignment = Alignment(horizontal="center")
            c2.font = Font(name="Calibri", size=11)

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 28
    ws.freeze_panes = "A2"


# ── Main ──────────────────────────────────────────────────────────────────────
def main() -> None:
    pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    if not pdf_files:
        logger.error("No PDF files found in %s", INPUT_DIR)
        sys.exit(1)

    logger.info("Found %d PDF file(s) in %s", len(pdf_files), INPUT_DIR)

    records: list[dict]      = []
    error_files: list[str]   = []

    for pdf_path in pdf_files:
        logger.info("Processing: %s", pdf_path.name)
        record = extract_from_pdf(pdf_path)
        missing = _has_missing_fields(record)
        if missing:
            msg = f"'{pdf_path.name}' — missing fields: {', '.join(missing)}"
            logger.warning("PARTIAL/ERROR  %s", msg)
            error_files.append(pdf_path.name)
        records.append(record)

    # Build DataFrame
    columns = ["File Name", "Invoice Number", "Invoice Date", "Vendor Name",
               "Taxable Amount", "GST Amount", "Grand Total"]
    df = pd.DataFrame(records, columns=columns)

    # Write to Excel
    df.to_excel(EXCEL_PATH, index=False, sheet_name="Invoices", engine="openpyxl")

    # Load back for styling
    wb = load_workbook(EXCEL_PATH)
    ws = wb["Invoices"]
    _style_invoices_sheet(ws, num_rows=len(df))
    _add_summary_sheet(wb, records)
    wb.save(EXCEL_PATH)

    # Summary log
    logger.info("=" * 60)
    logger.info("Extraction complete.")
    logger.info("  Total files processed : %d", len(pdf_files))
    logger.info("  Fully extracted       : %d", len(pdf_files) - len(error_files))
    logger.info("  Errors / partial      : %d", len(error_files))
    if error_files:
        logger.info("  Problem files         : %s", ", ".join(error_files))
    logger.info("  Excel output          : %s", EXCEL_PATH)
    logger.info("  Error log             : %s", LOG_PATH)
    logger.info("=" * 60)


if __name__ == "__main__":
    main()
