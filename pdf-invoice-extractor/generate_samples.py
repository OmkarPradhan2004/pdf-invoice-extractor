"""
generate_samples.py
-------------------
Generates 5 realistic sample GST invoice PDFs into ../input_pdfs/
using fpdf2.  Invoice 5 is intentionally malformed to test error handling.
"""

from pathlib import Path
from fpdf import FPDF

OUTPUT_DIR = Path(__file__).parent.parent / "input_pdfs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


INVOICES = [
    {
        "invoice_number": "INV-2024-0011",
        "invoice_date": "01-Apr-2024",
        "vendor_name": "Sharma Tech Solutions Pvt. Ltd.",
        "gstin": "27AAACS1234A1Z5",
        "items": [
            ("Cloud Hosting Services", 12, 2500.00),
            ("SSL Certificate Renewal", 1, 4800.00),
        ],
        "taxable_amount": 34800.00,
        "gst_amount": 6264.00,
        "grand_total": 41064.00,
    },
    {
        "invoice_number": "INV-2024-0047",
        "invoice_date": "15-Jun-2024",
        "vendor_name": "Patel Office Supplies Co.",
        "gstin": "24AABCP5678B2Z3",
        "items": [
            ("A4 Paper Reams (500 sheets)", 20, 350.00),
            ("Printer Ink Cartridges", 5, 1200.00),
            ("Stapler Set", 3, 299.00),
        ],
        "taxable_amount": 14897.00,
        "gst_amount": 2681.46,
        "grand_total": 17578.46,
    },
    {
        "invoice_number": "INV-2024-0093",
        "invoice_date": "30-Aug-2024",
        "vendor_name": "Reddy Infrastructure Works",
        "gstin": "36AACCR9012C3Z1",
        "items": [
            ("Civil Maintenance Work", 1, 85000.00),
            ("Material Supply (Cement & Steel)", 1, 42000.00),
        ],
        "taxable_amount": 127000.00,
        "gst_amount": 22860.00,
        "grand_total": 149860.00,
    },
    {
        "invoice_number": "INV-2024-0128",
        "invoice_date": "10-Nov-2024",
        "vendor_name": "Mehra Digital Marketing Agency",
        "gstin": "07AADCM3456D4Z9",
        "items": [
            ("SEO Optimization Package", 1, 18000.00),
            ("Social Media Management (3 months)", 3, 7500.00),
            ("Content Creation - Blog Posts", 10, 800.00),
        ],
        "taxable_amount": 48500.00,
        "gst_amount": 8730.00,
        "grand_total": 57230.00,
    },
]

MALFORMED = {
    "note": "malformed",
    "invoice_number": "INV-2024-0199",
    # Intentionally missing: invoice_date, vendor_name, amounts
}


def _add_invoice(pdf: FPDF, inv: dict) -> None:
    """Render a full GST invoice on a new page."""
    pdf.add_page()

    # ── Header ────────────────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "B", 18)
    pdf.cell(0, 10, "TAX INVOICE", align="C", new_x="LMARGIN", new_y="NEXT")

    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, "www.invoiceportal.in  |  GST Compliant Document",
             align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(4)

    # ── Vendor + Invoice meta ─────────────────────────────────────────────────
    y_start = pdf.get_y()

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(95, 6, "Vendor Details", new_x="RIGHT", new_y="TOP")
    pdf.cell(95, 6, "Invoice Details", align="R",
             new_x="LMARGIN", new_y="NEXT")

    pdf.set_font("Helvetica", "", 10)
    vendor_lines = [
        inv["vendor_name"],
        f"GSTIN: {inv['gstin']}",
        "123, Industrial Area, Phase-II",
        "Mumbai - 400001, Maharashtra",
    ]
    inv_lines = [
        f"Invoice No: {inv['invoice_number']}",
        f"Invoice Date: {inv['invoice_date']}",
        "Due Date: 30 days from invoice date",
        "Payment Terms: Net-30",
    ]
    for vl, il in zip(vendor_lines, inv_lines):
        pdf.cell(95, 6, vl, new_x="RIGHT", new_y="TOP")
        pdf.cell(95, 6, il, align="R", new_x="LMARGIN", new_y="NEXT")

    pdf.ln(6)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(4)

    # ── Line items table ──────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "B", 10)
    col_w = [10, 90, 20, 30, 40]
    headers = ["#", "Description", "Qty", "Unit Price (Rs.)", "Amount (Rs.)"]
    for w, h in zip(col_w, headers):
        pdf.cell(w, 7, h, border=1)
    pdf.ln()

    pdf.set_font("Helvetica", "", 10)
    for i, (desc, qty, unit) in enumerate(inv.get("items", []), 1):
        row = [str(i), desc, str(qty), f"{unit:,.2f}", f"{qty * unit:,.2f}"]
        for w, val in zip(col_w, row):
            pdf.cell(w, 7, val, border=1)
        pdf.ln()

    pdf.ln(4)

    # ── Totals ────────────────────────────────────────────────────────────────
    right_x = 130
    def amount_row(label: str, amount: float, bold: bool = False) -> None:
        pdf.set_x(right_x)
        pdf.set_font("Helvetica", "B" if bold else "", 10)
        pdf.cell(40, 7, label, border=1)
        pdf.cell(30, 7, f"Rs. {amount:,.2f}", border=1, align="R")
        pdf.ln()

    amount_row("Taxable Amount", inv["taxable_amount"])
    amount_row(f"GST @ 18%", inv["gst_amount"])
    amount_row("Grand Total", inv["grand_total"], bold=True)

    pdf.ln(6)

    # ── Notes ─────────────────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "I", 9)
    pdf.cell(0, 6,
             "This is a computer-generated invoice and does not require a physical signature.",
             new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6,
             "Subject to Mumbai jurisdiction. E&OE.",
             new_x="LMARGIN", new_y="NEXT")


def _add_malformed_invoice(pdf: FPDF, inv: dict) -> None:
    """Render an intentionally malformed invoice (missing fields)."""
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, "TAX INVOICE", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)

    pdf.set_font("Helvetica", "", 10)
    pdf.cell(0, 6, f"Invoice No: {inv['invoice_number']}",
             new_x="LMARGIN", new_y="NEXT")
    # Intentionally omit date, vendor, amounts, and items
    pdf.ln(4)
    pdf.set_font("Helvetica", "I", 9)
    pdf.cell(0, 6, "[This document is incomplete - fields intentionally omitted for testing]",
             new_x="LMARGIN", new_y="NEXT")


def main() -> None:
    invoices_data = [
        (f"invoice_{i + 1:02d}.pdf", inv)
        for i, inv in enumerate(INVOICES)
    ]
    malformed_path = OUTPUT_DIR / "invoice_05_malformed.pdf"

    for filename, inv in invoices_data:
        pdf = FPDF(unit="mm", format="A4")
        pdf.set_margins(10, 15, 10)
        pdf.set_auto_page_break(auto=True, margin=15)
        _add_invoice(pdf, inv)
        path = OUTPUT_DIR / filename
        pdf.output(str(path))
        print(f"[OK] Generated: {path}")

    # Malformed PDF
    pdf = FPDF(unit="mm", format="A4")
    pdf.set_margins(10, 15, 10)
    _add_malformed_invoice(pdf, MALFORMED)
    pdf.output(str(malformed_path))
    print(f"[OK] Generated (malformed): {malformed_path}")

    print(f"\nAll sample PDFs saved to: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
