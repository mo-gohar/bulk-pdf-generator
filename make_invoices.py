"""
Bulk Invoice Generator
======================

Turn one Excel sheet of invoice lines into professional PDF invoices -
one file per invoice, plus a combined PDF for printing and an Excel log.

Input workbook (see data/invoices_input.xlsx):
  Settings sheet : company name/address/email/phone, currency, tax_rate,
                   tax_label, payment_terms_days, brand_color, payment_note,
                   footer_note
  Lines sheet    : Invoice No, Date, Customer, Email, Address,
                   Description, Qty, Unit Price
                   (rows with the same Invoice No become one invoice)

Safety checks: an invoice is NOT generated if any of its lines has a
non-numeric quantity/price or if no customer name can be found - it is
listed in the log with the reason, so nothing wrong is ever sent out.

Usage:
    python make_invoices.py --input data/invoices_input.xlsx --output output/invoices
"""

from __future__ import annotations

import argparse
import re
from datetime import timedelta
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

REQUIRED = ["Invoice No", "Date", "Customer", "Description", "Qty", "Unit Price"]


def read_settings(path: Path) -> dict:
    s = pd.read_excel(path, sheet_name="Settings")
    return {str(k).strip(): ("" if pd.isna(v) else v) for k, v in zip(s.iloc[:, 0], s.iloc[:, 1])}


def safe_filename(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text).strip("_.")


def build_invoices(lines: pd.DataFrame) -> tuple[list[dict], list[dict]]:
    ok, problems = [], []
    lines = lines.copy()
    lines["Qty_num"] = pd.to_numeric(lines["Qty"], errors="coerce")
    lines["Price_num"] = pd.to_numeric(lines["Unit Price"], errors="coerce")
    lines["Date"] = pd.to_datetime(lines["Date"], errors="coerce")

    for inv_no, g in lines.groupby("Invoice No", sort=True):
        reasons = []
        bad_num = g[g["Qty_num"].isna() | g["Price_num"].isna()]
        for idx, r in bad_num.iterrows():
            reasons.append(f"row {idx + 2}: qty/price not a number ({r['Qty']!r}, {r['Unit Price']!r})")
        customer = g["Customer"].dropna().astype(str).str.strip()
        customer = customer[customer != ""]
        if customer.empty:
            reasons.append("no customer name")
        elif customer.nunique() > 1:
            reasons.append(f"different customers on one invoice: {', '.join(customer.unique())}")
        if g["Date"].isna().all():
            reasons.append("no valid date")
        if reasons:
            problems.append({"Invoice No": inv_no, "Status": "NOT generated",
                             "Reason": "; ".join(reasons)})
            continue

        first = lambda col: next((v for v in g[col] if pd.notna(v) and str(v).strip()), "")  # noqa: E731
        items = [{"desc": r["Description"], "qty": r["Qty_num"], "price": r["Price_num"],
                  "amount": r["Qty_num"] * r["Price_num"]} for _, r in g.iterrows()]
        ok.append({
            "no": str(inv_no), "date": g["Date"].min(), "customer": customer.iloc[0],
            "email": first("Email") if "Email" in g else "",
            "address": first("Address") if "Address" in g else "",
            "items": items, "subtotal": sum(i["amount"] for i in items),
        })
    return ok, problems


# ------------------------------------------------------------------ PDF layout
def styles(brand: colors.Color) -> dict:
    base = getSampleStyleSheet()
    return {
        "company": ParagraphStyle("company", parent=base["Normal"], fontName="Helvetica-Bold",
                                  fontSize=18, textColor=brand, leading=22),
        "small": ParagraphStyle("small", parent=base["Normal"], fontSize=9, leading=12,
                                textColor=colors.HexColor("#4B5563")),
        "title": ParagraphStyle("title", parent=base["Normal"], fontName="Helvetica-Bold",
                                fontSize=26, textColor=brand, alignment=TA_RIGHT, leading=30),
        "label": ParagraphStyle("label", parent=base["Normal"], fontName="Helvetica-Bold",
                                fontSize=8, textColor=colors.HexColor("#6B7280"), leading=11),
        "body": ParagraphStyle("body", parent=base["Normal"], fontSize=10, leading=13),
        "right": ParagraphStyle("right", parent=base["Normal"], fontSize=10, leading=13,
                                alignment=TA_RIGHT),
    }


def invoice_flowables(inv: dict, cfg: dict, st: dict, brand: colors.Color) -> list:
    cur = str(cfg.get("currency", ""))
    rate = float(cfg.get("tax_rate", 0) or 0)
    terms = int(cfg.get("payment_terms_days", 14) or 0)
    money = lambda x: f"{x:,.2f} {cur}"  # noqa: E731
    tax = inv["subtotal"] * rate
    total = inv["subtotal"] + tax
    due = inv["date"] + timedelta(days=terms)

    header = Table([[
        [Paragraph(str(cfg.get("company_name", "")), st["company"]),
         Paragraph(f"{cfg.get('company_address', '')}<br/>{cfg.get('company_email', '')}"
                   f"<br/>{cfg.get('company_phone', '')}", st["small"])],
        Paragraph("INVOICE", st["title"]),
    ]], colWidths=[110 * mm, 70 * mm])
    header.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))

    bill_to = [Paragraph("BILL TO", st["label"]),
               Paragraph(f"<b>{inv['customer']}</b>", st["body"]),
               Paragraph(str(inv["address"]), st["small"]),
               Paragraph(str(inv["email"]), st["small"])]
    meta = Table([
        [Paragraph("INVOICE NO", st["label"]), Paragraph(inv["no"], st["right"])],
        [Paragraph("DATE", st["label"]), Paragraph(f"{inv['date']:%d %b %Y}", st["right"])],
        [Paragraph("DUE DATE", st["label"]), Paragraph(f"<b>{due:%d %b %Y}</b>", st["right"])],
    ], colWidths=[28 * mm, 42 * mm])
    meta.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0),
                              ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                              ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    info = Table([[bill_to, meta]], colWidths=[110 * mm, 70 * mm])
    info.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                              ("LEFTPADDING", (0, 0), (-1, -1), 0),
                              ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))

    rows = [["#", "Description", "Qty", "Unit price", "Amount"]]
    for i, it in enumerate(inv["items"], 1):
        qty = f"{it['qty']:g}"
        rows.append([str(i), Paragraph(str(it["desc"]), st["body"]), qty,
                     money(it["price"]), money(it["amount"])])
    items = Table(rows, colWidths=[10 * mm, 88 * mm, 16 * mm, 33 * mm, 33 * mm], repeatRows=1)
    zebra = [("BACKGROUND", (0, r), (-1, r), colors.HexColor("#F3F6FA"))
             for r in range(2, len(rows), 2)]
    items.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), brand),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LINEBELOW", (0, -1), (-1, -1), 0.6, colors.HexColor("#D1D5DB")),
        *zebra,
    ]))

    totals = Table([
        ["Subtotal", money(inv["subtotal"])],
        [f"{cfg.get('tax_label', 'Tax')} ({rate:.0%})", money(tax)],
        ["Total due", money(total)],
    ], colWidths=[40 * mm, 40 * mm], hAlign="RIGHT")
    totals.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("FONTNAME", (0, 2), (-1, 2), "Helvetica-Bold"),
        ("FONTSIZE", (0, 2), (-1, 2), 12),
        ("TEXTCOLOR", (0, 2), (-1, 2), colors.white),
        ("BACKGROUND", (0, 2), (-1, 2), brand),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))

    return [header, Spacer(1, 10 * mm), info, Spacer(1, 9 * mm), items, Spacer(1, 5 * mm),
            totals, Spacer(1, 12 * mm),
            Paragraph("PAYMENT", st["label"]),
            Paragraph(f"Please pay within {terms} days. {cfg.get('payment_note', '')}", st["small"]),
            Spacer(1, 6 * mm),
            Paragraph(str(cfg.get("footer_note", "")), st["body"])]


def footer(cfg: dict, brand: colors.Color):
    def draw(canvas, doc):
        canvas.saveState()
        canvas.setFillColor(brand)
        canvas.rect(0, A4[1] - 6 * mm, A4[0], 6 * mm, stroke=0, fill=1)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        canvas.drawString(15 * mm, 10 * mm,
                          f"{cfg.get('company_name', '')} · {cfg.get('company_email', '')}")
        canvas.drawRightString(A4[0] - 15 * mm, 10 * mm, f"Page {doc.page}")
        canvas.restoreState()
    return draw


def make_doc(path: Path, title: str) -> SimpleDocTemplate:
    return SimpleDocTemplate(str(path), pagesize=A4, title=title, author="",
                             leftMargin=15 * mm, rightMargin=15 * mm,
                             topMargin=18 * mm, bottomMargin=20 * mm)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate PDF invoices from Excel.")
    parser.add_argument("--input", default="data/invoices_input.xlsx")
    parser.add_argument("--output", default="output/invoices")
    parser.add_argument("--no-combined", action="store_true", help="skip the all-in-one PDF")
    args = parser.parse_args()

    cfg = read_settings(Path(args.input))
    lines = pd.read_excel(args.input, sheet_name="Lines")
    missing = [c for c in REQUIRED if c not in lines.columns]
    if missing:
        raise SystemExit(f"Lines sheet is missing column(s): {missing}")

    brand = colors.HexColor(str(cfg.get("brand_color", "#1F3A5F")))
    st = styles(brand)
    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)

    invoices, problems = build_invoices(lines)
    log = []
    for inv in invoices:
        path = out / f"{safe_filename(inv['no'])}_{safe_filename(inv['customer'])}.pdf"
        doc = make_doc(path, f"Invoice {inv['no']}")
        doc.build(invoice_flowables(inv, cfg, st, brand), onFirstPage=footer(cfg, brand),
                  onLaterPages=footer(cfg, brand))
        rate = float(cfg.get("tax_rate", 0) or 0)
        log.append({"Invoice No": inv["no"], "Status": "Generated", "Reason": "",
                    "Customer": inv["customer"], "Email": inv["email"], "Date": inv["date"],
                    "Subtotal": inv["subtotal"], "Tax": inv["subtotal"] * rate,
                    "Total": inv["subtotal"] * (1 + rate), "File": path.name})

    if invoices and not args.no_combined:
        story = []
        for i, inv in enumerate(invoices):
            story += invoice_flowables(inv, cfg, st, brand)
            if i < len(invoices) - 1:
                story.append(PageBreak())
        doc = make_doc(out / "ALL_INVOICES.pdf", "All invoices")
        doc.build(story, onFirstPage=footer(cfg, brand), onLaterPages=footer(cfg, brand))

    log_df = pd.DataFrame(log + problems)
    log_path = out / "invoice_log.xlsx"
    log_df.to_excel(log_path, index=False)

    total = sum(r["Total"] for r in log)
    print(f"Generated {len(invoices)} invoices ({total:,.2f} {cfg.get('currency', '')} incl. tax)")
    for p in problems:
        print(f"  SKIPPED {p['Invoice No']}: {p['Reason']}")
    print(f"PDFs and log saved to {out.resolve()}")


if __name__ == "__main__":
    main()
