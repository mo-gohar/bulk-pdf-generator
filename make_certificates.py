"""
Bulk Certificate Generator
==========================

Create a personalised PDF certificate for every name in an Excel sheet -
each with a unique certificate ID - plus one combined PDF for printing and
an Excel register of all IDs (useful for verifying certificates later).

Input workbook (see data/certificates_input.xlsx):
  Settings sheet     : organisation, title, course, hours, signer_name,
                       signer_role, brand_color, accent_color
  Participants sheet : Name, Completion Date, Grade (Grade is optional)

Usage:
    python make_certificates.py --input data/certificates_input.xlsx --output output/certificates
"""

from __future__ import annotations

import argparse
import hashlib
import re
from pathlib import Path

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.pdfgen.canvas import Canvas

PAGE = landscape(A4)


def read_settings(path: Path) -> dict:
    s = pd.read_excel(path, sheet_name="Settings")
    return {str(k).strip(): ("" if pd.isna(v) else v) for k, v in zip(s.iloc[:, 0], s.iloc[:, 1])}


def cert_id(name: str, course: str, when) -> str:
    digest = hashlib.sha1(f"{name}|{course}|{when}".encode()).hexdigest()[:8].upper()
    return f"CERT-{pd.Timestamp(when):%Y}-{digest}"


def fit_font(c: Canvas, text: str, font: str, size: float, max_width: float) -> float:
    while c.stringWidth(text, font, size) > max_width and size > 14:
        size -= 1
    return size


def draw_certificate(c: Canvas, cfg: dict, person: dict) -> None:
    w, h = PAGE
    brand = colors.HexColor(str(cfg.get("brand_color", "#1F3A5F")))
    accent = colors.HexColor(str(cfg.get("accent_color", "#C8A24A")))
    grey = colors.HexColor("#4B5563")

    # frame
    c.setFillColor(colors.HexColor("#FBFAF6"))
    c.rect(0, 0, w, h, stroke=0, fill=1)
    c.setStrokeColor(brand)
    c.setLineWidth(6)
    c.rect(10 * mm, 10 * mm, w - 20 * mm, h - 20 * mm)
    c.setStrokeColor(accent)
    c.setLineWidth(1.5)
    c.rect(15 * mm, 15 * mm, w - 30 * mm, h - 30 * mm)

    cx = w / 2
    c.setFillColor(brand)
    c.setFont("Helvetica-Bold", 13)
    c.drawCentredString(cx, h - 38 * mm, str(cfg.get("organisation", "")).upper())

    c.setFont("Times-Bold", 38)
    c.drawCentredString(cx, h - 58 * mm, str(cfg.get("title", "Certificate")))
    c.setStrokeColor(accent)
    c.setLineWidth(2)
    c.line(cx - 45 * mm, h - 64 * mm, cx + 45 * mm, h - 64 * mm)

    c.setFillColor(grey)
    c.setFont("Helvetica", 13)
    c.drawCentredString(cx, h - 80 * mm, "This is to certify that")

    name = person["name"]
    size = fit_font(c, name, "Times-BoldItalic", 40, w - 70 * mm)
    c.setFillColor(brand)
    c.setFont("Times-BoldItalic", size)
    c.drawCentredString(cx, h - 98 * mm, name)

    c.setFillColor(grey)
    c.setFont("Helvetica", 13)
    c.drawCentredString(cx, h - 113 * mm, "has successfully completed the course")
    c.setFillColor(colors.black)
    c.setFont("Helvetica-Bold", 17)
    c.drawCentredString(cx, h - 124 * mm, str(cfg.get("course", "")))

    details = [f"{cfg.get('hours', '')}".strip(), f"Completed {person['date']:%d %B %Y}"]
    if person.get("grade"):
        details.append(f"Grade: {person['grade']}")
    c.setFillColor(grey)
    c.setFont("Helvetica", 11)
    c.drawCentredString(cx, h - 134 * mm, "   ·   ".join(d for d in details if d))

    # signature + id
    c.setStrokeColor(grey)
    c.setLineWidth(0.8)
    c.line(w - 105 * mm, 42 * mm, w - 35 * mm, 42 * mm)
    c.setFillColor(colors.black)
    c.setFont("Helvetica-Bold", 11)
    c.drawCentredString(w - 70 * mm, 36 * mm, str(cfg.get("signer_name", "")))
    c.setFont("Helvetica", 9)
    c.setFillColor(grey)
    c.drawCentredString(w - 70 * mm, 31 * mm, str(cfg.get("signer_role", "")))

    c.setFont("Helvetica", 8)
    c.drawString(35 * mm, 36 * mm, "Certificate ID")
    c.setFont("Courier-Bold", 11)
    c.setFillColor(brand)
    c.drawString(35 * mm, 31 * mm, person["id"])

    # seal
    c.setFillColor(accent)
    c.circle(cx, 40 * mm, 13 * mm, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 9)
    c.drawCentredString(cx, 41.5 * mm, "CERTIFIED")
    c.setFont("Helvetica", 7)
    c.drawCentredString(cx, 37 * mm, f"{person['date']:%Y}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate PDF certificates from Excel.")
    parser.add_argument("--input", default="data/certificates_input.xlsx")
    parser.add_argument("--output", default="output/certificates")
    args = parser.parse_args()

    cfg = read_settings(Path(args.input))
    df = pd.read_excel(args.input, sheet_name="Participants")
    df["Name"] = df["Name"].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    df["Completion Date"] = pd.to_datetime(df["Completion Date"], errors="coerce")

    out = Path(args.output)
    out.mkdir(parents=True, exist_ok=True)
    combined = Canvas(str(out / "ALL_CERTIFICATES.pdf"), pagesize=PAGE)
    register, skipped = [], []

    for idx, r in df.iterrows():
        if pd.isna(r["Name"]) or not r["Name"] or pd.isna(r["Completion Date"]):
            skipped.append({"Row": idx + 2, "Reason": "missing name or date"})
            continue
        person = {"name": str(r["Name"]), "date": r["Completion Date"],
                  "grade": r.get("Grade") if pd.notna(r.get("Grade")) else "",
                  "id": cert_id(r["Name"], cfg.get("course", ""), r["Completion Date"])}
        fname = f"{re.sub(r'[^A-Za-z0-9]+', '_', person['name']).strip('_')}_{person['id']}.pdf"
        single = Canvas(str(out / fname), pagesize=PAGE)
        single.setTitle(f"{cfg.get('title', '')} - {person['name']}")
        draw_certificate(single, cfg, person)
        single.save()
        draw_certificate(combined, cfg, person)
        combined.showPage()
        register.append({"Certificate ID": person["id"], "Name": person["name"],
                         "Course": cfg.get("course", ""), "Completion Date": person["date"],
                         "Grade": person["grade"], "File": fname})
    combined.save()

    pd.DataFrame(register).to_excel(out / "certificate_register.xlsx", index=False)
    print(f"Generated {len(register)} certificates -> {out.resolve()}")
    for s in skipped:
        print(f"  SKIPPED row {s['Row']}: {s['Reason']}")


if __name__ == "__main__":
    main()
