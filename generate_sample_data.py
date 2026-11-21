"""
Create the two demo input workbooks:

  data/invoices_input.xlsx
      Settings : company details, tax rate, currency, colours (edit freely)
      Lines    : one row per invoice line - rows with the same Invoice No
                 become one invoice
  data/certificates_input.xlsx
      Settings     : organisation, course, signer
      Participants : one row per certificate

A few deliberate problems are included (a missing customer, a non-numeric
quantity) so you can see how the tools report bad rows instead of crashing.
"""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(5)
OUT = Path("data")
OUT.mkdir(exist_ok=True)

# All names, emails and addresses below are invented for the demo.
# Emails use the reserved .example domain, which can never belong to anyone.
CUSTOMERS = [
    ("Demo Logistics Co.", "accounts@demo-logistics.example", "Sample address 1, Cairo"),
    ("Demo Foods Co.", "finance@demo-foods.example", "Sample address 2, Mansoura"),
    ("Demo Tech Co.", "billing@demo-tech.example", "Sample address 3, Giza"),
    ("Demo Dental Clinic", "admin@demo-dental.example", "Sample address 4, Cairo"),
    ("Demo Travel Co.", "ap@demo-travel.example", "Sample address 5, Hurghada"),
    ("Demo Steel Co.", "invoices@demo-steel.example", "Sample address 6, Alexandria"),
    ("Demo Pharma Co.", "finance@demo-pharma.example", "Sample address 7, Giza"),
    ("Demo Interiors Co.", "hello@demo-interiors.example", "Sample address 8, Cairo"),
]
SERVICES = [
    ("Monthly sales report automation", 4500),
    ("Excel dashboard setup", 6000),
    ("Data cleaning - customer list", 2500),
    ("Python script maintenance (hours)", 600),
    ("Interactive web dashboard", 8000),
    ("Web data collection - product prices", 3500),
    ("Training session (2 hours)", 1500),
]

settings_inv = pd.DataFrame([
    ("company_name", "Demo Company Ltd"),
    ("company_address", "Sample address, Cairo, Egypt"),
    ("company_email", "billing@demo-company.example"),
    ("company_phone", ""),
    ("currency", "EGP"),
    ("tax_rate", 0.14),
    ("tax_label", "VAT"),
    ("payment_terms_days", 14),
    ("brand_color", "#1F3A5F"),
    ("payment_note", "Bank transfer - account details on request."),
    ("footer_note", "Thank you for your business."),
], columns=["Setting", "Value"])

lines = []
start = date(2026, 10, 1)
for n in range(1, 61):
    cust = random.choice(CUSTOMERS)
    inv_date = start + timedelta(days=random.randint(0, 45))
    for svc, price in random.sample(SERVICES, random.randint(1, 4)):
        qty = random.randint(2, 12) if "hours" in svc else 1
        lines.append({
            "Invoice No": f"INV-2026-{n:04d}",
            "Date": inv_date,
            "Customer": cust[0],
            "Email": cust[1],
            "Address": cust[2],
            "Description": svc,
            "Qty": qty,
            "Unit Price": price,
        })
df = pd.DataFrame(lines)
df["Qty"] = df["Qty"].astype(object)
df.loc[5, "Customer"] = None          # problem 1: missing customer on one line
df.loc[17, "Qty"] = "two"             # problem 2: text instead of a number

with pd.ExcelWriter(OUT / "invoices_input.xlsx") as xw:
    settings_inv.to_excel(xw, sheet_name="Settings", index=False)
    df.to_excel(xw, sheet_name="Lines", index=False)
print(f"wrote data/invoices_input.xlsx ({df['Invoice No'].nunique()} invoices, {len(df)} lines)")

settings_cert = pd.DataFrame([
    ("organisation", "Demo Training Center"),
    ("title", "Certificate of Completion"),
    ("course", "Excel & Python Automation for Business"),
    ("hours", "12 hours"),
    ("signer_name", "Sample Instructor"),
    ("signer_role", "Course Instructor"),
    ("brand_color", "#1F3A5F"),
    ("accent_color", "#C8A24A"),
], columns=["Setting", "Value"])

FIRST = ["Ahmed", "Mariam", "Omar", "Salma", "Youssef", "Nour", "Karim", "Hana", "Ali", "Laila",
         "Mostafa", "Farida", "Tarek", "Dina", "Hassan", "Yasmin"]
LAST = ["Hassan", "Ibrahim", "Mansour", "El-Sayed", "Fathy", "Saleh", "Nabil", "Zaki", "Kamal"]
people = sorted({f"{random.choice(FIRST)} {random.choice(LAST)}" for _ in range(60)})
participants = pd.DataFrame({
    "Name": people,
    "Completion Date": [date(2026, 11, 12)] * len(people),
    "Grade": [random.choice(["Distinction", "Merit", "Pass"]) for _ in people],
})
with pd.ExcelWriter(OUT / "certificates_input.xlsx") as xw:
    settings_cert.to_excel(xw, sheet_name="Settings", index=False)
    participants.to_excel(xw, sheet_name="Participants", index=False)
print(f"wrote data/certificates_input.xlsx ({len(participants)} participants)")
