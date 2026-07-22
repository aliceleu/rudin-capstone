"""
Generate a realistic Yardi Invoice Register sample with planted anomalies.
Run: python generate_sample.py  → creates sample_invoices.xlsx
"""
import pandas as pd
import random
from datetime import date, timedelta

random.seed(42)

PROPERTIES = [
    "345 Park Avenue", "80 Pine Street", "1 Battery Park Plaza",
    "40 Broad Street", "560 Lexington Avenue", "3 Times Square",
    "11 Times Square", "32 Avenue of the Americas"
]

VENDORS = {
    "JRM Construction":         "R",
    "ConEdison":                "U",
    "Otis Elevator":            "M",
    "CBRE Facilities":          "M",
    "Verizon Business":         "U",
    "KONE Elevator":            "M",
    "Aramark":                  "S",
    "Allied Universal":         "S",
    "Consolidated Edison":      "U",
    "Turner Construction":      "R",
    "Cushman & Wakefield":      "M",
    "ABM Industries":           "S",
}

GL_ACCOUNTS = {
    "R":  ["6200 - Repairs & Maintenance", "6210 - Capital Improvements", "6205 - Contract Work"],
    "U":  ["6300 - Utilities - Electric", "6310 - Utilities - Gas", "6320 - Utilities - Water"],
    "M":  ["6400 - Management Fees", "6410 - Maintenance Contracts", "6420 - Elevator Service"],
    "S":  ["6500 - Security", "6510 - Janitorial", "6520 - Landscaping"],
}

DESCRIPTIONS = {
    "JRM Construction":    ["Façade restoration phase {n}", "Lobby renovation", "HVAC system replacement", "Roof repair contract"],
    "ConEdison":           ["Electric service {mon}", "Monthly electric", "Electric supply {mon}"],
    "Otis Elevator":       ["Elevator maintenance contract", "Quarterly inspection", "Modernization work"],
    "CBRE Facilities":     ["Property management fee", "Engineering services", "Facility management {mon}"],
    "Verizon Business":    ["Telecommunications {mon}", "Data services", "Phone/internet {mon}"],
    "KONE Elevator":       ["Elevator service contract", "Annual maintenance", "Hydraulic service"],
    "Aramark":             ["Janitorial services {mon}", "Cleaning supplies", "Maintenance supplies"],
    "Allied Universal":    ["Security services {mon}", "Guard services", "Access control"],
    "Consolidated Edison": ["Gas service {mon}", "Natural gas supply"],
    "Turner Construction": ["Construction management", "General contracting", "Site work"],
    "Cushman & Wakefield": ["Leasing commission", "Advisory services"],
    "ABM Industries":      ["Building maintenance {mon}", "Engineering labor"],
}

def fmt_inv(prefix, n):
    return f"{prefix}-{n:05d}"

rows = []
inv_counter = 10000

start = date(2025, 6, 1)

for month_offset in range(13):
    month_start = date(start.year + (start.month + month_offset - 1) // 12,
                       (start.month + month_offset - 1) % 12 + 1, 1)
    month_name = month_start.strftime("%b %Y")

    for prop in PROPERTIES:
        for vendor, vtype in VENDORS.items():
            # skip some vendor/property combos randomly for realism
            if random.random() < 0.35:
                continue

            inv_counter += 1
            inv_date = month_start + timedelta(days=random.randint(1, 25))
            due_date = inv_date + timedelta(days=30)
            post_date = inv_date + timedelta(days=random.randint(1, 10))

            acct_pool = GL_ACCOUNTS[vtype]
            account = random.choice(acct_pool)

            desc_tmpl = random.choice(DESCRIPTIONS[vendor])
            description = desc_tmpl.format(n=random.randint(1, 5), mon=month_name)

            # base amounts by vendor type
            if vtype == "R":
                amount = round(random.uniform(15000, 120000), 2)
            elif vtype == "U":
                amount = round(random.uniform(8000, 45000), 2)
            elif vtype == "M":
                amount = round(random.uniform(5000, 25000), 2)
            else:
                amount = round(random.uniform(3000, 18000), 2)

            status = random.choices(["Posted", "Posted", "Posted", "On Hold"], weights=[90, 5, 4, 10])[0]

            rows.append({
                "Property Name": prop,
                "Vendor Name": vendor,
                "Invoice Number": fmt_inv(vendor[:3].upper(), inv_counter),
                "Invoice Date": inv_date.strftime("%m/%d/%Y"),
                "Due Date": due_date.strftime("%m/%d/%Y"),
                "Post Date": post_date.strftime("%m/%d/%Y"),
                "Account": account,
                "Description": description,
                "Amount": amount,
                "Status": status,
            })

# ── Plant anomaly 1: JRM spike at 345 Park in June 2026 ──────────────────────
# Normal JRM at 345 Park runs ~$60K/month; plant an $847K invoice
inv_counter += 1
rows.append({
    "Property Name": "345 Park Avenue",
    "Vendor Name": "JRM Construction",
    "Invoice Number": fmt_inv("JRM", inv_counter),
    "Invoice Date": "06/08/2026",
    "Due Date": "07/08/2026",
    "Post Date": "06/09/2026",
    "Account": "6300 - Utilities - Electric",   # wrong GL — should be 6210
    "Description": "HVAC full-floor replacement units 12-18",
    "Amount": 847320.00,
    "Status": "Posted",
})

# ── Plant anomaly 2: ConEdison duplicate at 80 Pine ───────────────────────────
inv_counter += 1
dup_inv = fmt_inv("CON", inv_counter)
for _ in range(2):
    rows.append({
        "Property Name": "80 Pine Street",
        "Vendor Name": "ConEdison",
        "Invoice Number": dup_inv,
        "Invoice Date": "06/03/2026",
        "Due Date": "07/03/2026",
        "Post Date": "06/04/2026",
        "Account": "6300 - Utilities - Electric",
        "Description": "Electric service Jun 2026",
        "Amount": 12340.00,
        "Status": "Posted",
    })

# ── Plant anomaly 3: Otis on-hold cluster at multiple properties ──────────────
for prop in ["345 Park Avenue", "80 Pine Street", "1 Battery Park Plaza", "3 Times Square"]:
    inv_counter += 1
    hold_date = date(2026, 5, random.randint(1, 20))
    rows.append({
        "Property Name": prop,
        "Vendor Name": "Otis Elevator",
        "Invoice Number": fmt_inv("OTI", inv_counter),
        "Invoice Date": hold_date.strftime("%m/%d/%Y"),
        "Due Date": (hold_date + timedelta(30)).strftime("%m/%d/%Y"),
        "Post Date": (hold_date + timedelta(2)).strftime("%m/%d/%Y"),
        "Account": "6420 - Elevator Service",
        "Description": "Elevator modernization contract phase 2",
        "Amount": round(random.uniform(28000, 65000), 2),
        "Status": "On Hold",
    })

df = pd.DataFrame(rows)
df.to_excel("sample_invoices.xlsx", index=False)
print(f"Generated {len(df)} rows → sample_invoices.xlsx")
