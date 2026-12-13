"""Generate a month of department expense files for a fictional company, Brightline Co.

Run from the project folder:  python scripts/generate_sample_files.py

Every department is meant to fill in the same template, but over time each one has drifted:
  - renamed columns ("Emp. ID", "Amount (USD)", "Txn Date"), reordered them, added their own
    (Notes, Receipt?) or dropped optional ones (Approved By, Cost Center)
  - title rows above the header, an "Instructions" sheet before the data, a TOTAL row at the end
  - some departments now work in Google Sheets and send a CSV export instead of .xlsx
  - dates as real Excel dates, 2026-11-05, 11/05/2026 or "05 Nov 2026"; amounts as numbers,
    "$1,234.50" or "USD 45.00"; employee IDs as E1023, e1023, E-1023 or 1023

On top of that, a few rows in each file have real problems the validation rules should catch,
one department sent a corrected file without removing the first one, and one sent a summary
instead of line items. The data is random but seeded, so every run gives the same files.
"""

import csv
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
INBOX = ROOT / "data" / "inbox"
REFERENCE = ROOT / "reference"
SEED = 7
MONTH = (date(2026, 11, 1), date(2026, 11, 30))

DEPARTMENTS = [
    "Finance", "Accounting", "Payroll", "Procurement", "Legal", "Compliance", "Human Resources", "Recruiting",
    "Learning", "IT Support", "Infrastructure", "Security", "Data", "Engineering", "Product", "Design",
    "Marketing", "Brand", "Events", "Sales East", "Sales West", "Partnerships", "Customer Success", "Support",
    "Operations", "Facilities", "Logistics", "Quality", "Research", "Executive",
]
FIRST = ["Ana", "Ben", "Carla", "Dev", "Elena", "Femi", "Grace", "Hiro", "Isla", "Jon", "Kemi", "Luis", "Maya",
         "Nico", "Omar", "Priya", "Quinn", "Rosa", "Sam", "Tara", "Uma", "Vik", "Wen", "Yara", "Zane"]
LAST = ["Reyes", "Okafor", "Lindqvist", "Patel", "Moreau", "Tanaka", "Silva", "Novak", "Haddad", "Kim",
        "Fischer", "Mensah", "Costa", "Walsh", "Ibrahim", "Larsen", "Cruz", "Adeyemi", "Rossi", "Nguyen"]

# category: (typical amount, spread, descriptions, the spellings departments use)
CATEGORIES = {
    "Travel": (380, 0.8, ["Flight to client site", "Train fare", "Taxi to airport", "Mileage, site visit"],
               ["Travel", "travel", "Travel & Transport", "Airfare", "Taxi"]),
    "Lodging": (420, 0.5, ["Hotel, 2 nights", "Hotel, conference", "Accommodation"], ["Lodging", "Hotel"]),
    "Meals": (45, 0.6, ["Team lunch", "Dinner while traveling", "Working lunch"], ["Meals", "meal", "Food"]),
    "Software": (180, 1.0, ["Annual license", "SaaS subscription", "Plugin license"], ["Software", "Subscriptions"]),
    "Office Supplies": (60, 0.7, ["Printer paper and toner", "Notebooks", "Desk supplies"],
                        ["Office Supplies", "supplies", "Stationery"]),
    "Training": (650, 0.7, ["Online course", "Conference ticket", "Certification exam"], ["Training", "Conference"]),
    "Equipment": (900, 0.9, ["Laptop", "Monitor", "Docking station", "Headset"], ["Equipment", "Hardware"]),
    "Client Entertainment": (220, 0.7, ["Client dinner", "Client event tickets"],
                             ["Client Entertainment", "Entertainment"]),
}

HEADER_VARIANTS = {
    "expense_date": ["Date", "Expense Date", "Transaction Date", "Txn Date", "DATE", "Date of Expense", "Expence Date"],
    "employee_id": ["Employee ID", "Emp. ID", "Employee #", "Staff ID", "EMPLOYEE ID", "Emp No", "Employe ID"],
    "employee_name": ["Employee Name", "Employee", "Name", "Claimant"],
    "category": ["Category", "Expense Category", "Type", "Expense Type", "Catagory"],
    "description": ["Description", "Details", "Purpose", "Memo"],
    "amount": ["Amount", "Amount (USD)", "Amount ($)", "Cost", "Total", "AMOUNT", "Ammount"],
    "cost_center": ["Cost Center", "Cost Centre", "CC", "Dept Code"],
    "approved_by": ["Approved By", "Approver", "Manager Approval"],
}
TEMPLATE_ORDER = list(HEADER_VARIANTS)


def make_roster(rng):
    rows, n = [], 1000
    for i, dept in enumerate(DEPARTMENTS):
        for _ in range(int(rng.integers(6, 14))):
            n += int(rng.integers(1, 9))
            rows.append({"employee_id": f"E{n}", "employee_name": f"{rng.choice(FIRST)} {rng.choice(LAST)}",
                         "department": dept, "cost_center": f"CC-{110 + i * 10}"})
    return pd.DataFrame(rows)


def clean_rows(rng, staff: pd.DataFrame, manager: str, n: int) -> list[dict]:
    rows = []
    for _ in range(n):
        cat = rng.choice(list(CATEGORIES))
        typical, spread, descs, spellings = CATEGORIES[cat]
        person = staff.iloc[int(rng.integers(len(staff)))]
        amount = round(float(typical * rng.lognormal(0, spread)), 2)
        if rng.random() < 0.015:
            amount = round(float(rng.uniform(5000, 12000)), 2)  # a few big-ticket items
        day = MONTH[0] + timedelta(days=int(rng.integers(0, 30)))
        rows.append({
            "expense_date": day, "employee_id": person["employee_id"], "employee_name": person["employee_name"],
            "category": rng.choice(spellings), "description": rng.choice(descs), "amount": amount,
            "cost_center": person["cost_center"], "approved_by": manager if (amount >= 5000 or rng.random() < 0.7)
            else "",
        })
    return rows


def add_problems(rows: list[dict], rng, roster: pd.DataFrame) -> None:
    """Real problems for the validation rules to catch (about 1 row in 12)."""
    for r in rows:
        roll = rng.random()
        if roll < 0.010:
            r["amount"] = None
        elif roll < 0.017:
            r["amount"] = -r["amount"]
        elif roll < 0.022:
            r["amount"] = "TBD"
        elif roll < 0.030:
            r["expense_date"] = r["expense_date"] - timedelta(days=30)        # last month's expense
        elif roll < 0.034:
            r["expense_date"] = "see receipt"
        elif roll < 0.044:
            r["category"] = rng.choice(["Misc", "Other", "Sundries"])
        elif roll < 0.050:
            r["employee_id"] = ""
        elif roll < 0.056:
            r["employee_id"] = f"E{int(rng.integers(9000, 9999))}"           # not on the HR roster
        elif roll < 0.064:
            other = roster.iloc[int(rng.integers(len(roster)))]               # someone from another department
            r["employee_id"], r["employee_name"] = other["employee_id"], other["employee_name"]
        elif roll < 0.068:
            r["amount"], r["approved_by"] = round(float(rng.uniform(5000, 9000)), 2), ""  # big, not approved
        elif roll < 0.071:
            r["amount"] = float(r["amount"]) * 1000 if isinstance(r["amount"], float) else r["amount"]  # typo
        elif roll < 0.075:
            r["category"] = ""
    # employee IDs typed in different ways (fixable, not errors)
    for r in rows:
        if r["employee_id"] and rng.random() < 0.12:
            num = r["employee_id"][1:]
            r["employee_id"] = rng.choice([f"e{num}", f"E-{num}", num, f" E{num} "])


def format_cells(rows, style, rng):
    out = []
    for r in rows:
        r = dict(r)
        d = r["expense_date"]
        if isinstance(d, date):
            r["expense_date"] = {"excel": datetime(d.year, d.month, d.day), "iso": d.isoformat(),
                                 "us": d.strftime("%m/%d/%Y"), "text": d.strftime("%d %b %Y")}[style["date"]]
        a = r["amount"]
        if isinstance(a, float) and style["amount"] != "number":
            r["amount"] = f"${a:,.2f}" if style["amount"] == "dollar" else f"USD {a:.2f}"
        out.append(r)
    return out


def file_style(rng, fmt):
    cols = [c for c in TEMPLATE_ORDER
            if not ((c == "approved_by" and rng.random() < 0.15) or (c == "cost_center" and rng.random() < 0.2)
                    or (c == "employee_name" and rng.random() < 0.1) or (c == "description" and rng.random() < 0.1))]
    if rng.random() < 0.35:
        rng.shuffle(cols)
    return {
        "columns": cols,
        "headers": {c: (rng.choice(HEADER_VARIANTS[c]) if rng.random() < 0.6 else HEADER_VARIANTS[c][0]) for c in cols},
        "extras": [e for e, p in [("Notes", 0.3), ("Receipt?", 0.2), ("", 0.12)] if rng.random() < p],
        "title_rows": int(rng.choice([0, 0, 1, 2, 3])),
        "instructions": fmt == "xlsx" and rng.random() < 0.3,
        "total_row": rng.random() < 0.4,
        "date": rng.choice(["excel", "iso", "us", "text"]) if fmt == "xlsx" else rng.choice(["iso", "us", "text"]),
        "amount": rng.choice(["number"] * 5 + ["dollar", "usd"]),
    }


def table(rows, style, rng):
    headers = [style["headers"][c] for c in style["columns"]] + style["extras"]
    body = []
    for r in rows:
        line = [r[c] for c in style["columns"]]
        for e in style["extras"]:
            line.append({"Notes": rng.choice(["", "", "receipt to follow", "split with Sales"]),
                         "Receipt?": rng.choice(["Y", "Y", "N"]), "": ""}[e])
        body.append(line)
    if style["total_row"]:
        total = sum(r["amount"] for r in rows if isinstance(r["amount"], float))
        line = ["" for _ in headers]
        line[0] = "TOTAL"
        if "amount" in style["columns"]:
            line[style["columns"].index("amount")] = round(total, 2)
        body.append(line)
    return headers, body


def title_lines(dept, n):
    return [["Brightline Co."], [f"{dept}: expense submission, November 2026"], []][:n] + ([[]] if n else [])


def write_xlsx(path, dept, headers, body, style):
    wb = Workbook()
    ws = wb.active
    if style["instructions"]:
        ws.title = "Instructions"
        for line in ["How to fill in this template", "1. One row per expense.",
                     "2. Amounts in USD.", "3. Expenses of $5,000 or more need an approver."]:
            ws.append([line])
        ws = wb.create_sheet("Expenses")
    else:
        ws.title = "Expenses"
    for line in title_lines(dept, style["title_rows"]):
        ws.append(line)
    ws.append(headers)
    for line in body:
        ws.append(line)
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, datetime):
                c.number_format = "dd/mm/yyyy"
    wb.save(path)


def write_csv(path, dept, headers, body, style):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for line in title_lines(dept, style["title_rows"]):
            w.writerow(line + [""] * (len(headers) - len(line)))
        w.writerow(headers)
        w.writerows(body)


def main():
    rng = np.random.default_rng(SEED)
    INBOX.mkdir(parents=True, exist_ok=True)
    REFERENCE.mkdir(parents=True, exist_ok=True)
    for old in INBOX.glob("*"):
        old.unlink()

    roster = make_roster(rng)
    roster.to_csv(REFERENCE / "employees.csv", index=False)

    written = 0
    for dept in DEPARTMENTS:
        staff = roster[roster["department"] == dept]
        if dept == "Legal":  # sent a pivot-style summary instead of line items: the whole file is rejected
            pd.DataFrame({"Category": list(CATEGORIES), "November total": rng.integers(200, 4000, len(CATEGORIES))}) \
                .to_excel(INBOX / "Legal_November_summary.xlsx", index=False)
            written += 1
            continue
        manager = staff.iloc[0]["employee_name"]
        rows = clean_rows(rng, staff, manager, int(rng.poisson(48)))
        add_problems(rows, rng, roster)
        rows += [dict(rows[i]) for i in rng.choice(len(rows), size=int(rng.integers(0, 3)), replace=False)]  # dupes
        fmt = "csv" if rng.random() < 0.25 else "xlsx"
        style = file_style(rng, fmt)
        headers, body = table(format_cells(rows, style, rng), style, rng)
        slug = dept.replace(" ", "_")
        if fmt == "csv":
            write_csv(INBOX / f"{dept} - November Expenses - Sheet1.csv", dept, headers, body, style)
        else:
            write_xlsx(INBOX / f"{slug}_expenses_Nov2026.xlsx", dept, headers, body, style)
        written += 1
        if dept == "Marketing":  # a corrected file, sent without withdrawing the first one
            extra = clean_rows(rng, staff, manager, 4)
            headers, body = table(format_cells(rows + extra, style, rng), style, rng)
            write_xlsx(INBOX / f"{slug}_expenses_Nov2026_v2.xlsx", dept, headers, body, style)
            written += 1

    print(f"Wrote {written} department files to {INBOX.relative_to(ROOT)}/ and "
          f"{len(roster)} employees to {(REFERENCE / 'employees.csv').relative_to(ROOT)}")


if __name__ == "__main__":
    main()
