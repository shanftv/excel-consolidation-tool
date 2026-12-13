"""Standardize and validate the rows of every file, and log anything that fails.

Three outcomes for a problem:
  fixed    a harmless format difference, converted and counted ("e-1023" -> "E1023")
  warning  the row is kept in the master data but flagged for review
  error    the row is rejected and logged with its file, row number, rule and the value as typed
"""

import re
from dataclasses import dataclass, field
from datetime import date, datetime

import pandas as pd

from .config import Template, normalize_header
from .read import FileRead

# Rule ids and descriptions, in the order they are checked. Shown on the report's "Rules" sheet.
RULES = {
    "F01": ("error", "File rejected: unreadable, no header row, or missing required columns"),
    "E01": ("error", "Required value missing (date, employee ID, category or amount)"),
    "E02": ("error", "Date not readable"),
    "E03": ("error", "Date outside the reporting period"),
    "E04": ("error", "Amount is not a number"),
    "E05": ("error", "Amount is zero or negative"),
    "E06": ("error", "Amount above the maximum allowed (likely a typo)"),
    "E07": ("error", "Category not in the approved list"),
    "E08": ("error", "Employee ID not on the HR roster"),
    "E09": ("error", "Amount at or above the approval threshold has no approver"),
    "E10": ("error", "Duplicate of a row already accepted (same or another file)"),
    "W01": ("warning", "Cost center on the row differs from the employee's cost center"),
    "W02": ("warning", "Header matched by close spelling; check the mapping"),
    "W03": ("warning", "Dates like 03/04 are ambiguous; read as month/day (US)"),
}
SKIPPED_ROWS = {"blank": "Blank rows", "total": "TOTAL / subtotal rows"}


@dataclass
class Issue:
    file: str
    sheet: str
    row: int | None
    rule: str
    column: str
    value: str
    message: str

    @property
    def severity(self) -> str:
        return RULES[self.rule][0] if self.rule in RULES else "error"


@dataclass
class Result:
    master: pd.DataFrame
    issues: list[Issue] = field(default_factory=list)
    fixes: dict[str, int] = field(default_factory=dict)
    files: list[dict] = field(default_factory=list)

    def fixed(self, what: str, n: int = 1) -> None:
        if n:
            self.fixes[what] = self.fixes.get(what, 0) + n


def _text(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _is_blank(row: pd.Series) -> bool:
    return all(_text(v) == "" for v in row.drop("source_row"))


def _is_total(row: pd.Series) -> bool:
    return any(re.fullmatch(r"(grand |sub)?totals?:?", _text(v).lower()) for v in row.drop("source_row"))


def parse_amount(v) -> float | None:
    if isinstance(v, (int, float)) and not pd.isna(v):
        return float(v)
    text = re.sub(r"(?i)usd|[$,\s]", "", _text(v))
    if re.fullmatch(r"\(\d+(\.\d+)?\)", text):  # accounting style (45.00) means negative
        text = "-" + text[1:-1]
    try:
        return float(text)
    except ValueError:
        return None


def slash_order(values: list[str]) -> tuple[str, bool]:
    """Decide day/month order for a file's slash dates. Returns (order, ambiguous)."""
    firsts, seconds = [], []
    for v in values:
        m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/\d{4}", v)
        if m:
            firsts.append(int(m[1]))
            seconds.append(int(m[2]))
    if any(f > 12 for f in firsts):
        return "dmy", False
    if any(s > 12 for s in seconds):
        return "mdy", False
    return "mdy", bool(firsts)


def parse_date(v, order: str = "mdy") -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    text = _text(v)
    if not text:
        return None
    if re.fullmatch(r"\d{5}(\.0+)?", text):  # Excel serial number that arrived as text
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(float(text)))).date()
    formats = ["%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d %b %Y", "%d %B %Y", "%b %d %Y", "%b %d, %Y"]
    formats += ["%m/%d/%Y", "%d/%m/%Y"] if order == "mdy" else ["%d/%m/%Y", "%m/%d/%Y"]
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def normalize_employee_id(v) -> str:
    """'e1023', 'E-1023', ' 1023 ' -> 'E1023'."""
    text = re.sub(r"\.0+$", "", _text(v))  # Excel stores a typed 1023 as the number 1023.0
    text = re.sub(r"[\s\-_.]", "", text).upper()
    return f"E{text}" if text.isdigit() else text


def _resubmission_note(issues: list[Issue], file: str, rows: int) -> str:
    """If most of a file duplicates another file, it is probably a corrected version sent again."""
    sources = [re.match(r".* as (.+), row \d+$", i.message) for i in issues if i.file == file and i.rule == "E10"]
    sources = [m[1] for m in sources if m]
    if rows and sources:
        top = max(set(sources), key=sources.count)
        if sources.count(top) >= rows / 2:
            return (f"Looks like a resubmission of {top}: {sources.count(top)} of {rows} rows are already in it. "
                    f"Ask the department which file is final.")
    return ""


def validate(reads: list[FileRead], template: Template, roster: pd.DataFrame) -> Result:
    roster = roster.assign(employee_id=roster["employee_id"].str.upper()).set_index("employee_id")
    res = Result(master=pd.DataFrame())
    accepted, seen = [], {}

    for fr in reads:
        info = {"file": fr.file, "sheet": fr.sheet, "header_row": fr.header_row or None, "rows_read": 0,
                "accepted": 0, "rejected": 0, "warnings": 0, "status": "Rejected" if not fr.ok else "",
                "note": fr.error}
        res.files.append(info)
        if not fr.ok:
            res.issues.append(Issue(fr.file, fr.sheet, None, "F01", "(file)", "", fr.error))
            continue
        for m in fr.matches:
            if m.method == "fuzzy":
                res.issues.append(Issue(fr.file, fr.sheet, fr.header_row, "W02", m.standard, m.original,
                                        f"Header '{m.original}' read as {m.standard}"))
                info["warnings"] += 1

        rows = fr.rows
        has_approver_column = any(m.standard == "approved_by" for m in fr.matches)
        order, ambiguous = slash_order([_text(v) for v in rows["expense_date"]])
        if ambiguous:
            res.issues.append(Issue(fr.file, fr.sheet, fr.header_row, "W03", "expense_date", "",
                                    "All slash dates could be day/month or month/day; read as month/day"))
            info["warnings"] += 1

        for _, row in rows.iterrows():
            if _is_blank(row):
                res.fixed(SKIPPED_ROWS["blank"])
                continue
            if _is_total(row):
                res.fixed(SKIPPED_ROWS["total"])
                continue
            info["rows_read"] += 1
            errors, warnings = [], []

            def err(rule, column, message):
                errors.append(Issue(fr.file, fr.sheet, int(row["source_row"]), rule, column,
                                    _text(row.get(column, "")), message))

            # Required values
            missing = [c for c in template.required if _text(row[c]) == ""]
            for c in missing:
                err("E01", c, f"{c} is empty")

            # Date
            day = None
            if "expense_date" not in missing:
                day = parse_date(row["expense_date"], order)
                if day is None:
                    err("E02", "expense_date", f"'{_text(row['expense_date'])}' is not a date")
                elif not template.period_start <= day <= template.period_end:
                    err("E03", "expense_date", f"{day:%d %b %Y} is outside {template.period_start:%d %b}"
                                               f" to {template.period_end:%d %b %Y}")
                elif not isinstance(row["expense_date"], (datetime, date)) and _text(row["expense_date"]) != str(day):
                    res.fixed("Dates converted from text to real dates")

            # Amount
            amount = None
            if "amount" not in missing:
                amount = parse_amount(row["amount"])
                if amount is None:
                    err("E04", "amount", f"'{_text(row['amount'])}' is not a number")
                elif amount <= 0:
                    err("E05", "amount", f"{amount:,.2f} is not a positive amount")
                elif amount > template.max_amount:
                    err("E06", "amount", f"{amount:,.2f} is above the {template.max_amount:,.0f} maximum")
                elif re.search(r"(?i)[$,]|usd", _text(row["amount"])):
                    res.fixed("Amounts converted from text ($, USD, commas)")

            # Category
            category = None
            if "category" not in missing:
                category = template.categories.get(normalize_header(row["category"]))
                if category is None:
                    err("E07", "category", f"'{_text(row['category'])}' is not an approved category")
                elif _text(row["category"]) != category:
                    res.fixed("Category spellings standardized")

            # Employee
            emp = None
            if "employee_id" not in missing:
                emp = normalize_employee_id(row["employee_id"])
                if emp not in roster.index:
                    err("E08", "employee_id", f"'{_text(row['employee_id'])}' is not on the HR roster")
                    emp = None
                elif emp != _text(row["employee_id"]):
                    res.fixed("Employee IDs standardized (e1023, E-1023, 1023 -> E1023)")

            # Approval
            approver = _text(row["approved_by"])
            amount_ok = amount is not None and 0 < amount <= template.max_amount
            if amount_ok and amount >= template.approval_threshold and not approver:
                err("E09", "amount", f"{amount:,.2f} needs an approver (threshold "
                                     f"{template.approval_threshold:,.0f})"
                    + ("" if has_approver_column else "; this file has no Approved By column"))

            # Duplicates (only among rows that passed everything else)
            if not errors:
                key = (emp, day, category, round(amount, 2), _text(row["description"]).lower())
                if key in seen:
                    f, r = seen[key]
                    where = f"row {r}" if f == fr.file else f"{f}, row {r}"
                    err("E10", "(row)", f"Same employee, date, category, amount and description as {where}")
                else:
                    seen[key] = (fr.file, int(row["source_row"]))

            if errors:
                res.issues.extend(errors)
                info["rejected"] += 1
                continue

            person = roster.loc[emp]
            cost_center = _text(row["cost_center"]).upper()
            if cost_center and cost_center != person["cost_center"]:
                warnings.append(Issue(fr.file, fr.sheet, int(row["source_row"]), "W01", "cost_center", cost_center,
                                      f"Row says {cost_center}; {emp} is in {person['cost_center']} "
                                      f"({person['department']})"))
            elif not cost_center:
                res.fixed("Missing cost centers filled from the HR roster")
            res.issues.extend(warnings)
            info["warnings"] += len(warnings)
            info["accepted"] += 1
            accepted.append({
                "expense_date": day, "employee_id": emp, "employee_name": person["employee_name"],
                "department": person["department"], "cost_center": cost_center or person["cost_center"],
                "category": category, "description": _text(row["description"]), "amount": round(amount, 2),
                "approved_by": approver, "flags": "; ".join(w.rule for w in warnings),
                "source_file": fr.file, "source_row": int(row["source_row"]),
            })

        info["status"] = "Accepted" if not info["rejected"] else "Accepted with rejected rows"
        info["note"] = _resubmission_note(res.issues, fr.file, info["rejected"] + info["accepted"])

    res.master = pd.DataFrame(accepted)
    return res
