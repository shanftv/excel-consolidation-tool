"""Each validation rule on rows where the right answer is obvious."""

from datetime import date, datetime

import pandas as pd
import pytest

from consolidator.read import ColumnMatch, FileRead
from consolidator.validate import normalize_employee_id, parse_amount, parse_date, slash_order, validate

COLS = ["expense_date", "employee_id", "employee_name", "category", "description", "amount", "cost_center",
        "approved_by"]


def fileread(name, rows, columns=COLS):
    df = pd.DataFrame([dict(zip(columns, r)) for r in rows])
    for c in COLS:
        if c not in df:
            df[c] = None
    df["source_row"] = range(2, len(df) + 2)
    return FileRead(file=name, sheet="Data", header_row=1, matches=[ColumnMatch(c, c, "exact") for c in columns],
                    rows=df[COLS + ["source_row"]])


def ok_row(**kw):
    base = dict(expense_date="2026-11-03", employee_id="E1001", employee_name="Ana", category="Meals",
                description="Lunch", amount=40.0, cost_center="CC-110", approved_by="")
    base.update(kw)
    return [base[c] for c in COLS]


def run(template, roster, *reads):
    res = validate(list(reads), template, roster)
    return res, [(i.row, i.rule) for i in res.issues]


@pytest.mark.parametrize("text, expected", [
    ("$1,234.50", 1234.5), ("USD 45.00", 45.0), ("45", 45.0), (12.5, 12.5), ("(30.00)", -30.0), ("TBD", None),
    ("", None)])
def test_parse_amount(text, expected):
    assert parse_amount(text) == expected


@pytest.mark.parametrize("value, order, expected", [
    ("2026-11-05", "mdy", date(2026, 11, 5)), ("11/05/2026", "mdy", date(2026, 11, 5)),
    ("05/11/2026", "dmy", date(2026, 11, 5)), ("05 Nov 2026", "mdy", date(2026, 11, 5)),
    (datetime(2026, 11, 5), "mdy", date(2026, 11, 5)), ("46331", "mdy", date(2026, 11, 5)),
    ("see receipt", "mdy", None)])
def test_parse_date(value, order, expected):
    assert parse_date(value, order) == expected


def test_slash_order_is_decided_per_file():
    assert slash_order(["11/05/2026", "11/23/2026"]) == ("mdy", False)   # 23 can only be a day
    assert slash_order(["23/11/2026", "05/11/2026"]) == ("dmy", False)
    assert slash_order(["03/04/2026"]) == ("mdy", True)                  # could be either: warn


@pytest.mark.parametrize("raw", ["E1001", "e1001", "E-1001", "1001", " E1001 ", 1001.0])
def test_employee_id_variants(raw):
    assert normalize_employee_id(raw) == "E1001"


def test_clean_row_accepted_and_enriched(template, roster):
    res, issues = run(template, roster, fileread("a.xlsx", [ok_row(employee_id="e-1001", category="meal",
                                                                   cost_center=None)]))
    assert issues == []
    row = res.master.iloc[0]
    assert (row["employee_id"], row["category"], row["department"], row["cost_center"]) == (
        "E1001", "Meals", "Finance", "CC-110")
    assert res.fixes["Missing cost centers filled from the HR roster"] == 1


@pytest.mark.parametrize("change, rule", [
    (dict(amount=""), "E01"), (dict(employee_id=""), "E01"), (dict(category=None), "E01"),
    (dict(expense_date="see receipt"), "E02"), (dict(expense_date="2026-10-28"), "E03"),
    (dict(amount="TBD"), "E04"), (dict(amount=-40.0), "E05"), (dict(amount=0), "E05"),
    (dict(amount=400000.0), "E06"), (dict(category="Misc"), "E07"), (dict(employee_id="E9999"), "E08"),
    (dict(amount=5000.0), "E09"),
])
def test_each_rule_rejects(template, roster, change, rule):
    res, issues = run(template, roster, fileread("a.xlsx", [ok_row(**change)]))
    assert issues == [(2, rule)] and res.master.empty


def test_big_expense_with_approver_is_accepted(template, roster):
    res, issues = run(template, roster, fileread("a.xlsx", [ok_row(amount=7200.0, approved_by="Ben Okafor")]))
    assert issues == [] and len(res.master) == 1


def test_typo_amount_is_not_also_reported_as_unapproved(template, roster):
    _, issues = run(template, roster, fileread("a.xlsx", [ok_row(amount=6_000_000.0)]))
    assert issues == [(2, "E06")]


def test_missing_approver_column_is_explained(template, roster):
    columns = [c for c in COLS if c != "approved_by"]
    rows = [[v for c, v in zip(COLS, ok_row(amount=6000.0)) if c != "approved_by"]]
    res, _ = run(template, roster, fileread("a.xlsx", rows, columns))
    assert res.issues[0].message.endswith("this file has no Approved By column")


def test_duplicates_within_and_across_files(template, roster):
    first = fileread("v1.xlsx", [ok_row(), ok_row(), ok_row(description="Dinner")])
    second = fileread("v2.xlsx", [ok_row(), ok_row(description="Dinner"), ok_row(description="Taxi")])
    res, issues = run(template, roster, first, second)
    assert issues == [(3, "E10"), (2, "E10"), (3, "E10")]
    assert len(res.master) == 3                                      # Lunch, Dinner, Taxi once each
    assert "v1.xlsx, row 2" in res.issues[1].message
    assert res.files[1]["note"].startswith("Looks like a resubmission of v1.xlsx: 2 of 3 rows")


def test_cost_center_mismatch_is_a_warning_not_an_error(template, roster):
    res, issues = run(template, roster, fileread("a.xlsx", [ok_row(employee_id="E2001")]))
    assert issues == [(2, "W01")] and res.master.iloc[0]["flags"] == "W01"


def test_blank_and_total_rows_are_skipped(template, roster):
    rows = [ok_row(), [None] * 8, ["TOTAL", None, None, None, None, 40.0, None, None]]
    res, issues = run(template, roster, fileread("a.xlsx", rows))
    assert issues == [] and res.files[0]["rows_read"] == 1
    assert res.fixes == {"Blank rows": 1, "TOTAL / subtotal rows": 1}


def test_rejected_file_is_logged(template, roster):
    res, issues = run(template, roster, FileRead(file="legal.xlsx", error="No header row found"))
    assert issues == [(None, "F01")] and res.files[0]["status"] == "Rejected"
