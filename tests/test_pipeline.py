"""End to end: a folder of messy files in, master workbook + CSV + fix lists out. Plus Google Sheets links."""

import pandas as pd
import pytest
from openpyxl import load_workbook

from consolidator.__main__ import main
from consolidator.gsheets import download, export_url

from conftest import ROOT, write_xlsx


def make_inbox(folder):
    folder.mkdir()
    write_xlsx(folder / "Finance.xlsx", [["Finance expenses"], [], ["Date", "Emp ID", "Category", "Amount", "Notes"],
                                        ["2026-11-03", "E1001", "Meals", 40, ""],
                                        ["2026-11-04", "E9999", "Meals", 25, ""],          # unknown employee
                                        ["TOTAL", None, None, 65, None]])
    (folder / "Sales - Sheet1.csv").write_text(
        "Txn Date,Staff ID,Type,Cost\n11/05/2026,e2001,travel,\"$1,200.00\"\n11/05/2026,E2001,Misc,$10\n",
        encoding="utf-8")
    write_xlsx(folder / "Legal_summary.xlsx", [["Category", "November total"], ["Travel", 1200]])


def test_consolidates_folder(tmp_path):
    inbox, out = tmp_path / "inbox", tmp_path / "out"
    make_inbox(inbox)
    roster = tmp_path / "employees.csv"
    pd.DataFrame({"employee_id": ["E1001", "E2001"], "employee_name": ["Ana Reyes", "Carla Silva"],
                  "department": ["Finance", "Sales"], "cost_center": ["CC-110", "CC-200"]}).to_csv(roster, index=False)
    code = main(["--inbox", str(inbox), "--out", str(out), "--roster", str(roster),
                 "--config", str(ROOT / "config" / "template.toml"), "--log", str(tmp_path / "run.log")])
    assert code == 2  # finished, but one whole file was rejected

    master = pd.read_csv(out / "master_expenses_2026-11.csv")
    assert master[["employee_id", "category", "amount"]].values.tolist() == [
        ["E1001", "Meals", 40.0], ["E2001", "Travel", 1200.0]]
    wb = load_workbook(out / "master_expenses_2026-11.xlsx")
    assert wb.sheetnames == ["Summary", "Master data", "Rejected rows", "Warnings", "Files", "Column mapping",
                             "Rules"]
    rejected = [r for r in wb["Rejected rows"].iter_rows(min_row=2, values_only=True)]
    assert sorted((r[0], r[3]) for r in rejected) == [
        ("Finance.xlsx", "E08"), ("Legal_summary.xlsx", "F01"), ("Sales - Sheet1.csv", "E07")]
    assert sorted(p.name for p in (out / "fix_lists").iterdir()) == [
        "Finance_issues.csv", "Legal_summary_issues.csv", "Sales - Sheet1_issues.csv"]
    assert "FILE REJECTED Legal_summary.xlsx" in (tmp_path / "run.log").read_text(encoding="utf-8")


def test_empty_folder_fails_with_code_1(tmp_path):
    (tmp_path / "inbox").mkdir()
    assert main(["--inbox", str(tmp_path / "inbox"), "--out", str(tmp_path), "--log", str(tmp_path / "x.log")]) == 1


def test_google_sheets_link_to_export_url():
    link = "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789/edit#gid=0"
    assert export_url(link) == ("https://docs.google.com/spreadsheets/d/"
                                "1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789/export?format=xlsx")
    with pytest.raises(ValueError):
        export_url("https://example.com/sheet")


def test_google_sheets_download_rejects_sign_in_pages(tmp_path):
    good = "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789/edit"
    private = "https://docs.google.com/spreadsheets/d/9ZyXwVuTsRqPoNmLkJiHgFeDcBa9876543210/edit"
    fake = {export_url(good): b"PK\x03\x04 fake xlsx", export_url(private): b"<html>Sign in</html>"}
    saved, errors = download([good, private], tmp_path, fetch=fake.__getitem__)
    assert [p.name for p in saved] == ["gsheet_1AbCdEfGhIjK.xlsx"]
    assert len(errors) == 1 and "anyone with the link" in errors[0]
