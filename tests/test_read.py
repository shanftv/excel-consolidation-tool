"""Finding the header row and data sheet, and mapping inconsistent column names."""

from consolidator.read import read_file

from conftest import write_xlsx

HEADER = ["Date", "Employee ID", "Category", "Amount"]


def test_header_below_title_rows_and_instructions_sheet(tmp_path, template):
    path = write_xlsx(tmp_path / "f.xlsx",
                      [["Brightline Co."], ["Finance, Nov 2026"], [], HEADER, ["2026-11-03", "E1001", "Meals", 40]],
                      sheets_before={"Instructions": [["One row per expense"], ["Amounts in USD"]]})
    r = read_file(path, template)
    assert r.ok and (r.sheet, r.header_row) == ("Data", 4)
    assert r.rows.loc[0, "employee_id"] == "E1001" and r.rows.loc[0, "source_row"] == 5


def test_renamed_reordered_and_extra_columns(tmp_path, template):
    path = write_xlsx(tmp_path / "f.xlsx", [["Amount (USD)", "Notes", "Emp. ID", "Txn Date", "TYPE"],
                                           [40, "lunch", "E1001", "2026-11-03", "Meals"]])
    r = read_file(path, template)
    assert {m.original: m.standard for m in r.matches} == {
        "Amount (USD)": "amount", "Notes": None, "Emp. ID": "employee_id", "Txn Date": "expense_date",
        "TYPE": "category"}
    assert r.rows.loc[0, ["expense_date", "employee_id", "category", "amount"]].tolist() == [
        "2026-11-03", "E1001", "Meals", 40]
    assert r.rows["approved_by"].isna().all()  # optional column the file doesn't have


def test_misspelled_header_matched_and_marked_fuzzy(tmp_path, template):
    path = write_xlsx(tmp_path / "f.xlsx", [["Date", "Employe ID", "Catagory", "Ammount"],
                                           ["2026-11-03", "E1001", "Meals", 40]])
    r = read_file(path, template)
    methods = {m.original: (m.standard, m.method) for m in r.matches}
    assert methods["Catagory"] == ("category", "fuzzy") and methods["Ammount"] == ("amount", "fuzzy")


def test_file_missing_required_column_is_rejected(tmp_path, template):
    path = write_xlsx(tmp_path / "f.xlsx", [["Date", "Employee ID", "Category", "Notes"], ["2026-11-03", "E1", "x", ""]])
    r = read_file(path, template)
    assert not r.ok and r.missing_required == ["amount"]


def test_summary_file_without_line_items_is_rejected(tmp_path, template):
    path = write_xlsx(tmp_path / "f.xlsx", [["Category", "November total"], ["Travel", 1200]])
    r = read_file(path, template)
    assert not r.ok and r.error.startswith("No header row found")


def test_csv_from_google_sheets(tmp_path, template):
    path = tmp_path / "Sales - November - Sheet1.csv"
    path.write_text("Expense Date,Staff ID,Expense Type,Cost\n11/03/2026,e1001,meal,$40.00\n", encoding="utf-8")
    r = read_file(path, template)
    assert r.ok and r.sheet == "(csv)" and r.rows.loc[0, "amount"] == "$40.00"
