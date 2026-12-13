"""Write the results: master workbook, master CSV, and one fix list per file that has problems."""

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .read import FileRead
from .validate import RULES, Result

INK, MUTED, LINE, HEADER, TILE = "1F2937", "6B7280", "D1D5DB", "1F3A5F", "F3F6FA"
BLUE, GOOD, BAD, WARN = "257DE0", "047857", "B91C1C", "B45309"
MONEY, INT, PCT = '"$"#,##0.00', "#,##0", "0.0%"

H1 = Font(size=18, bold=True, color=INK)
H2 = Font(size=13, bold=True, color=INK)
BODY = Font(size=11, color=INK)
SMALL = Font(size=10, color=MUTED)
HEAD_FONT, HEAD_FILL = Font(size=11, bold=True, color="FFFFFF"), PatternFill("solid", fgColor=HEADER)
TILE_FILL, RULE_LINE = PatternFill("solid", fgColor=TILE), Border(bottom=Side(style="thin", color=LINE))
STATUS_COLOR = {"Accepted": GOOD, "Accepted with rejected rows": WARN, "Rejected": BAD}

MASTER_HEADERS = {
    "expense_date": "Date", "employee_id": "Employee ID", "employee_name": "Employee", "department": "Department",
    "cost_center": "Cost center", "category": "Category", "description": "Description", "amount": "Amount",
    "approved_by": "Approved by", "flags": "Flags", "source_file": "Source file", "source_row": "Source row",
}


def issues_frame(res: Result, severity: str | None = None) -> pd.DataFrame:
    rows = [{"File": i.file, "Sheet": i.sheet, "Row": i.row, "Rule": i.rule, "Severity": i.severity,
             "Problem": RULES.get(i.rule, ("", ""))[1], "Column": i.column, "Value as typed": i.value,
             "Detail": i.message} for i in res.issues if severity is None or i.severity == severity]
    df = pd.DataFrame(rows, columns=["File", "Sheet", "Row", "Rule", "Severity", "Problem", "Column",
                                     "Value as typed", "Detail"])
    df["Row"] = df["Row"].astype("Int64")  # whole numbers, blank for file-level issues
    return df


def _table(ws, df: pd.DataFrame, row: int, col: int, formats: dict | None = None, widths: dict | None = None,
           excel_table: str | None = None) -> int:
    formats = formats or {}
    for j, name in enumerate(df.columns):
        c = ws.cell(row=row, column=col + j, value=name)
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        numeric = pd.api.types.is_numeric_dtype(df[name]) and not pd.api.types.is_bool_dtype(df[name])
        c.alignment = Alignment(horizontal="right" if numeric and j else "left")
    for i, values in enumerate(df.itertuples(index=False), start=1):
        for j, (name, v) in enumerate(zip(df.columns, values)):
            c = ws.cell(row=row + i, column=col + j, value=None if pd.isna(v) else v)
            c.font = BODY
            if not excel_table:
                c.border = RULE_LINE
            if name in formats:
                c.number_format = formats[name]
    for letter, w in (widths or {}).items():
        ws.column_dimensions[letter].width = w
    last = row + max(len(df), 1)
    if excel_table and len(df):
        ref = f"{get_column_letter(col)}{row}:{get_column_letter(col + len(df.columns) - 1)}{last}"
        t = Table(displayName=excel_table, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
    return last


def _summary(ws, res: Result, reads: list[FileRead], run_at: datetime, period: str) -> None:
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for c in "BCDEFGHIJKLM":
        ws.column_dimensions[c].width = 14
    files = pd.DataFrame(res.files)
    read_rows = int(files["rows_read"].sum())
    accepted, rejected = int(files["accepted"].sum()), int(files["rejected"].sum())
    errors = issues_frame(res, "error")

    ws["B2"], ws["B2"].font = f"Department expenses · {period} · consolidation", H1
    ws["B3"] = f"Built {run_at:%d %b %Y %H:%M} from {len(reads)} files"
    ws["B3"].font = SMALL
    tiles = [("FILES", len(reads), INT, f"{(files['status'] == 'Rejected').sum()} rejected whole"),
             ("ROWS READ", read_rows, INT, "after blank and TOTAL rows"),
             ("ACCEPTED", accepted, INT, f"{accepted / read_rows:.1%} of rows" if read_rows else ""),
             ("REJECTED", rejected, INT, "see 'Rejected rows'"),
             ("FLAGGED ROWS", int((res.master["flags"] != "").sum()) if len(res.master) else 0, INT,
              "kept, check 'Warnings'"),
             ("MASTER TOTAL", float(res.master["amount"].sum()) if len(res.master) else 0, '"$"#,##0', "accepted rows")]
    for i, (label, value, fmt, note) in enumerate(tiles):
        col = 2 + i * 2
        for r in range(5, 9):
            for cc in (col, col + 1):
                ws.cell(row=r, column=cc).fill = TILE_FILL
        ws.cell(row=5, column=col, value=label).font = Font(size=9, bold=True, color=MUTED)
        v = ws.cell(row=6, column=col, value=value)
        v.font, v.number_format = Font(size=20, bold=True, color=BAD if label == "REJECTED" else INK), fmt
        v.alignment = Alignment(horizontal="left")
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
        ws.cell(row=7, column=col, value=note).font = SMALL

    # Rejections by rule (table + bar chart)
    ws["B10"], ws["B10"].font = "Why rows were rejected", H2
    by_rule = (errors[errors["Rule"] != "F01"].groupby(["Rule", "Problem"]).size().rename("Rows").reset_index()
               .sort_values(["Rows", "Rule"], ascending=[False, True]))[["Rule", "Rows", "Problem"]]
    last = _table(ws, by_rule, 11, 2)  # Problem last, so its text runs into the empty cells to its right

    chart = BarChart()
    chart.type, chart.gapWidth = "bar", 50
    chart.add_data(Reference(ws, min_col=3, min_row=12, max_row=last), titles_from_data=False)
    chart.set_categories(Reference(ws, min_col=2, min_row=12, max_row=last))
    chart.title, chart.legend = "Rejected rows by rule", None
    chart.title.overlay = False
    chart.x_axis.scaling.orientation = "maxMin"
    chart.y_axis.crosses = "max"
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E5E7EB"))
    chart.y_axis.numFmt = "0"
    chart.series[0].graphicalProperties.solidFill = BLUE
    chart.series[0].graphicalProperties.line.solidFill = BLUE
    chart.width, chart.height = 11, 7.5
    ws.add_chart(chart, "J10")

    # Files needing attention
    row = last + 3
    ws.cell(row=row, column=2, value="Files that need a follow-up").font = H2
    attention = files[(files["rejected"] > 0) | (files["status"] == "Rejected")].copy()
    attention = attention.sort_values(["status", "rejected"], ascending=[False, False]).head(8)
    tbl = pd.DataFrame({"Rejected": attention["rejected"], "of rows": attention["rows_read"],
                        "File": attention["file"]})
    end = _table(ws, tbl, row + 1, 2, {"Rejected": INT, "of rows": INT})
    for note in attention.loc[attention["note"] != "", ["file", "note"]].itertuples(index=False):
        end += 1
        ws.cell(row=end, column=2, value=f"•  {note.file}: {note.note}").font = Font(size=10, color=WARN)
    ws.cell(row=end + 2, column=2, value="Fixed automatically (rows kept)").font = H2
    fixes = pd.DataFrame(sorted(res.fixes.items(), key=lambda kv: -kv[1]), columns=["Fix", "Rows"])[["Rows", "Fix"]]
    _table(ws, fixes, end + 3, 2, {"Rows": INT})


def _files_sheet(ws, res: Result) -> None:
    files = pd.DataFrame(res.files).rename(columns={
        "file": "File", "sheet": "Sheet used", "header_row": "Header row", "rows_read": "Rows read",
        "accepted": "Accepted", "rejected": "Rejected", "warnings": "Warnings", "status": "Status", "note": "Note"})
    last = _table(ws, files, 1, 1, widths={"A": 44, "B": 13, "C": 11, "D": 10, "E": 10, "F": 10, "G": 10,
                                            "H": 27, "I": 90})
    for r in range(2, last + 1):
        status = ws.cell(row=r, column=8)
        status.font = Font(size=11, bold=True, color=STATUS_COLOR.get(status.value, INK))
    ws.freeze_panes = "B2"


def _mapping_sheet(ws, reads: list[FileRead]) -> None:
    rows = [{"File": fr.file, "Header as typed": m.original, "Read as": m.standard or "(not used)",
             "How": m.method} for fr in reads for m in fr.matches]
    df = pd.DataFrame(rows, columns=["File", "Header as typed", "Read as", "How"])
    _table(ws, df, 1, 1, widths={"A": 44, "B": 22, "C": 16, "D": 18}, excel_table="ColumnMapping")
    ws.freeze_panes = "A2"


def _rules_sheet(ws) -> None:
    df = pd.DataFrame([(k, v[0], v[1]) for k, v in RULES.items()], columns=["Rule", "Severity", "Meaning"])
    _table(ws, df, 1, 1, widths={"A": 8, "B": 10, "C": 75})
    note = ws.cell(row=len(df) + 3, column=1,
                   value="Errors reject the row; warnings keep it in the master data with the rule id in 'Flags'. "
                         "Limits, the period, column names and categories are set in config/template.toml.")
    note.font = SMALL


def write_outputs(res: Result, reads: list[FileRead], out_dir: Path, period: str,
                  run_at: datetime | None = None) -> dict[str, Path]:
    run_at = run_at or datetime.now()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = f"master_expenses_{period}"
    master = res.master.rename(columns=MASTER_HEADERS)

    wb = Workbook()
    wb.active.title = "Summary"  # name it first: chart references use the sheet name
    _summary(wb.active, res, reads, run_at, period)
    ws = wb.create_sheet("Master data")
    _table(ws, master, 1, 1, {"Date": "yyyy-mm-dd", "Amount": MONEY},
           {"A": 12, "B": 12, "C": 20, "D": 18, "E": 11, "F": 19, "G": 26, "H": 12, "I": 18, "J": 8, "K": 44, "L": 11},
           excel_table="MasterData")
    ws.freeze_panes = "A2"
    for name, sev, tname in [("Rejected rows", "error", "RejectedRows"), ("Warnings", "warning", "Warnings")]:
        ws = wb.create_sheet(name)
        _table(ws, issues_frame(res, sev), 1, 1, widths={"A": 44, "B": 12, "C": 7, "D": 7, "E": 9, "F": 52,
                                                          "G": 14, "H": 18, "I": 80}, excel_table=tname)
        ws.freeze_panes = "A2"
    _files_sheet(wb.create_sheet("Files"), res)
    _mapping_sheet(wb.create_sheet("Column mapping"), reads)
    _rules_sheet(wb.create_sheet("Rules"))
    for sheet in wb.worksheets:
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    wb.properties.title = f"Master expenses {period}"
    wb.properties.creator = "excel-consolidation-tool"
    paths = {"workbook": out_dir / f"{stem}.xlsx", "csv": out_dir / f"{stem}.csv"}
    wb.save(paths["workbook"])
    res.master.to_csv(paths["csv"], index=False)

    # One fix list per file with problems, to send back to the department
    fix_dir = out_dir / "fix_lists"
    fix_dir.mkdir(exist_ok=True)
    for old in fix_dir.glob("*.csv"):
        old.unlink()
    issues = issues_frame(res)
    for file, group in issues.groupby("File"):
        group.drop(columns="File").sort_values("Row", na_position="first").to_csv(
            fix_dir / f"{Path(file).stem}_issues.csv", index=False)
    paths["fix_lists"] = fix_dir
    return paths
