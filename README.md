# Department Files Consolidation Tool

Every month, 30 departments send in their expenses on a shared spreadsheet template. In theory the files are identical. In practice each department has drifted:
- columns are renamed, reordered, added or dropped;
- title rows sit above the header, and some files have an Instructions sheet first;
- some departments moved to Google Sheets and send CSV exports;
- the values themselves are inconsistent.

Someone in finance spends days merging the files by hand and chasing errors.

This tool does that merge. It reads every file in a folder, works out each file's layout, maps its columns onto the template, and checks every row against written validation rules. It produces:
- one clean **master dataset** (Excel and CSV);
- a **log of every row that failed**, with its file, row number, rule and the value as typed;
- a **fix list per department** to send back.

**Status:** complete · 51 automated tests · 31 files consolidated in under 5 seconds

![Summary sheet of the master workbook](docs/images/summary.png)

## What it shows

- **Handling messy real-world data:** the tool finds the header row and data sheet itself, matches renamed and misspelled columns, and reads 4 date formats and 3 amount formats. It also catches a department that resubmitted a corrected file without withdrawing the first.
- **Writing validation rules:** 10 row rules, 3 warnings and 1 file-level check, each with an ID, a plain-English meaning and a log entry. The template (columns, limits, period, categories) lives in [`config/template.toml`](config/template.toml), so it can change without touching code.

## The business setup (fictional)

*Brightline Co.* has 30 departments and 291 employees. For November 2026, each department submitted one expense file (the [generator](scripts/generate_sample_files.py) creates them). Across the 31 files:

| Drift from the template | Files |
|---|---|
| Header not on row 1 (title rows above it) | 20 |
| An "Instructions" sheet before the data | 9 |
| CSV export from Google Sheets instead of .xlsx | 5 |
| Renamed columns (`Emp. ID`, `Amount (USD)`, `Txn Date`, `CC`, ...) | most |
| Misspelled headers (`Catagory`, `Ammount`, `Employe ID`, `Expence Date`) | 14 headers |
| Extra columns (`Notes`, `Receipt?`, blank) | 15 columns |
| Optional columns missing (Approved By, Cost Center, Name, Description) | several |
| A summary table instead of line items (Legal) | 1 |
| A corrected file sent alongside the original (Marketing `_v2`) | 1 |

Inside the files, dates appear as real Excel dates, `2026-11-05`, `11/05/2026` or `05 Nov 2026`. Amounts appear as numbers, `$1,234.50` or `USD 45.00`, and employee IDs as `E1023`, `e1023`, `E-1023` or `1023`. About 1 row in 12 has a real problem for the rules to catch. Examples are in [`samples/department_files/`](samples/department_files/).

## How it works

```
data/inbox/*.xlsx, *.csv   ──► read.py ───────────► validate.py ──────────► output.py ──► output/master_expenses_2026-11.xlsx
(+ Google Sheets links)        find sheet + header   standardize, check      Excel, CSV,    output/master_expenses_2026-11.csv
                               map columns           every row, log it       fix lists      output/fix_lists/<file>_issues.csv
```

### 1. Read each file ([`read.py`](consolidator/read.py))

- **Finds the data sheet and header row.** Every sheet's first 15 rows are scored by how many cells match a known column name, and the best row wins. Title rows and Instructions sheets are skipped without any per-file setup.
- **Maps columns.** Headers are compared after ignoring case, spaces and punctuation, so `Emp. ID` and `emp id` match the same alias. If there's no exact alias, a close spelling match is accepted (`Catagory` → category) and flagged for a person to confirm.
- **Rejects files it can't trust.** A file missing a required column, or with no recognizable header at all, is rejected whole and logged instead of half-loaded.

Every mapping decision is listed on the workbook's "Column mapping" sheet:

![Column mapping sheet](docs/images/column_mapping.png)

### 2. Standardize and validate every row ([`validate.py`](consolidator/validate.py))

Each problem gets one of three outcomes:

| Outcome | Meaning | Example |
|---|---|---|
| **Fixed** | A harmless format difference: converted and counted | `e-1023` → `E1023`, `$1,234.50` → 1234.5, `meal` → Meals |
| **Warning** | Kept in the master data, but flagged for review | Row's cost center differs from the employee's |
| **Error** | Rejected and logged with file, row, rule and the value as typed | Amount `TBD`, employee not on the HR roster |

| Rule | Check |
|---|---|
| E01 | Required value missing (date, employee ID, category or amount) |
| E02 | Date not readable |
| E03 | Date outside the reporting period |
| E04 | Amount is not a number |
| E05 | Amount is zero or negative |
| E06 | Amount above the maximum allowed (likely a typo) |
| E07 | Category not in the approved list |
| E08 | Employee ID not on the HR roster |
| E09 | Amount at or above $5,000 has no approver |
| E10 | Duplicate of a row already accepted (same or another file) |
| W01 | Cost center on the row differs from the employee's cost center |
| W02 | Header matched by close spelling; check the mapping |
| W03 | Ambiguous slash dates (03/04): read as month/day |
| F01 | Whole file rejected: unreadable, no header row, or missing required columns |

A few design choices worth noting:
- **Day/month order is decided per file, not per cell.** If any date in a file has a first number above 12, the whole file is read day-first. If every date could go either way, the file gets a W03 warning instead of a silent guess.
- **Duplicates are checked after standardizing**, so the same expense typed as `e1023 / $40.00` in one file and `E1023 / 40` in another is still caught.
- **A row gets every error that applies**, but an amount that already failed isn't checked again. A $6M typo is "above the maximum", not also "needs an approver".
- **Missing cost centers and names are filled from the HR roster**, and the master data adds each employee's department.

### 3. Write the outputs ([`output.py`](consolidator/output.py))

| Output | For |
|---|---|
| `master_expenses_2026-11.xlsx` | Finance: Summary, Master data (filterable table), Rejected rows, Warnings, Files (status per file), Column mapping, Rules |
| `master_expenses_2026-11.csv` | Loading into another tool (Power BI, a database) |
| `fix_lists/<file>_issues.csv` | Sending back to each department: only their rows, with the row number and what to fix |

![Rejected rows sheet](docs/images/rejected_rows.png)

## What the November run found

- **1,337 of 1,507 rows accepted (88.7%)**, totaling $794,541. **170 rows rejected**, each logged with a reason, and **2,772 format differences fixed** automatically.
- **Duplicates were the biggest problem (77 rows, $29,113).** Most came from Marketing's `_v2` file: 43 of its 48 rows were already in their first file. The tool says so in plain words and suggests asking which file is final. Merging by hand would have double-counted them.
- **$53,329 of expenses had no approver** above the $5,000 threshold (7 rows). That is a policy issue to raise with those departments, not a data typo.
- **Legal sent a summary table instead of line items**, so the whole file was rejected and flagged for follow-up. The run exits with code 2, so a scheduler or script knows a file needs attention.
- 14 misspelled headers were matched and flagged for review instead of breaking the run.

## How to run

Requires Python 3.11+.

```bash
pip install -r requirements.txt
python scripts/generate_sample_files.py           # create the 31 sample files in data/inbox/
python -m consolidator                            # consolidate everything in data/inbox/
python -m consolidator --google-sheets links.txt  # also pull in Google Sheets (one link per line)
python -m pytest                                  # 51 tests
```

Exit codes: `0` all files were read; `2` finished, but at least one whole file was rejected; `1` the run failed. Each run is logged to `logs/consolidation.log`.

**Google Sheets:** list sheet links in a text file. The tool downloads each one as .xlsx and runs it through the same steps as uploaded files. Sheets must be shared as "anyone with the link can view". A private sheet returns a sign-in page, which the tool detects and reports instead of crashing.

**Using it for a different template:** edit [`config/template.toml`](config/template.toml) to change the columns and their aliases, the required fields, the period, the limits and the approved categories. Replace [`reference/employees.csv`](reference/employees.csv) with the real roster.

## Tests

[`tests/`](tests/) has 51 tests:
- Reading: header below title rows, Instructions sheet, renamed/reordered/extra columns, misspelled headers, a Google Sheets CSV, and the two ways a file is rejected.
- Every validation rule on a row where the answer is obvious.
- Parsing every date, amount and employee-ID format.
- Duplicates within and across files, including the resubmission note.
- End to end from a folder of messy files to the finished workbook, CSV and fix lists.
- Google Sheets link handling, including a private sheet.

Writing the tests caught a real bug: an employee ID that Excel stores as the number `1001.0` was being read as `E10010`, which would have rejected valid rows as "not on the roster".

## Project structure

```
consolidator/        config.py, read.py, validate.py, output.py, gsheets.py, __main__.py (the command)
config/              template.toml: columns, aliases, limits, period, categories
reference/           employees.csv: the HR roster used for checks
scripts/             generate_sample_files.py
samples/             4 department files, the master workbook and CSV, a fix list
tests/               51 pytest tests
docs/images/         screenshots
```
