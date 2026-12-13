"""Read one department file: find the data sheet and header row, and map its columns to the template.

Nothing is converted here. Values stay exactly as typed, so validation can report them as they were.
"""

from dataclasses import dataclass, field
from difflib import get_close_matches
from pathlib import Path

import pandas as pd

from .config import Template, normalize_header

FUZZY_CUTOFF = 0.85   # how close an unknown header must be to a known one to be matched (0-1)
MIN_HEADER_MATCHES = 3


@dataclass
class ColumnMatch:
    original: str
    standard: str | None
    method: str          # "exact", "fuzzy", "ignored (extra)", "ignored (duplicate)"


@dataclass
class FileRead:
    file: str
    sheet: str = ""
    header_row: int = 0                  # as Excel shows it (1-based)
    matches: list[ColumnMatch] = field(default_factory=list)
    missing_required: list[str] = field(default_factory=list)
    rows: pd.DataFrame | None = None     # standard columns + source_row, values as typed
    error: str = ""

    @property
    def ok(self) -> bool:
        return not self.error


def _sheets(path: Path) -> dict[str, pd.DataFrame]:
    if path.suffix.lower() == ".csv":
        return {"(csv)": pd.read_csv(path, header=None, dtype=str, keep_default_na=False, encoding="utf-8-sig")}
    return pd.read_excel(path, sheet_name=None, header=None, dtype=object)


def _match_header(cell, template: Template) -> tuple[str | None, str]:
    text = normalize_header(cell)
    if not text or text.startswith("unnamed"):
        return None, "ignored (blank)"
    aliases = template.alias_map
    if text in aliases:
        return aliases[text], "exact"
    close = get_close_matches(text, aliases, n=1, cutoff=FUZZY_CUTOFF)
    if close:
        return aliases[close[0]], "fuzzy"
    return None, "ignored (extra)"


def _find_header(grid: pd.DataFrame, template: Template) -> tuple[int, int]:
    """The row (0-based) whose cells match the most template columns, and how many it matched."""
    best_row, best = -1, 0
    for i in range(min(len(grid), template.max_header_scan_rows)):
        found = {_match_header(v, template)[0] for v in grid.iloc[i]} - {None}
        if len(found) > best:
            best_row, best = i, len(found)
    return best_row, best


def read_file(path: Path, template: Template) -> FileRead:
    result = FileRead(file=path.name)
    try:
        sheets = _sheets(path)
    except Exception as exc:  # unreadable or corrupt file
        result.error = f"Could not open the file: {exc}"
        return result

    # Use the sheet that looks most like the template (skips "Instructions" and similar)
    scored = [(name, *_find_header(grid, template)) for name, grid in sheets.items()]
    sheet, header_idx, score = max(scored, key=lambda s: s[2])
    if score < MIN_HEADER_MATCHES:
        result.error = (f"No header row found: no sheet has {MIN_HEADER_MATCHES} or more template columns "
                        f"in its first {template.max_header_scan_rows} rows")
        return result
    grid = sheets[sheet]
    result.sheet, result.header_row = sheet, header_idx + 1

    keep = {}
    for j, cell in enumerate(grid.iloc[header_idx]):
        standard, method = _match_header(cell, template)
        if standard and standard in keep.values():
            standard, method = None, "ignored (duplicate)"
        if method != "ignored (blank)":
            result.matches.append(ColumnMatch(str(cell).strip(), standard, method))
        if standard:
            keep[j] = standard

    result.missing_required = [c for c in template.required if c not in keep.values()]
    if result.missing_required:
        result.error = "Missing required columns: " + ", ".join(result.missing_required)
        return result

    data = grid.iloc[header_idx + 1:, list(keep)].copy()
    data.columns = list(keep.values())
    for col in template.names:  # optional columns the file doesn't have
        if col not in data.columns:
            data[col] = None
    data["source_row"] = data.index + 1  # Excel row number, so a department can find the row
    result.rows = data[template.names + ["source_row"]].reset_index(drop=True)
    return result
