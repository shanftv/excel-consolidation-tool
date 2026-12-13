"""Download Google Sheets as .xlsx so they go through exactly the same steps as uploaded files.

List one link per line in a text file and pass it with --google-sheets. Each sheet must be shared as
"Anyone with the link can view" (or published); private sheets need the Google API and a sign-in,
which this tool deliberately does not handle.
"""

import re
import urllib.request
from pathlib import Path

SHEET_ID = re.compile(r"/spreadsheets/d/([a-zA-Z0-9_-]{20,})")


def export_url(link: str) -> str:
    """Any Google Sheets link -> its .xlsx download link."""
    m = SHEET_ID.search(link)
    if not m:
        raise ValueError(f"Not a Google Sheets link: {link}")
    return f"https://docs.google.com/spreadsheets/d/{m[1]}/export?format=xlsx"


def read_links(path: Path) -> list[str]:
    lines = [ln.strip() for ln in path.read_text(encoding="utf-8").splitlines()]
    return [ln for ln in lines if ln and not ln.startswith("#")]


def download(links: list[str], folder: Path, fetch=None) -> tuple[list[Path], list[str]]:
    """Save each sheet as <folder>/gsheet_<id>.xlsx. Returns the saved files and any errors."""
    fetch = fetch or (lambda url: urllib.request.urlopen(url, timeout=30).read())
    folder.mkdir(parents=True, exist_ok=True)
    saved, errors = [], []
    for link in links:
        try:
            url = export_url(link)
            data = fetch(url)
            if not data.startswith(b"PK"):  # an .xlsx is a zip; anything else is a sign-in page
                raise ValueError("did not return a spreadsheet (is it shared as 'anyone with the link'?)")
            path = folder / f"gsheet_{SHEET_ID.search(link)[1][:12]}.xlsx"
            path.write_bytes(data)
            saved.append(path)
        except Exception as exc:
            errors.append(f"{link}: {exc}")
    return saved, errors
