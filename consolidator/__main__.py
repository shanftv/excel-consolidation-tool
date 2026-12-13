"""Consolidate department expense files into one master dataset.

    python -m consolidator                                  # every file in data/inbox
    python -m consolidator --google-sheets sheets.txt       # plus Google Sheets listed one link per line

Writes output/master_expenses_<period>.xlsx and .csv, plus output/fix_lists/<file>_issues.csv for
every file with problems. Each run is logged to logs/consolidation.log. Exits with code 1 if the
run fails, and with code 2 if any whole file was rejected, so a scheduler or script can react.
"""

import argparse
import logging
import sys
import time
from pathlib import Path

import pandas as pd

from .config import load_template
from .gsheets import download, read_links
from .output import write_outputs
from .read import read_file
from .validate import validate

ROOT = Path(__file__).resolve().parent.parent
SUPPORTED = {".xlsx", ".xlsm", ".csv"}


def parse_args(argv=None) -> argparse.Namespace:
    p = argparse.ArgumentParser(prog="python -m consolidator", description=__doc__.splitlines()[0])
    p.add_argument("--inbox", type=Path, default=ROOT / "data" / "inbox", help="folder with department files")
    p.add_argument("--config", type=Path, default=ROOT / "config" / "template.toml")
    p.add_argument("--roster", type=Path, default=ROOT / "reference" / "employees.csv")
    p.add_argument("--out", type=Path, default=ROOT / "output")
    p.add_argument("--google-sheets", type=Path, help="text file with one Google Sheets link per line")
    p.add_argument("--log", type=Path, default=ROOT / "logs" / "consolidation.log")
    return p.parse_args(argv)


def setup_logging(path: Path) -> logging.Logger:
    path.parent.mkdir(parents=True, exist_ok=True)
    log = logging.getLogger("consolidator")
    log.setLevel(logging.INFO)
    for old in list(log.handlers):
        log.removeHandler(old)
        old.close()
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    for h in (logging.FileHandler(path, encoding="utf-8"), logging.StreamHandler(sys.stdout)):
        h.setFormatter(fmt)
        log.addHandler(h)
    return log


def run(args: argparse.Namespace, log: logging.Logger) -> int:
    start = time.perf_counter()
    template = load_template(args.config)
    files = sorted(p for p in args.inbox.iterdir() if p.suffix.lower() in SUPPORTED and not p.name.startswith("~$"))
    if args.google_sheets:
        saved, errors = download(read_links(args.google_sheets), args.inbox / "_google_sheets")
        files += saved
        for e in errors:
            log.warning("Google Sheet skipped: %s", e)
    if not files:
        raise FileNotFoundError(f"No .xlsx or .csv files in {args.inbox}")

    reads = [read_file(p, template) for p in files]
    res = validate(reads, template, pd.read_csv(args.roster, dtype=str))
    period = f"{template.period_start:%Y-%m}"
    paths = write_outputs(res, reads, args.out, period)

    f = pd.DataFrame(res.files)
    log.info("%d files, %s rows read: %s accepted, %s rejected, %d flagged",
             len(reads), f"{f['rows_read'].sum():,}", f"{f['accepted'].sum():,}", f"{f['rejected'].sum():,}",
             int((res.master["flags"] != "").sum()) if len(res.master) else 0)
    for row in f[f["status"] == "Rejected"].itertuples():
        log.warning("FILE REJECTED %s: %s", row.file, row.note)
    log.info("Wrote %s, %s and %d fix lists in %.1fs", paths["workbook"].name, paths["csv"].name,
             len(list(paths["fix_lists"].glob("*.csv"))), time.perf_counter() - start)
    return 2 if (f["status"] == "Rejected").any() else 0


def main(argv=None) -> int:
    args = parse_args(argv)
    log = setup_logging(args.log)
    try:
        return run(args, log)
    except Exception:
        log.exception("Consolidation failed")
        return 1


if __name__ == "__main__":
    sys.exit(main())
