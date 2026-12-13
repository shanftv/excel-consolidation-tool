"""Load the template definition (config/template.toml) into a small, typed object."""

import re
import tomllib
from dataclasses import dataclass
from datetime import date
from pathlib import Path


def normalize_header(text: object) -> str:
    """'Emp. ID ' -> 'emp id', 'Amount (USD)' -> 'amount usd': case, spaces and punctuation ignored."""
    return re.sub(r"[^a-z0-9#$]+", " ", str(text).lower()).strip()


@dataclass(frozen=True)
class Column:
    name: str
    aliases: tuple[str, ...]
    required: bool
    type: str


@dataclass(frozen=True)
class Template:
    columns: tuple[Column, ...]
    period_start: date
    period_end: date
    max_amount: float
    approval_threshold: float
    max_header_scan_rows: int
    categories: dict[str, str]      # spelling (normalized) -> standard category

    @property
    def alias_map(self) -> dict[str, str]:
        """Normalized alias -> standard column name."""
        out = {}
        for col in self.columns:
            for alias in (col.name, *col.aliases):
                out[normalize_header(alias)] = col.name
        return out

    @property
    def required(self) -> list[str]:
        return [c.name for c in self.columns if c.required]

    @property
    def names(self) -> list[str]:
        return [c.name for c in self.columns]


def load_template(path: Path) -> Template:
    cfg = tomllib.loads(path.read_text(encoding="utf-8"))
    categories = {}
    for standard, spellings in cfg["categories"].items():
        for s in (standard, *spellings):
            categories[normalize_header(s)] = standard
    return Template(
        columns=tuple(Column(c["name"], tuple(c["aliases"]), c["required"], c["type"]) for c in cfg["columns"]),
        period_start=cfg["period"]["start"], period_end=cfg["period"]["end"],
        max_amount=float(cfg["limits"]["max_amount"]),
        approval_threshold=float(cfg["limits"]["approval_threshold"]),
        max_header_scan_rows=int(cfg["limits"]["max_header_scan_rows"]),
        categories=categories,
    )
