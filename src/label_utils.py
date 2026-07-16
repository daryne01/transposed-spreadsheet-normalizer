"""Label normalisation, alias resolution, and date reconstruction utilities."""

import re
import calendar
from datetime import date
from pathlib import Path
from typing import Optional

import yaml


def load_config(config_path: Optional[str] = None) -> dict:
    """Load the aliases.yaml configuration."""
    if config_path is None:
        config_path = str(Path(__file__).parent.parent / "config" / "aliases.yaml")
    with open(config_path) as f:
        return yaml.safe_load(f)


def normalise_label(raw: str) -> str:
    """Normalise a raw cell label for matching.

    - Strip leading/trailing whitespace
    - Lowercase
    - Collapse multiple spaces to one
    - Strip trailing colon
    - Strip trailing parenthesised pure-number capacity e.g. "(500)"
    """
    if not isinstance(raw, str):
        return ""
    s = raw.strip().lower()
    s = re.sub(r"\s+", " ", s)
    # Strip trailing capacity like "(500)" or "(1000)"
    s = re.sub(r"\s*\(\d+\)\s*$", "", s)
    # Strip trailing colon only if it's a final char (not mid-label like "p1/p2:")
    # Actually, keep trailing colons — they're part of some canonical labels
    return s


def build_alias_map(config: dict) -> dict[str, str]:
    """Build normalised-alias → canonical-name lookup from config."""
    alias_map: dict[str, str] = {}
    for canonical, aliases in config.get("aliases", {}).items():
        for alias in aliases:
            alias_map[normalise_label(alias)] = canonical
    return alias_map


def is_section_header(label: str, config: dict) -> bool:
    """Check if a normalised label is a section header."""
    return label in [normalise_label(h) for h in config.get("section_headers", [])]


def is_engine_header(label: str, config: dict) -> bool:
    """Check if a normalised label is an engine sub-header (e1, e2)."""
    return label in [normalise_label(h) for h in config.get("engine_headers", [])]


# ── Date reconstruction ─────────────────────────────────────────────

# Sheet name → (year, month)
_MONTH_PATTERNS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def parse_sheet_name(sheet_name: str) -> Optional[tuple[int, int]]:
    """Parse 'Jan 25', 'March 26', 'Sept 24' etc. → (year, month)."""
    m = re.match(r"([A-Za-z]+)\s*(\d{2,4})", sheet_name.strip())
    if not m:
        return None
    month_str = m.group(1).lower()[:3]
    year_str = m.group(2)
    month = _MONTH_PATTERNS.get(month_str)
    if month is None:
        return None
    year = int(year_str)
    if year < 100:
        year += 2000
    return (year, month)


# Ordinal day headers → day number
_ORDINAL_RE = re.compile(r"^(\d{1,2})(?:st|nd|rd|th)$", re.IGNORECASE)


def parse_day_header(header: str) -> Optional[int]:
    """Parse '1st', '2nd', '31st' → day number, or None."""
    if not isinstance(header, str):
        return None
    m = _ORDINAL_RE.match(header.strip())
    if m:
        return int(m.group(1))
    return None


def reconstruct_date(year: int, month: int, day: int) -> Optional[date]:
    """Build a date, returning None for impossible dates (Feb 30, etc.)."""
    max_day = calendar.monthrange(year, month)[1]
    if day < 1 or day > max_day:
        return None
    return date(year, month, day)


def find_header_row(rows: list[tuple], max_row: int = 5) -> int:
    """Auto-detect which row contains the day headers ('1st', '2nd', ...).

    `rows` is a list of row-value-tuples (rows[0] == sheet row 1), as produced by
    ws.iter_rows(values_only=True). Scans rows 1-max_row looking for a row with at
    least 3 ordinal-matching cells. Falls back to row 2 if nothing found.
    """
    for i in range(min(max_row, len(rows))):
        row = rows[i]
        ordinal_count = 0
        for val in row[:40]:
            if isinstance(val, str) and _ORDINAL_RE.match(val.strip()):
                ordinal_count += 1
                if ordinal_count >= 3:
                    return i + 1  # 1-indexed row number
    return 2  # fallback
