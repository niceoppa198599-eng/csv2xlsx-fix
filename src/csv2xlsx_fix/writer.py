"""Conservative cell value typing, sheet name sanitization/deduplication, and XLSX writing."""

from __future__ import annotations

import datetime
import io
import re
from pathlib import Path
from typing import Any

import openpyxl

from .parsers import SheetData

# Invalid characters in Excel worksheet titles: \ / ? * [ ] :
_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]")

# Conservative numeric regexes:
# - Pure short integer: optional '-', then '0' OR [1-9] followed by 0..9 digits (max 10 digits total).
#   Excludes leading zeros ('00123', '01'), '+' prefix ('+86'), and >=11-digit IDs/phones/cards.
_CONSERVATIVE_INT_RE = re.compile(r"^-?(?:0|[1-9][0-9]{0,9})$")

# - Pure short decimal: optional '-', then '0' OR [1-9] with 0..9 digits, '.', then 1..6 digits.
#   Excludes leading zeros ('00.5'), scientific notation ('1e5'), currency/thousands ('1,234.56'),
#   and high-precision decimal strings that might lose precision in IEEE-754 float.
_CONSERVATIVE_FLOAT_RE = re.compile(r"^-?(?:0|[1-9][0-9]{0,9})\.[0-9]{1,6}$")


def sanitize_sheet_name(raw_name: str, used_lower: set[str]) -> str:
    """Sanitize a worksheet name to satisfy Excel limits (<=31 chars, legal chars, unique)."""
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", (raw_name or "").strip())
    cleaned = cleaned.strip("'").strip()
    if not cleaned:
        cleaned = "Sheet"

    base = cleaned[:31]
    candidate = base
    counter = 2
    while candidate.lower() in used_lower:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1

    used_lower.add(candidate.lower())
    return candidate


def coerce_cell_value(value: Any, from_text: bool = True, all_text: bool = False) -> tuple[Any, bool]:
    """Conservatively determine the value to write and whether to force Text ('@') format.

    Returns (written_value, force_text_format).

    Rules (conservative: prefer text over mistaken conversion):
    1. None or empty string -> (None, False).
    2. Native non-string values (int/float/bool/date/datetime from XLSX/ODS):
       - Keep native value, EXCEPT integers with >= 16 digits are converted to text to prevent
         Excel's 15-digit floating-point precision loss.
       - If all_text=True, stringify everything.
    3. String values:
       - If all_text=True or from_text=False (already explicitly a string in XLSX/ODS):
         Keep as text; mark force_text_format=True if it looks numeric or starts with '0'.
       - If from_text=True (CSV / HTML):
         - Preserve leading zeros (e.g. '00123', '01', '-007') as TEXT.
         - Preserve >= 11-digit numbers (phone numbers, bank cards, ID numbers, order IDs) as TEXT.
         - Preserve dates/times ('2026-01-05', '3-4'), scientific notation ('1E5'), currencies,
           percentages, booleans, '+'-prefixed strings, and '=...' strings as TEXT.
         - Convert ONLY clean short integers (<=10 digits, no leading zero, excluding '-0')
           and clean short decimals (no leading zero, <=6 decimal places, no trailing-zero loss?
           Wait: trailing zeros in decimals like '12.50' vs '12.5' — to be extra conservative,
           values like '1.10' with trailing zero after decimal could be version strings or
           fixed-format codes, wait: standard prices like '19.90' or '99.5' are common in CSV;
           we keep normal decimals as float unless trailing zero? No, keep clean decimals as float
           when matching _CONSERVATIVE_FLOAT_RE).
    """
    if value is None:
        return None, False

    if all_text:
        s = str(value)
        if s == "":
            return None, False
        return s, True

    if not isinstance(value, str):
        if isinstance(value, bool):
            return value, False
        if isinstance(value, int) and abs(value) >= 10**15:
            return str(value), True
        if isinstance(value, (int, float, datetime.date, datetime.datetime)):
            return value, False
        return str(value), True

    if value == "":
        return None, False

    # Already an explicit string from XLSX/ODS -> preserve as text without re-guessing
    if not from_text:
        looks_numeric_or_zero = value[:1] in "0123456789-+"
        return value, looks_numeric_or_zero

    stripped = value.strip()
    if stripped == "":
        return None, False

    # Explicit leading-zero preservation (e.g. '00123', '01', '-0', '-007')
    if stripped == "-0":
        return stripped, True
    if re.match(r"^-?0[0-9]+", stripped):
        return stripped, True

    # Pure short integer (<= 10 digits, no leading zero)
    if _CONSERVATIVE_INT_RE.match(stripped):
        return int(stripped), False

    # Pure short decimal (no leading zero, <= 6 decimal places, total digits <= 15)
    if _CONSERVATIVE_FLOAT_RE.match(stripped):
        digit_count = sum(ch.isdigit() for ch in stripped)
        if digit_count <= 15:
            return float(stripped), False

    # Everything else stays text; mark '@' format when string looks numeric/date/formula-like
    needs_text_fmt = stripped[:1] in "0123456789+-="
    return value, needs_text_fmt


def _display_width(value: Any) -> int:
    """Estimate terminal/Excel character width (CJK wide chars count as 2)."""
    if value is None:
        return 0
    text = str(value)
    longest_line = max(text.splitlines(), key=len, default="")
    width = 0
    for ch in longest_line:
        width += 2 if ord(ch) > 127 else 1
    return width


def write_xlsx_bytes(sheets: list[SheetData], all_text: bool = False) -> tuple[bytes, list[str], int]:
    """Write SheetData list into a standard Unicode .xlsx byte buffer.

    Returns (xlsx_bytes, final_sheet_names, total_rows).
    """
    wb = openpyxl.Workbook()
    # Remove default empty sheet created by openpyxl
    wb.remove(wb.active)

    used_names: set[str] = set()
    final_names: list[str] = []
    total_rows = 0

    for sheet in sheets:
        safe_name = sanitize_sheet_name(sheet.name, used_names)
        final_names.append(safe_name)
        ws = wb.create_sheet(title=safe_name)

        col_widths: dict[int, int] = {}

        for r_idx, row in enumerate(sheet.rows, start=1):
            total_rows += 1
            for c_idx, raw_val in enumerate(row, start=1):
                val, force_text = coerce_cell_value(
                    raw_val, from_text=sheet.from_text, all_text=all_text
                )
                cell = ws.cell(row=r_idx, column=c_idx)
                if val is None:
                    continue

                # Prevent CSV/HTML strings starting with '=' from being parsed as Excel formulas
                if isinstance(val, str) and sheet.from_text and val.startswith("="):
                    cell.value = val
                    cell.data_type = "s"
                    cell.number_format = "@"
                else:
                    cell.value = val
                    if force_text:
                        cell.number_format = "@"

                w = _display_width(val)
                if w > col_widths.get(c_idx, 0):
                    col_widths[c_idx] = w

        # Apply readable column widths (clamped to [8, 50])
        for c_idx, width in col_widths.items():
            col_letter = openpyxl.utils.get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = max(8, min(width + 3, 50))

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue(), final_names, total_rows


def write_xlsx_file(
    sheets: list[SheetData],
    output_path: Path,
    all_text: bool = False,
) -> tuple[list[str], int]:
    """Write SheetData list directly to an .xlsx file on disk."""
    xlsx_bytes, final_names, total_rows = write_xlsx_bytes(sheets, all_text=all_text)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(xlsx_bytes)
    return final_names, total_rows
