"""Helpers for turning messy spreadsheet cell values into clean Python values."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

EXCEL_ERRORS = {
    "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!",
    "#ERROR!", "#SPILL!", "#CALC!", "#GETTING_DATA",
}

_DATE_FORMATS = ("%d-%m-%Y", "%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d.%m.%y", "%d/%m/%y")


def norm(value: object) -> str:
    """Normalise header text: trim, collapse whitespace, casefold, drop trailing '?'/':'."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = re.sub(r"\s+", " ", text).strip().casefold()
    return text.strip(" ?:*").strip()


def is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def is_formula(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")


def is_excel_error(value: object) -> bool:
    return isinstance(value, str) and value.strip().upper() in EXCEL_ERRORS


def cell_text(value: object) -> str:
    """Render a cell as text (e.g. voucher numbers stored as 12.0 become '12')."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return re.sub(r"\s+", " ", str(value)).strip()


def number_to_decimal(value: int | float) -> Decimal:
    """Convert an Excel number to Decimal, removing float noise like 0.30000000000000004."""
    if isinstance(value, int):
        return Decimal(value)
    return Decimal(str(round(value, 6)))


def parse_number_text(text: str) -> Decimal | None:
    """Parse numbers typed as text, e.g. '1.234,50', '1,234.50', '-100 kr', '(250)'.

    Ambiguous values like '1,234' are read the Danish way (comma = decimal separator).
    """
    s = text.replace("\u00a0", " ").strip()
    s = re.sub(r"(?i)\b(kr|dkk|try|eur|usd|gbp)\b\.?", "", s).strip()
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative, s = True, s[1:-1]
    s = s.replace(" ", "")
    if re.fullmatch(r"[-+]?\d{1,3}(\.\d{3})+(,\d+)?", s) or re.fullmatch(r"[-+]?\d+,\d+", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"[-+]?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    elif not re.fullmatch(r"[-+]?\d+(\.\d+)?", s):
        return None
    try:
        result = Decimal(s)
    except InvalidOperation:
        return None
    return -result if negative else result


def parse_date_text(text: str, formats: tuple[str, ...] | list[str] = _DATE_FORMATS) -> date | None:
    s = re.sub(r"\s+", " ", text.strip())
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def fmt_amount(value: Decimal, decimals: int = 2) -> str:
    """Danish display format: 1.234,56"""
    text = f"{value:,.{decimals}f}"
    return text.replace(",", "\u0000").replace(".", ",").replace("\u0000", ".")
