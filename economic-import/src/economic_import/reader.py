"""Read ledger sheets with a two-row header into a structured Ledger.

Expected layout (columns may move, headers are matched by name):

    Row H-1:  Regnskabsår 2026 | ... | TRY | Market Rate | Bank |    | Gebyrer | Mellemregning |    | ...
    Row H:    Dato | Type | Forklaring | Bilag | | | Ind | Ud | Ud | Ind | Ud | ...
    Row H+1…: transactions (optionally preceded by an opening balance row, e.g. "Saldo primo")
    Bottom:   totals rows (SUM formulas) and a balance row

A blank category cell above an Ind/Ud cell inherits the category to its left
(this is how a category spanning "Ind" and "Ud" is usually drawn / merged).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

from .config import Config, Holding
from .issues import Issue, Severity
from .normalize import (
    cell_text,
    is_blank,
    is_excel_error,
    is_formula,
    norm,
    number_to_decimal,
    parse_date_text,
    parse_number_text,
)

# Roles a column can have
DATE, TYPE, TEXT, VOUCHER = "date", "type", "text", "voucher"
BANK, CATEGORY, RATE, INFO = "bank", "category", "rate", "info"

FIXED_HEADERS = {
    "dato": DATE, "date": DATE,
    "type": TYPE,
    "forklaring": TEXT, "tekst": TEXT, "beskrivelse": TEXT, "text": TEXT, "description": TEXT,
    "bilag": VOUCHER, "billag": VOUCHER, "bilagsnr": VOUCHER, "bilagsnr.": VOUCHER,
    "bilag nr": VOUCHER, "bilag nr.": VOUCHER, "voucher": VOUCHER,
}
DIRECTIONS = {"ind": "ind", "ud": "ud"}

FISCAL_YEAR_RE = re.compile(r"^regnskabs(år|aar|ar)$")
OPENING_RE = re.compile(r"\b(primo|overført|overfort|opening|åbningssaldo|startsaldo|fra sidste år)\b")
TOTAL_RE = re.compile(r"\b(i alt|ialt|total|totaler|sum|summer|saldo|balance|ultimo|resultat)\b")
AUTO_RATE_RE = re.compile(r"\b(rate|kurs|valutakurs)\b")

# Data rows, opening balance rows, and totals/balance rows at the bottom
DATA, OPENING, FOOTER = "data", "opening", "footer"


@dataclass
class Column:
    index: int
    category: str
    direction: str | None
    role: str
    inherited: bool = False

    @property
    def letter(self) -> str:
        return get_column_letter(self.index)

    @property
    def label(self) -> str:
        if self.direction:
            return f"{self.category or '<unnamed>'} ({self.direction.capitalize()})"
        return self.category or "<unnamed>"


@dataclass
class Row:
    number: int
    kind: str
    date: date | None = None
    type: str = ""
    text: str = ""
    voucher: str = ""
    amounts: dict[int, Decimal] = field(default_factory=dict)
    rate: Decimal | None = None

    @property
    def label(self) -> str:
        return " ".join(p for p in (self.type, self.text) if p)

    def has_amounts(self) -> bool:
        return any(v != 0 for v in self.amounts.values())


@dataclass
class FooterCell:
    row: int
    column: int
    formula: str | None  # None = hard-coded number
    value: Decimal | None  # cached / typed value


@dataclass
class Ledger:
    file: Path
    sheet: str
    holding: Holding
    configured: bool
    header_row: int
    fiscal_year: int | None = None
    columns: list[Column] = field(default_factory=list)
    rows: list[Row] = field(default_factory=list)
    footer_cells: list[FooterCell] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    fixed: dict[str, int] = field(default_factory=dict)  # role -> column index
    missing_cached_values: bool = False
    base_currency: str = "DKK"

    def add(self, severity: Severity, code: str, message: str, *, row: int | None = None,
            column: int | None = None) -> None:
        cell = f"{get_column_letter(column)}{row}" if row and column else ""
        self.issues.append(Issue(severity, code, message, self.file.name, self.sheet, cell, row))

    def columns_with_role(self, *roles: str) -> list[Column]:
        return [c for c in self.columns if c.role in roles]

    @property
    def bank_columns(self) -> list[Column]:
        return self.columns_with_role(BANK)

    @property
    def category_columns(self) -> list[Column]:
        return self.columns_with_role(CATEGORY)

    @property
    def posting_columns(self) -> list[Column]:
        return self.columns_with_role(BANK, CATEGORY)

    @property
    def rate_column(self) -> Column | None:
        cols = self.columns_with_role(RATE)
        return cols[0] if cols else None

    def rows_of(self, kind: str) -> list[Row]:
        return [r for r in self.rows if r.kind == kind]

    @property
    def data_rows(self) -> list[Row]:
        return self.rows_of(DATA)

    @property
    def opening_rows(self) -> list[Row]:
        return self.rows_of(OPENING)

    @property
    def footer_rows(self) -> list[Row]:
        return self.rows_of(FOOTER)

    @property
    def is_foreign(self) -> bool:
        return self.holding.currency != self.base_currency


def read_workbook(path: Path, config: Config) -> tuple[list[Ledger], list[str]]:
    """Return (ledgers, names of sheets without a ledger header)."""
    wb_values = load_workbook(path, data_only=True)
    wb_formulas = load_workbook(path, data_only=False)
    ledgers: list[Ledger] = []
    skipped: list[str] = []
    try:
        for ws in wb_values.worksheets:
            wf = wb_formulas[ws.title]
            header_row = _find_header_row(ws, config.header_search_rows)
            if header_row is None:
                skipped.append(ws.title)
                continue
            holding = config.holding_for(path.name, ws.title)
            configured = holding is not None
            ledger = Ledger(
                file=path,
                sheet=ws.title,
                holding=holding or config.default_holding(ws.title),
                configured=configured,
                header_row=header_row,
                base_currency=config.base_currency,
            )
            _parse(ledger, ws, wf, config)
            if ws.sheet_state != "visible":
                ledger.add(Severity.INFO, "hidden-sheet", f"Sheet is {ws.sheet_state}.")
            ledgers.append(ledger)
    finally:
        wb_values.close()
        wb_formulas.close()
    return ledgers, skipped


def _find_header_row(ws, max_rows: int) -> int | None:
    for r in range(1, min(ws.max_row, max_rows) + 1):
        for c in range(1, ws.max_column + 1):
            if FIXED_HEADERS.get(norm(ws.cell(r, c).value)) == DATE:
                return r
    return None


def _to_year(value: object) -> int | None:
    if isinstance(value, (int, float)) and 1900 < value < 2200:
        return int(value)
    if isinstance(value, str) and re.fullmatch(r"\s*\d{4}\s*", value):
        return int(value)
    if isinstance(value, (datetime, date)):
        return value.year
    return None


def _parse(ledger: Ledger, ws, wf, config: Config) -> None:
    h = ledger.header_row
    max_col = ws.max_column
    holding = ledger.holding

    # --- Fiscal year ("Regnskabsår 2026") anywhere above the header row ---
    skip_cells: set[tuple[int, int]] = set()
    for r in range(1, h):
        for c in range(1, max_col + 1):
            if FISCAL_YEAR_RE.match(norm(ws.cell(r, c).value)):
                skip_cells.add((r, c))
                for c2 in range(c + 1, max_col + 1):
                    v = ws.cell(r, c2).value
                    if not is_blank(v):
                        skip_cells.add((r, c2))
                        ledger.fiscal_year = _to_year(v)
                        if ledger.fiscal_year is None:
                            ledger.add(Severity.WARNING, "fiscal-year", f"Cannot read fiscal year from {v!r}.",
                                       row=r, column=c2)
                        break

    # --- Fixed columns (Dato, Type, Forklaring, Bilag) ---
    for c in range(1, max_col + 1):
        role = FIXED_HEADERS.get(norm(ws.cell(h, c).value))
        if role and role not in ledger.fixed:
            ledger.fixed[role] = c
    for role, header in ((TEXT, "Forklaring"), (VOUCHER, "Bilag")):
        if role not in ledger.fixed:
            ledger.add(Severity.WARNING, "missing-column", f"No '{header}' column found in header row {h}.")

    # --- Amount / info columns ---
    ignore = {norm(x) for x in config.ignore_columns + holding.ignore_columns}
    bank_name = norm(holding.bank_column)
    rate_name = norm(holding.rate_column) if holding.rate_column else None
    fixed_cols = set(ledger.fixed.values())
    last_category = ""
    for c in range(1, max_col + 1):
        if c in fixed_cols:
            last_category = ""
            continue
        top = ws.cell(h - 1, c).value if h > 1 and (h - 1, c) not in skip_cells else None
        sub = ws.cell(h, c).value
        direction = DIRECTIONS.get(norm(sub))
        category = cell_text(top)
        if not category and not direction and not is_blank(sub):
            category = cell_text(sub)  # e.g. "Kurs" typed in the lower header row
        inherited = False
        if category:
            last_category = category
        elif direction and last_category:
            category, inherited = last_category, True
        elif not direction:
            continue  # empty column

        key = norm(category)
        if key in ignore:
            role = INFO
        elif direction and key == bank_name:
            role = BANK
        elif not direction and (key == rate_name if rate_name else bool(AUTO_RATE_RE.search(key))):
            role = RATE
        elif direction:
            role = CATEGORY
        else:
            role = INFO
        ledger.columns.append(Column(c, category, direction, role, inherited))

    if rate_name and ledger.rate_column is None:
        ledger.add(Severity.WARNING, "rate-column-missing",
                   f"Configured rate_column '{holding.rate_column}' not found in the header.")

    _parse_rows(ledger, ws, wf)


def _parse_rows(ledger: Ledger, ws, wf) -> None:
    f = ledger.fixed
    posting = ledger.posting_columns
    rate_col = ledger.rate_column
    in_footer = False
    seen_data = False

    for r in range(ledger.header_row + 1, ws.max_row + 1):
        def val(c: int | None):
            return ws.cell(r, c).value if c else None

        def formula(c: int):
            return wf.cell(r, c).value

        date_raw = val(f.get(DATE))
        type_ = cell_text(val(f.get(TYPE)))
        text = cell_text(val(f.get(TEXT)))
        voucher = cell_text(val(f.get(VOUCHER)))
        raw_amounts = {col.index: val(col.index) for col in posting}
        rate_raw = val(rate_col.index) if rate_col else None
        has_formulas = any(is_formula(formula(c)) for c in raw_amounts)

        if (all(is_blank(v) for v in raw_amounts.values()) and not has_formulas
                and all(is_blank(x) for x in (date_raw, type_, text, voucher, rate_raw))):
            continue

        label = norm(f"{type_} {text}")
        has_date = not is_blank(date_raw)
        has_sum = any(is_formula(formula(c)) and "SUM(" in str(formula(c)).upper() for c in raw_amounts)

        if in_footer and not has_date:
            kind = FOOTER
        elif not has_date and (OPENING_RE.search(label) or (not seen_data and TOTAL_RE.search(label))):
            kind = OPENING
        elif not has_date and seen_data and (TOTAL_RE.search(label) or has_sum):
            kind = FOOTER
            in_footer = True
        else:
            kind = DATA
            if in_footer:
                ledger.add(Severity.ERROR, "row-below-totals",
                           "Transaction is below the totals rows, so it is NOT included in the sums.", row=r)

        row = Row(number=r, kind=kind, type=type_, text=text, voucher=voucher)
        ledger.rows.append(row)

        if kind == FOOTER:
            _read_footer(ledger, r, raw_amounts, formula)
            continue

        if kind == DATA:
            seen_data = True
            if has_date:
                row.date = _read_date(ledger, r, f[DATE], date_raw)
        for c, raw in raw_amounts.items():
            amount = _read_number(ledger, r, c, raw, formula(c), "amount")
            if amount is not None:
                row.amounts[c] = amount
        if rate_col:
            row.rate = _read_number(ledger, r, rate_col.index, rate_raw, formula(rate_col.index), "rate")


def _read_footer(ledger: Ledger, r: int, raw_amounts: dict[int, object], formula) -> None:
    for c, raw in raw_amounts.items():
        fx = formula(c)
        if is_excel_error(raw):
            ledger.add(Severity.ERROR, "formula-error", f"Totals cell shows error {raw}.", row=r, column=c)
            continue
        value = number_to_decimal(raw) if isinstance(raw, (int, float)) and not isinstance(raw, bool) else None
        if is_formula(fx):
            if raw is None:
                ledger.missing_cached_values = True
            ledger.footer_cells.append(FooterCell(r, c, fx, value))
        elif value is not None:
            ledger.footer_cells.append(FooterCell(r, c, None, value))


def _read_date(ledger: Ledger, r: int, c: int, raw: object) -> date | None:
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if isinstance(raw, (int, float)) and not isinstance(raw, bool) and 20000 < raw < 80000:
        d = from_excel(raw)
        ledger.add(Severity.WARNING, "date-as-number",
                   f"Date is stored as a number ({raw}); read as {d:%d-%m-%Y}. Format the cell as a date.",
                   row=r, column=c)
        return d.date() if isinstance(d, datetime) else d
    if isinstance(raw, str):
        d = parse_date_text(raw)
        if d:
            ledger.add(Severity.WARNING, "date-as-text",
                       f"Date is stored as text ('{raw}'); read as {d:%d-%m-%Y}. Format the cell as a date.",
                       row=r, column=c)
            return d
    ledger.add(Severity.ERROR, "bad-date", f"Cannot read date {raw!r}.", row=r, column=c)
    return None


def _read_number(ledger: Ledger, r: int, c: int, raw: object, fx: object, what: str) -> Decimal | None:
    if is_blank(raw):
        if is_formula(fx):
            ledger.add(Severity.ERROR, "no-cached-value",
                       f"The formula {fx} has no saved value. Open the file and save it again in Excel or "
                       "Google Sheets.", row=r, column=c)
        return None
    if isinstance(raw, bool) or isinstance(raw, (datetime, date)):
        ledger.add(Severity.ERROR, f"bad-{what}", f"Unexpected {type(raw).__name__} value {raw!r} in {what} column.",
                   row=r, column=c)
        return None
    if isinstance(raw, (int, float)):
        return number_to_decimal(raw)
    if is_excel_error(raw):
        ledger.add(Severity.ERROR, "formula-error", f"Cell shows error {raw}.", row=r, column=c)
        return None
    parsed = parse_number_text(str(raw))
    if parsed is not None:
        ledger.add(Severity.WARNING, "number-as-text",
                   f"Number is stored as text ('{raw}'); read as {parsed}. It may be missing from the column SUM.",
                   row=r, column=c)
        return parsed
    ledger.add(Severity.ERROR, f"bad-{what}", f"Non-numeric value {raw!r} in {what} column.", row=r, column=c)
    return None
