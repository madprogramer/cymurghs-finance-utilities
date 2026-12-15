"""Consistency checks on a parsed Ledger. ERROR-level issues block export."""

from __future__ import annotations

import re
import statistics
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from openpyxl.utils import column_index_from_string, get_column_letter

from .config import Config
from .issues import Severity
from .normalize import fmt_amount
from .reader import Ledger, Row

ERROR, WARNING, INFO = Severity.ERROR, Severity.WARNING, Severity.INFO

# A1:B9 range, not preceded by a sheet qualifier ('Other'!A1:A9 is ignored)
RANGE_RE = re.compile(r"(?<![A-Za-z0-9_!'.])\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)")


@dataclass
class Summary:
    transactions: int = 0
    first_date: date | None = None
    last_date: date | None = None
    opening: Decimal = Decimal(0)
    bank_in: Decimal = Decimal(0)
    bank_out: Decimal = Decimal(0)
    category_totals: dict[str, Decimal] = field(default_factory=dict)

    @property
    def closing(self) -> Decimal:
        return self.opening + self.bank_in - self.bank_out


def signed(ledger: Ledger, row: Row, columns) -> Decimal:
    """Ind counts positive, Ud negative."""
    total = Decimal(0)
    for col in columns:
        v = row.amounts.get(col.index, Decimal(0))
        total += v if col.direction == "ind" else -v
    return total


def summarize(ledger: Ledger) -> Summary:
    s = Summary()
    dated = [r.date for r in ledger.data_rows if r.date]
    s.transactions = sum(1 for r in ledger.data_rows if r.has_amounts())
    s.first_date, s.last_date = (min(dated), max(dated)) if dated else (None, None)
    for row in ledger.opening_rows:
        s.opening += signed(ledger, row, ledger.bank_columns)
    for row in ledger.data_rows:
        for col in ledger.bank_columns:
            v = row.amounts.get(col.index, Decimal(0))
            if col.direction == "ind":
                s.bank_in += v
            else:
                s.bank_out += v
        for col in ledger.category_columns:
            v = row.amounts.get(col.index)
            if v:
                s.category_totals[col.label] = s.category_totals.get(col.label, Decimal(0)) + v
    return s


def validate(ledger: Ledger, config: Config) -> None:
    _check_structure(ledger, config)
    _check_rows(ledger, config)
    _check_duplicates(ledger)
    _check_rates(ledger, config)
    _check_footer(ledger, config)


# --------------------------------------------------------------------------- structure
def _check_structure(ledger: Ledger, config: Config) -> None:
    holding = ledger.holding
    if config.holdings and not ledger.configured:
        ledger.add(WARNING, "sheet-not-configured",
                   "Sheet looks like a ledger but does not match any [[holdings]] entry in the config, so it "
                   "will not be exported.")
    if not ledger.bank_columns:
        ledger.add(ERROR if ledger.configured else WARNING, "no-bank-column",
                   f"No '{holding.bank_column}' Ind/Ud columns found. Rows cannot be checked for balance. "
                   "Set 'bank_column' for this holding in the config.")
    if ledger.configured and holding.bank_account is None:
        ledger.add(ERROR, "no-bank-account", f"Holding '{holding.name}' has no 'bank_account' in the config.")
    if ledger.fiscal_year is None:
        ledger.add(INFO, "fiscal-year", "No 'Regnskabsår' found above the header. Fiscal-year date check skipped.")

    seen: dict[tuple[str, str | None], str] = {}
    for col in ledger.posting_columns:
        key = (col.category.casefold(), col.direction)
        if key in seen:
            ledger.add(WARNING, "duplicate-column",
                       f"Column {col.letter} '{col.label}' duplicates column {seen[key]}. Check the header row "
                       "(a blank header inherits the category to its left).")
        else:
            seen[key] = col.letter
        if not col.category:
            ledger.add(ERROR, "unnamed-column", f"Column {col.letter} has Ind/Ud but no category header.")

    used = {c for r in ledger.data_rows for c, v in r.amounts.items() if v}
    if not config.accounts and not any(h.accounts for h in config.holdings):
        ledger.add(INFO, "no-mapping", "No [accounts] mapping is configured. Account checks skipped.")
        return
    for col in ledger.category_columns:
        if config.account_for(holding, col.category) is None:
            if col.index in used:
                ledger.add(ERROR if ledger.configured else WARNING, "unmapped-category",
                           f"Column {col.letter} '{col.category}' has no e-conomic account. Add it under [accounts].")
            else:
                ledger.add(INFO, "unmapped-category",
                           f"Column {col.letter} '{col.category}' has no account mapping (the column is empty).")


# --------------------------------------------------------------------------- rows
def _check_rows(ledger: Ledger, config: Config) -> None:
    tol = config.tolerance
    date_col = ledger.fixed.get("date")
    voucher_col = ledger.fixed.get("voucher")
    prev_date: date | None = None
    voucher_dates: dict[str, set[date]] = defaultdict(set)
    voucher_first_row: dict[str, int] = {}

    for row in ledger.data_rows:
        r = row.number
        if not row.has_amounts():
            if row.date or row.label:
                ledger.add(INFO, "no-amounts", "Row has no amounts and will be ignored.", row=r)
            continue

        # Date
        if row.date is None:
            if date_col is None or not any(i.row == r and i.code == "bad-date" for i in ledger.issues):
                ledger.add(ERROR, "missing-date", "Row has amounts but no date.", row=r, column=date_col)
        else:
            if ledger.fiscal_year and row.date.year != ledger.fiscal_year:
                ledger.add(WARNING, "date-outside-year",
                           f"Date {row.date:%d-%m-%Y} is outside fiscal year {ledger.fiscal_year}.",
                           row=r, column=date_col)
            if prev_date and row.date < prev_date:
                ledger.add(WARNING, "date-order",
                           f"Date {row.date:%d-%m-%Y} is earlier than the row above ({prev_date:%d-%m-%Y}).",
                           row=r, column=date_col)
            prev_date = row.date

        # Voucher (Bilag)
        if not row.voucher:
            ledger.add(WARNING, "missing-voucher", "Missing Bilag (voucher number).", row=r, column=voucher_col)
        else:
            if not row.voucher.isdigit():
                ledger.add(WARNING, "voucher-format",
                           f"Bilag '{row.voucher}' is not a whole number. e-conomic voucher numbers are numeric.",
                           row=r, column=voucher_col)
            if row.date:
                voucher_dates[row.voucher].add(row.date)
            voucher_first_row.setdefault(row.voucher, r)
            if len(voucher_dates[row.voucher]) > 1 and voucher_first_row[row.voucher] != r:
                ledger.add(WARNING, "voucher-reused",
                           f"Bilag {row.voucher} is also used on row {voucher_first_row[row.voucher]} with a "
                           "different date.", row=r, column=voucher_col)

        if not row.text:
            ledger.add(INFO, "missing-text", "Row has no Forklaring (description).", row=r,
                       column=ledger.fixed.get("text"))

        # Amount sanity
        for col in ledger.posting_columns:
            v = row.amounts.get(col.index)
            if v is None or v == 0:
                continue
            if v < 0:
                ledger.add(WARNING, "negative-amount",
                           f"Negative amount {v} in '{col.label}'. Use the opposite Ind/Ud column instead.",
                           row=r, column=col.index)
            if v != v.quantize(Decimal("0.01")):
                ledger.add(WARNING, "decimals", f"Amount {v} in '{col.label}' has more than 2 decimals.",
                           row=r, column=col.index)

        by_cat: dict[str, set[str]] = defaultdict(set)
        for col in ledger.category_columns:
            if row.amounts.get(col.index):
                by_cat[col.category.casefold()].add(col.direction or "")
        for cat, dirs in by_cat.items():
            if len(dirs) > 1:
                ledger.add(INFO, "ind-and-ud", f"Category '{cat}' has both Ind and Ud on the same row.", row=r)

        # Double-entry balance: money in/out of the bank must be fully categorised
        if ledger.bank_columns:
            bank_net = signed(ledger, row, ledger.bank_columns)
            cat_net = signed(ledger, row, ledger.category_columns)
            has_cat = any(row.amounts.get(c.index) for c in ledger.category_columns)
            if bank_net != 0 and not has_cat:
                ledger.add(ERROR, "uncategorised",
                           f"Bank movement {fmt_amount(bank_net)} is not assigned to any category column.", row=r)
            elif abs(bank_net - cat_net) > tol:
                ledger.add(ERROR, "row-unbalanced",
                           f"Row does not balance: Bank net {fmt_amount(bank_net)} but categories net "
                           f"{fmt_amount(cat_net)} (difference {fmt_amount(bank_net - cat_net)}).", row=r)


def _check_duplicates(ledger: Ledger) -> None:
    seen: dict[tuple, int] = {}
    for row in ledger.data_rows:
        if not row.has_amounts() or not row.date:
            continue
        key = (row.date, row.text.casefold(), tuple(sorted((c, v) for c, v in row.amounts.items() if v)))
        if key in seen:
            ledger.add(WARNING, "possible-duplicate",
                       f"Same date, text and amounts as row {seen[key]}. Is this a duplicate?", row=row.number)
        else:
            seen[key] = row.number


# --------------------------------------------------------------------------- currency
def _check_rates(ledger: Ledger, config: Config) -> None:
    col = ledger.rate_column
    if not ledger.is_foreign:
        return
    if col is None:
        ledger.add(INFO, "no-rate-column",
                   f"Holding is in {ledger.holding.currency}, but the sheet has no rate column. e-conomic will "
                   "apply its own exchange rate.")
        return
    rates = []
    for row in ledger.data_rows:
        if not row.has_amounts():
            continue
        if row.rate is None:
            if not any(i.cell == f"{col.letter}{row.number}" for i in ledger.issues):
                ledger.add(WARNING, "missing-rate", f"No {ledger.holding.currency} exchange rate on this row.",
                           row=row.number, column=col.index)
        elif row.rate <= 0:
            ledger.add(ERROR, "bad-rate", f"Exchange rate must be positive (got {row.rate}).",
                       row=row.number, column=col.index)
        else:
            rates.append((row, row.rate))
    if len(rates) >= 3:
        median = statistics.median(r for _, r in rates)
        limit = config.rate_outlier_percent / 100
        for row, rate in rates:
            if abs(rate - median) / median > limit:
                ledger.add(WARNING, "rate-outlier",
                           f"Rate {rate} differs more than {config.rate_outlier_percent}% from the sheet median "
                           f"{median}. Is it a typo, or inverted?", row=row.number, column=col.index)


# --------------------------------------------------------------------------- totals rows
def _check_footer(ledger: Ledger, config: Config) -> None:
    data_rows = [r for r in ledger.data_rows if r.has_amounts()]
    if not data_rows:
        return
    if not ledger.footer_cells:
        ledger.add(INFO, "no-totals", "No totals rows found below the transactions.")
        return
    if ledger.missing_cached_values:
        ledger.add(INFO, "no-cached-totals",
                   "Some total formulas have no saved results (the file was not saved by Excel or Google Sheets). "
                   "Only the formula ranges were checked.")

    last_data = max(r.number for r in data_rows)
    footer_by_col: dict[int, list[int]] = defaultdict(list)
    for fc in ledger.footer_cells:
        footer_by_col[fc.column].append(fc.row)
    posting = {c.index: c for c in ledger.posting_columns}

    for fc in ledger.footer_cells:
        letter = get_column_letter(fc.column)
        if fc.formula is None:
            col = posting.get(fc.column)
            data_sum = sum((r.amounts.get(fc.column, Decimal(0)) for r in ledger.data_rows), Decimal(0))
            with_opening = data_sum + sum((r.amounts.get(fc.column, Decimal(0)) for r in ledger.opening_rows),
                                          Decimal(0))
            if fc.value is not None and min(abs(fc.value - data_sum), abs(fc.value - with_opening)) <= config.tolerance:
                ledger.add(INFO, "hardcoded-total",
                           f"Total {fmt_amount(fc.value)} is typed in by hand. Consider using a SUM formula.",
                           row=fc.row, column=fc.column)
            else:
                ledger.add(WARNING, "hardcoded-total",
                           f"Typed-in value {fmt_amount(fc.value or 0)} in '{col.label if col else letter}' does "
                           f"not match the column sum {fmt_amount(data_sum)}.", row=fc.row, column=fc.column)
            continue

        covered: dict[int, set[int]] = defaultdict(set)
        for c1, r1, c2, r2 in RANGE_RE.findall(fc.formula.upper()):
            ci1, ci2 = sorted((column_index_from_string(c1), column_index_from_string(c2)))
            ri1, ri2 = sorted((int(r1), int(r2)))
            for ci in range(ci1, ci2 + 1):
                covered[ci].update(range(ri1, ri2 + 1))

        for ci, rows in covered.items():
            if min(rows) > last_data:
                continue  # formula only references other totals (e.g. balance = in - out)
            missing = [r.number for r in ledger.data_rows if r.amounts.get(ci) and r.number not in rows]
            if missing:
                shown = ", ".join(map(str, missing[:8])) + (" …" if len(missing) > 8 else "")
                ledger.add(ERROR, "sum-range",
                           f"{fc.formula} leaves out {len(missing)} row(s) with values in column "
                           f"{get_column_letter(ci)}: rows {shown}.", row=fc.row, column=fc.column)
            double = [fr for fr in footer_by_col.get(ci, []) if fr in rows and fr != fc.row]
            if double:
                ledger.add(WARNING, "sum-includes-total",
                           f"{fc.formula} includes other total rows {double} (double counting?).",
                           row=fc.row, column=fc.column)
