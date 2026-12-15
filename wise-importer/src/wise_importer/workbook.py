"""Insert Wise transactions into a ledger sheet.

The sheet layout is read with economic-import's reader (same header and row detection
as the validator). New rows are inserted directly below the last transaction (above the
totals rows). Because openpyxl does not update formulas when inserting rows, every
formula in the workbook that refers to the sheet is rewritten here:
  * references at or below the insertion point move down
  * ranges that end on the last transaction row (e.g. =SUM(G3:G40)) are extended
    so the totals include the new rows
"""

from __future__ import annotations

import re
from collections import Counter
from copy import copy
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from economic_import.reader import Column, Ledger
from economic_import.validate import signed, summarize
from financial_facts import Facts, rate_in_quote
from financial_facts.normalize import norm
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from .categorize import categorize
from .models import WiseTransaction

WISE_ID_RE = re.compile(r"Wise ID:\s*(\S+)")
REF_RE = re.compile(
    r"(?<![\w.$!])"
    r"(?P<sheet>(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?"
    r"(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)"
    r"(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?"
    r"(?![\w(])"
)


@dataclass
class Added:
    row: int
    tx: WiseTransaction
    category: str | None
    note: str = ""


@dataclass
class UpdateResult:
    sheet: str
    added: list[Added] = field(default_factory=list)
    duplicates: list[tuple[WiseTransaction, str]] = field(default_factory=list)
    skipped: list[tuple[WiseTransaction, str]] = field(default_factory=list)
    inserted_at: int | None = None
    closing_before: Decimal = Decimal(0)
    closing_after: Decimal = Decimal(0)
    statement_closing: Decimal | None = None
    statement_end: date | None = None
    notes: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- formula shifting
def _unquote(sheet: str) -> str:
    sheet = sheet[:-1]  # drop "!"
    if sheet.startswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return sheet


def shift_formula(formula: str, target: str, this_sheet: str | None, insert_at: int, n: int,
                  extend_end: int) -> str:
    def repl(m: re.Match) -> str:
        ref_sheet = _unquote(m["sheet"]) if m["sheet"] else this_sheet
        if ref_sheet is None or ref_sheet.casefold() != target.casefold():
            return m[0]

        def row(raw: str, new: int) -> str:
            return ("$" if raw.startswith("$") else "") + str(new)

        r1 = int(m["r1"].lstrip("$"))
        prefix = m["sheet"] or ""
        if m["c2"] is None:
            return f"{prefix}{m['c1']}{row(m['r1'], r1 + n if r1 >= insert_at else r1)}"
        r2 = int(m["r2"].lstrip("$"))
        lo, hi = min(r1, r2), max(r1, r2)
        if lo >= insert_at:
            lo, hi = lo + n, hi + n
        elif hi >= insert_at or hi == extend_end:
            hi += n
        return f"{prefix}{m['c1']}{row(m['r1'], lo)}:{m['c2']}{row(m['r2'], hi)}"

    parts = formula.split('"')  # don't touch text inside string literals
    for i in range(0, len(parts), 2):
        parts[i] = REF_RE.sub(repl, parts[i])
    return '"'.join(parts)


def insert_rows(wb, sheet: str, insert_at: int, n: int, extend_end: int) -> list[str]:
    """Insert n rows and fix references in the whole workbook. Returns notes."""
    notes = []
    ws = wb[sheet]
    ws.insert_rows(insert_at, n)
    for other in wb.worksheets:
        for row in other.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.value = shift_formula(cell.value, sheet, other.title, insert_at, n, extend_end)
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= insert_at:
            mr.shift(0, n)
    try:
        for dn in wb.defined_names.values():
            if dn.attr_text:
                dn.attr_text = shift_formula(dn.attr_text, sheet, None, insert_at, n, extend_end)
    except AttributeError:  # older openpyxl
        pass
    if ws.conditional_formatting or ws.data_validations.dataValidation:
        notes.append("The sheet has conditional formatting or data validation. Their ranges were not moved, "
                     "so check them in Excel.")
    return notes


# --------------------------------------------------------------------------- update
def update_sheet(wb, ledger: Ledger, transactions: list[WiseTransaction], facts: Facts,
                 statement_closing: Decimal | None = None, statement_end: date | None = None) -> UpdateResult:
    ws = wb[ledger.sheet]
    res = UpdateResult(sheet=ledger.sheet, statement_closing=statement_closing, statement_end=statement_end)
    text_col = ledger.fixed.get("text")
    res.closing_before = summarize(ledger).closing

    # --- what is already in the sheet? ---
    existing_ids: set[str] = set()
    unmatched: Counter = Counter()
    for row in ledger.data_rows:
        comment = ws.cell(row.number, text_col).comment if text_col else None
        ids = WISE_ID_RE.findall(comment.text) if comment else []
        existing_ids.update(ids)
        if not ids and row.date and ledger.bank_columns:
            net = signed(ledger, row, ledger.bank_columns)
            if net:
                unmatched[(row.date, net)] += 1

    seen: set[str] = set()
    new: list[WiseTransaction] = []
    for tx in sorted(transactions, key=lambda t: t.date):
        if tx.id and tx.id in seen:
            continue
        seen.add(tx.id)
        if tx.id and tx.id in existing_ids:
            res.duplicates.append((tx, "Wise ID already in sheet"))
        elif unmatched[(tx.date, tx.amount)] > 0:
            unmatched[(tx.date, tx.amount)] -= 1
            res.duplicates.append((tx, "same date and amount already in sheet"))
        elif ledger.fiscal_year and tx.date.year != ledger.fiscal_year:
            res.skipped.append((tx, f"outside Regnskabsår {ledger.fiscal_year}"))
        elif tx.amount == 0:
            res.skipped.append((tx, "zero amount"))
        else:
            new.append(tx)
    if not new:
        res.closing_after = res.closing_before
        return res

    # --- where to insert ---
    content_rows = [r.number for r in ledger.rows if r.kind in ("data", "opening")]
    last = max(content_rows) if content_rows else ledger.header_row
    insert_at = last + 1
    res.inserted_at = insert_at
    res.notes += insert_rows(wb, ledger.sheet, insert_at, len(new), extend_end=last)

    # --- write rows ---
    cols: dict[tuple[str, str | None], Column] = {(norm(c.category), c.direction): c for c in ledger.posting_columns}
    bank = {c.direction: c for c in ledger.bank_columns}
    fee_col = cols.get((norm(facts.wise.fee_category), "ud"))
    voucher_col, date_col, type_col = ledger.fixed.get("voucher"), ledger.fixed.get("date"), ledger.fixed.get("type")
    numbers = [int(r.voucher) for r in ledger.data_rows if r.voucher.isdigit()]
    next_voucher = max(numbers, default=0) + 1
    template = last if last > ledger.header_row else None
    highlight = PatternFill("solid", fgColor=facts.wise.highlight_uncategorised)

    for i, tx in enumerate(new):
        r = insert_at + i
        if template:
            for c in range(1, ws.max_column + 1):
                src = ws.cell(template, c)
                if src.has_style:
                    ws.cell(r, c)._style = copy(src._style)
        note = ""
        if date_col:
            cell = ws.cell(r, date_col, tx.date)
            if not cell.is_date or cell.number_format == "General":
                cell.number_format = facts.sheet_date_number_format
        if type_col:
            ws.cell(r, type_col, facts.wise.type_labels.get(tx.kind, "Wise"))
        if voucher_col and facts.wise.auto_voucher:
            ws.cell(r, voucher_col, next_voucher)
            next_voucher += 1

        amount = abs(tx.amount)
        bank_col = bank.get(tx.direction)
        if bank_col:
            ws.cell(r, bank_col.index, float(amount))
        else:
            note = f"sheet has no Bank ({tx.direction.capitalize()}) column"

        category = categorize(tx, facts)
        cat_col = cols.get((norm(category), tx.direction)) if category else None
        if category and not cat_col:
            note = f"column '{category} ({tx.direction.capitalize()})' not found"
            category = None
        if cat_col:
            fee = tx.fee if (fee_col and tx.fee and cat_col is not fee_col and tx.fee < amount) else Decimal(0)
            cat_value = amount - fee if tx.direction == "ud" else amount + fee
            ws.cell(r, cat_col.index, float(cat_value))
            if fee:
                ws.cell(r, fee_col.index, float(fee))

        if ledger.rate_column and ledger.is_foreign and tx.fx_from and tx.fx_to:
            amounts = {tx.fx_from[1]: tx.fx_from[0], tx.fx_to[1]: tx.fx_to[0]}
            base, foreign = amounts.get(ledger.base_currency), amounts.get(ledger.holding.currency)
            if base and foreign:
                ws.cell(r, ledger.rate_column.index, float(rate_in_quote(base, foreign, ledger.holding.rate_quote)))

        if text_col:
            text = tx.description + (f" ({tx.reference})" if tx.reference and tx.reference not in tx.description else "")
            cell = ws.cell(r, text_col, text)
            comment = f"Wise ID: {tx.id}"
            if category is None:
                comment += "\nwise-importer: choose a category" + (f" ({note})" if note else "")
                cell.fill = highlight
            cell.comment = Comment(comment, "wise-importer")
        res.added.append(Added(r, tx, category, note))

    res.closing_after = res.closing_before + sum((tx.amount for tx in new), Decimal(0))
    return res
