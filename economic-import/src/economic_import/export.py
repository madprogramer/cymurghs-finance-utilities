"""Convert a validated Ledger into e-conomic daybook (kassekladde) lines and write CSV.

Posting convention (e-conomic daybook): a positive amount DEBITS 'Konto' and CREDITS 'Modkonto'.

  * Category "Ud" (expense, money out)  ->  Konto = category account, amount = +value, Modkonto = bank
  * Category "Ind" (income, money in)   ->  Konto = category account, amount = -value, Modkonto = bank

Each spreadsheet row becomes one line per non-empty category cell. The bank side is
the Modkonto of those lines, so the bank account receives the row's net movement.
Rows without a bank movement (pure reclassifications) are exported without a Modkonto.
Their lines net to zero within the voucher.
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from .config import Config, ExportSettings
from .issues import Severity
from .reader import Ledger

CENT = Decimal("0.01")


@dataclass
class JournalLine:
    date: date
    voucher: str
    text: str
    account: int
    contra: int | None
    amount: Decimal  # in holding currency, + = debit Konto
    currency: str
    rate: Decimal | None  # base currency per 1 unit (None for base currency)
    amount_base: Decimal
    source_row: int


def build_lines(ledger: Ledger, config: Config) -> list[JournalLine]:
    """Build journal lines. Rows that cannot be posted get an ERROR on the ledger and are skipped."""
    holding = ledger.holding
    lines: list[JournalLine] = []
    for row in ledger.data_rows:
        if not row.has_amounts():
            continue
        if row.date is None:
            continue  # already reported by the validator
        has_bank = any(row.amounts.get(c.index) for c in ledger.bank_columns)
        rate = _base_per_unit(ledger, row.rate)
        if ledger.is_foreign and row.rate is not None and rate is None:
            continue
        text = row.text or row.type
        for col in ledger.category_columns:
            value = row.amounts.get(col.index)
            if not value:
                continue
            account = config.account_for(holding, col.category)
            if account is None:
                ledger.add(Severity.ERROR, "export-skipped",
                           f"Skipped '{col.label}' {value}: no account mapped.", row=row.number, column=col.index)
                continue
            amount = value if col.direction == "ud" else -value
            amount_base = (amount * rate).quantize(CENT, ROUND_HALF_UP) if rate else amount
            lines.append(JournalLine(
                date=row.date,
                voucher=row.voucher,
                text=text,
                account=account,
                contra=holding.bank_account if has_bank else None,
                amount=amount,
                currency=holding.currency,
                rate=rate,
                amount_base=amount_base,
                source_row=row.number,
            ))
    return lines


def _base_per_unit(ledger: Ledger, rate: Decimal | None) -> Decimal | None:
    if not ledger.is_foreign or rate is None or rate <= 0:
        return None
    quote = ledger.holding.rate_quote
    if quote == "base_per_100_units":  # e.g. 14.02 = 14.02 DKK per 100 TRY
        return rate / 100
    return rate if quote == "base_per_unit" else Decimal(1) / rate


def _num(value: Decimal, settings: ExportSettings, places: str = "0.01") -> str:
    text = str(value.quantize(Decimal(places), ROUND_HALF_UP))
    if "." in text and len(text.split(".")[1]) > 2:  # rates: drop insignificant zeros, keep >= 2 decimals
        whole, frac = text.split(".")
        text = f"{whole}.{frac.rstrip('0').ljust(2, '0')}"
    return text.replace(".", settings.decimal_separator)


def write_csv(lines: list[JournalLine], path: Path, config: Config) -> None:
    s = config.export
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding=s.encoding) as fh:
        w = csv.writer(fh, delimiter=s.delimiter)
        w.writerow(["Dato", "Bilagsnr.", "Tekst", "Konto", "Modkonto", "Beløb", "Valuta", "Kurs",
                    f"Beløb {config.base_currency}", "Kilde række"])
        for ln in lines:
            kurs = ""
            if ln.rate is not None:
                kurs = _num(ln.rate * 100 if s.rate_per_100 else ln.rate, s, "0.000001")
            w.writerow([
                ln.date.strftime(s.date_format),
                ln.voucher,
                ln.text,
                ln.account,
                ln.contra if ln.contra is not None else "",
                _num(ln.amount, s),
                ln.currency,
                kurs,
                _num(ln.amount_base, s),
                ln.source_row,
            ])


def output_name(ledger: Ledger) -> str:
    def slug(text: str) -> str:
        return re.sub(r"[^A-Za-z0-9æøåÆØÅ]+", "-", text).strip("-") or "sheet"
    return f"{slug(ledger.file.stem)}__{slug(ledger.sheet)}.csv"
