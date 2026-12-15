"""Parse Wise tabular statements: CSV and Excel (XLSX).

Both formats are more reliable than PDF. Columns are matched by name, so their order and
any extra columns don't matter. Known columns (Wise may add more):
  TransferWise ID, Date, Amount, Currency, Description, Payment Reference, Running Balance,
  Exchange From, Exchange To, Exchange Rate, Payer Name, Payee Name, Merchant, Total fees,
  Exchange To Amount
"""

from __future__ import annotations

import csv
import re
from collections.abc import Iterable
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from financial_facts.normalize import cell_text, is_blank, norm, number_to_decimal, parse_date_text, parse_number_text

from .models import Statement, WiseTransaction, check_running_balance, classify

ALIASES = {
    "id": ["transferwise id", "wise id", "id", "transaction id"],
    "date": ["date", "date time", "created on", "completed on"],
    "amount": ["amount"],
    "currency": ["currency"],
    "description": ["description"],
    "reference": ["payment reference", "reference"],
    "balance": ["running balance", "balance"],
    "exchange_from": ["exchange from"],
    "exchange_to": ["exchange to"],
    "exchange_rate": ["exchange rate"],
    "exchange_to_amount": ["exchange to amount"],
    "payer": ["payer name"],
    "payee": ["payee name"],
    "merchant": ["merchant"],
    "fees": ["total fees"],
    "tx_type": ["transaction type"],  # DEBIT / CREDIT
    "details_type": ["transaction details type"],  # e.g. CARD, TRANSFER, CONVERSION
}
DETAILS_KINDS = (("CONVERSION", "conversion"), ("EXCHANGE", "conversion"), ("FEE", "fee"), ("CARD", "card"))
REQUIRED = ("id", "date", "amount")
DATE_FORMATS = ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y")
# Wise file names: statement_157561168_DKK_2026-04-11_2026-12-15.xlsx
FILENAME_RE = re.compile(r"_([A-Z]{3})_(\d{4}-\d{2}-\d{2})_(\d{4}-\d{2}-\d{2})")


def _from_filename(st: Statement, path: Path) -> Statement:
    """Fill currency/period from Wise's file name when the content doesn't tell."""
    if m := FILENAME_RE.search(path.stem):
        st.currency = st.currency or m[1]
        st.period_start = st.period_start or date.fromisoformat(m[2])
        st.period_end = st.period_end or date.fromisoformat(m[3])
    return st


def parse_csv(path: Path, date_formats: tuple[str, ...] = DATE_FORMATS) -> Statement:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        sample = fh.read(4096)
        fh.seek(0)
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        rows = list(csv.reader(fh, dialect=dialect))
    if not rows:
        return Statement(currency="", source=path.name, problems=["Empty CSV file."])
    return _from_filename(
        parse_table(rows[0], ((i, r) for i, r in enumerate(rows[1:], start=2)), path.name, date_formats), path)


def parse_xlsx(path: Path, date_formats: tuple[str, ...] = DATE_FORMATS) -> Statement:
    """Wise Excel statement: the first sheet with an ID/Date/Amount header row (in the first 20 rows)."""
    import warnings

    from openpyxl import load_workbook

    with warnings.catch_warnings():  # Wise files have no default style; harmless
        warnings.filterwarnings("ignore", message="Workbook contains no default style")
        wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            ws.reset_dimensions()  # Wise writes a wrong size (A1) into the file; read the real rows
            rows = list(ws.iter_rows(values_only=True))
            for h, header in enumerate(rows[:20]):
                names = {norm(v) for v in header if not is_blank(v)}
                if all(any(a in names for a in ALIASES[k]) for k in REQUIRED):
                    data = ((h + 1 + i, r) for i, r in enumerate(rows[h + 1:], start=1))
                    return _from_filename(parse_table(list(header), data, path.name, date_formats), path)
    finally:
        wb.close()
    return Statement(currency="", source=path.name,
                     problems=["No sheet with a Wise header row (TransferWise ID, Date, Amount) found."])


def _dec(value: object) -> Decimal | None:
    if is_blank(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return number_to_decimal(value)
    return parse_number_text(str(value))


def _date(value: object, formats: tuple[str, ...]) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = cell_text(value)
    return parse_date_text(text[:10], formats) if text else None


def parse_table(header: list, rows: Iterable[tuple[int, list | tuple]], source: str,
                date_formats: tuple[str, ...] = DATE_FORMATS) -> Statement:
    """Shared parser for CSV and Excel rows. Cell values may be text, numbers or dates."""
    index = {norm(h): i for i, h in enumerate(header) if not is_blank(h)}
    col = {key: next((index[a] for a in names if a in index), None) for key, names in ALIASES.items()}
    st = Statement(currency="", source=source)
    missing = [ALIASES[k][0] for k in REQUIRED if col[k] is None]
    if missing:
        found = ", ".join(cell_text(h) for h in header if not is_blank(h))
        st.problems.append(f"No {', '.join(repr(m) for m in missing)} column; found: {found}")
        return st

    for line_no, row in rows:
        def raw(key):
            i = col[key]
            return row[i] if i is not None and i < len(row) else None

        def text(key) -> str:
            return cell_text(raw(key))

        if all(is_blank(v) for v in row):
            continue
        d = _date(raw("date"), date_formats)
        amount = _dec(raw("amount"))
        if d is None or amount is None:
            st.problems.append(f"{source}:{line_no}: unreadable date/amount ({raw('date')!r}, {raw('amount')!r}); "
                               "skipped.")
            continue
        currency = text("currency").upper()
        st.currency = st.currency or currency
        if currency and currency != st.currency:
            st.problems.append(f"{source}:{line_no}: mixed currencies ({currency} vs {st.currency}).")
        tx_type = text("tx_type").upper()
        if (tx_type == "DEBIT" and amount > 0) or (tx_type == "CREDIT" and amount < 0):
            amount = -amount
        fee = abs(_dec(raw("fees")) or Decimal(0))
        tx = WiseTransaction(
            id=text("id"), date=d, description=text("description"), amount=amount, currency=currency,
            balance=_dec(raw("balance")), fee=fee, merchant=text("merchant"), reference=text("reference"),
            counterparty=text("payee") if amount < 0 else text("payer"), source=f"{source}:{line_no}",
        )
        details = text("details_type").upper()
        tx.kind = next((kind for key, kind in DETAILS_KINDS if key in details), tx.kind)
        ex_from, ex_to = text("exchange_from").upper(), text("exchange_to").upper()
        to_amount, rate = _dec(raw("exchange_to_amount")), _dec(raw("exchange_rate"))
        if ex_from and ex_to and ex_from != ex_to:
            tx.kind = "conversion"
            if currency == ex_from and to_amount:
                tx.fx_from, tx.fx_to = (abs(amount) - fee, ex_from), (abs(to_amount), ex_to)
            elif currency == ex_to and rate:
                tx.fx_from = ((abs(amount) / rate).quantize(Decimal("0.01")), ex_from)
                tx.fx_to = (abs(amount), ex_to)
        classify(tx)
        st.transactions.append(tx)
    if not st.transactions and not st.problems:
        st.empty = True
    check_running_balance(st)
    return st
