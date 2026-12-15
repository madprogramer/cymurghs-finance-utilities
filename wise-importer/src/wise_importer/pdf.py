"""Parse Wise balance-statement PDFs.

Text is extracted with pdfplumber and parsed line by line. A Wise statement lists each
transaction as a block like:

    Card transaction of 162.50 DKK issued by Openai *chatgpt Subscr   -162.50   8,021.37
    15 January 2026 Card ending in 1234 Transaction: CARD-1234567890

The line with "Transaction: <ID>" closes a block. The date is on that line (or nearby),
and the description, amount and running balance are on the line(s) before it. The
amount signs are then verified against the running balance (see models.check_running_balance).

Wise changes the layout from time to time. If parsing fails, run `wise-importer dump file.pdf`
to see the raw text and adjust the patterns below, or use the CSV export instead.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from financial_facts.normalize import parse_number_text

from .models import Statement, WiseTransaction, apply_filename, check_running_balance, classify

ID_RE = re.compile(r"Transaction(?: ID)?:\s*([A-Z][A-Z_]*-[\w-]+)")
DATE_RE = re.compile(r"\b(\d{1,2} (?:January|February|March|April|May|June|July|August|September|October|"
                     r"November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec) \d{4})\b")
AMOUNTS_RE = re.compile(r"^(?P<desc>.*?)\s*(?P<amount>[-+−]?\s?\d[\d,]*\.\d{2})\s+(?P<balance>[-−]?\d[\d,]*\.\d{2})$")
CURRENCY_RE = re.compile(r"\b([A-Z]{3}) (?:statement|balance statement)\b", re.I)
PERIOD_RE = re.compile(r"(\d{1,2} [A-Za-z]+ \d{4}).{0,40}?(?:-|–|to)\s*(\d{1,2} [A-Za-z]+ \d{4})")
FEE_RE = re.compile(r"\bfees?:?\s*([\d,]+\.\d{2})", re.I)
REFERENCE_RE = re.compile(r"\bReference:\s*(.+)$", re.I)
OPENING_RE = re.compile(r"\b(?:opening|starting) balance\b.*?(-?[\d,]+\.\d{2})", re.I)
CLOSING_RE = re.compile(r"\b(?:closing|ending) balance\b.*?(-?[\d,]+\.\d{2})", re.I)
NOISE_RE = re.compile(r"^(Description|Incoming|Outgoing|Amount|Balance|Page \d+|wise\.com|Wise Payments|"
                      r"Need help\?|Ref:|Account holder)\b", re.I)

DATE_FORMATS = ("%d %B %Y", "%d %b %Y")


def extract_lines(path: Path) -> list[str]:
    import pdfplumber  # imported lazily so CSV-only use doesn't need it

    lines: list[str] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            lines.extend(line.strip() for line in text.splitlines() if line.strip())
    return lines


def parse_pdf(path: Path, date_formats: tuple[str, ...] = DATE_FORMATS) -> Statement:
    return apply_filename(parse_lines(extract_lines(path), source=path.name, date_formats=date_formats), path)


def _date(text: str, formats: tuple[str, ...]) -> date | None:
    for fmt in formats:
        try:
            return datetime.strptime(text.replace("Sept", "Sep"), fmt).date()
        except ValueError:
            continue
    return None


def _num(text: str) -> Decimal | None:
    return parse_number_text(text.replace("−", "-").replace(" ", ""))


def parse_lines(lines: list[str], source: str = "", date_formats: tuple[str, ...] = DATE_FORMATS) -> Statement:
    currency = ""
    for line in lines[:40]:
        if m := CURRENCY_RE.search(line):
            currency = m.group(1).upper()
            break
    st = Statement(currency=currency, source=source)
    for line in lines[:40]:
        if m := PERIOD_RE.search(line):
            st.period_start, st.period_end = _date(m[1], date_formats), _date(m[2], date_formats)
            break
    for line in lines:
        if st.opening_balance is None and (m := OPENING_RE.search(line)):
            st.opening_balance = _num(m[1])
        if st.closing_balance is None and (m := CLOSING_RE.search(line)):
            st.closing_balance = _num(m[1])
    if not currency:
        st.problems.append("Statement currency not found (expected e.g. 'TRY statement' at the top).")

    block: list[tuple[int, str]] = []
    for no, line in enumerate(lines, start=1):
        id_match = ID_RE.search(line)
        if not id_match:
            if not NOISE_RE.search(line):
                block.append((no, line))
            continue
        tx = _block_to_tx(block + [(no, line)], id_match[1], currency, source, date_formats, st)
        if tx:
            st.transactions.append(tx)
        block = []

    if not st.transactions:
        st.problems.append("No transactions found: no 'Transaction: <ID>' markers in the text. "
                           "Run `wise-importer dump` to inspect the layout, or use the CSV export.")
    check_running_balance(st)
    return st


def _block_to_tx(block: list[tuple[int, str]], tx_id: str, currency: str, source: str,
                 date_formats: tuple[str, ...], st: Statement) -> WiseTransaction | None:
    no = block[-1][0]
    # The amounts line is the LAST line in the block (before the ID line) that ends with two amounts
    amount_idx = next((i for i in range(len(block) - 1, -1, -1) if AMOUNTS_RE.match(block[i][1])), None)
    tx_date = None
    for _, line in reversed(block):
        if m := DATE_RE.search(line):
            tx_date = _date(m[1], date_formats)
            break
    if amount_idx is None or tx_date is None:
        st.problems.append(f"{source} line {no}: could not read {'amount' if amount_idx is None else 'date'} "
                           f"for {tx_id}; skipped.")
        return None

    m = AMOUNTS_RE.match(block[amount_idx][1])
    desc_parts = [m["desc"]] + [line for _, line in block[amount_idx + 1:-1] if not DATE_RE.match(line)]
    description = re.sub(r"\s+", " ", " ".join(p for p in desc_parts if p)).strip()
    amount, balance = _num(m["amount"]), _num(m["balance"])
    if amount is None or balance is None:
        st.problems.append(f"{source} line {no}: unreadable amounts in {block[amount_idx][1]!r}")
        return None

    details = " ".join(line for _, line in block[amount_idx:])
    tx = WiseTransaction(id=tx_id, date=tx_date, description=description, amount=amount, currency=currency,
                         balance=balance, source=f"{source}:{no}")
    if fm := FEE_RE.search(details):
        tx.fee = _num(fm[1]) or Decimal(0)
    if rm := REFERENCE_RE.search(block[-1][1]):
        tx.reference = rm[1].strip()
    classify(tx)
    if amount > 0 and "-" not in m["amount"] and "−" not in m["amount"] and tx.kind in ("card", "transfer_out", "fee"):
        tx.amount = -amount  # unsigned "Outgoing" column; verified against balance later
    return tx
