from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from pathlib import Path

from financial_facts.normalize import parse_number_text


@dataclass
class WiseTransaction:
    id: str  # e.g. CARD-123456789, TRANSFER-987654321
    date: date
    description: str
    amount: Decimal  # signed, in statement currency, INCLUDING fees
    currency: str
    balance: Decimal | None = None  # running balance after this transaction
    fee: Decimal = Decimal(0)  # part of `amount` that is a Wise fee
    kind: str = "other"  # card / transfer_in / transfer_out / conversion / fee / other
    merchant: str = ""
    counterparty: str = ""
    reference: str = ""
    fx_from: tuple[Decimal, str] | None = None  # conversion: (amount, currency) sold
    fx_to: tuple[Decimal, str] | None = None  # conversion: (amount, currency) bought
    source: str = ""  # file + line/row, for tracing

    @property
    def direction(self) -> str:
        return "ind" if self.amount > 0 else "ud"

    @property
    def search_text(self) -> str:
        return " ".join(x for x in (self.description, self.merchant, self.counterparty, self.reference) if x)


@dataclass
class Statement:
    currency: str
    account_id: str = ""  # Wise balance ID (from the file name)
    transactions: list[WiseTransaction] = field(default_factory=list)
    period_start: date | None = None
    period_end: date | None = None
    opening_balance: Decimal | None = None
    closing_balance: Decimal | None = None
    source: str = ""
    problems: list[str] = field(default_factory=list)
    empty: bool = False  # valid statement without transactions in the period


# Wise file names: statement_157561168_DKK_2026-04-11_2026-12-15.xlsx  (balance ID, currency, period)
FILENAME_RE = re.compile(r"statement_(?P<id>\d+)_(?P<cur>[A-Z]{3})_(?P<start>\d{4}-\d{2}-\d{2})_(?P<end>\d{4}-\d{2}-\d{2})")


def apply_filename(st: Statement, path: Path) -> Statement:
    """Take the balance ID from Wise's file name; currency/period too when the content doesn't tell."""
    if m := FILENAME_RE.search(path.stem):
        st.account_id = m["id"]
        if st.currency and st.currency != m["cur"]:
            st.problems.append(f"File name says {m['cur']} but the statement contains {st.currency}.")
        st.currency = st.currency or m["cur"]
        st.period_start = st.period_start or date.fromisoformat(m["start"])
        st.period_end = st.period_end or date.fromisoformat(m["end"])
    return st


_DESCRIPTIONS = [
    (re.compile(r"^card transaction of .*? issued by (?P<merchant>.+)$", re.I), "card"),
    (re.compile(r"^(?:wise )?(?:charges?|fees?)\b|^fee for\b", re.I), "fee"),
    (re.compile(r"^(?:converted|balance conversion|exchanged?)\b", re.I), "conversion"),
    (re.compile(r"^(?:sent money to|to|paid to) (?P<cp>.+?)(?: with reference (?P<ref>.+))?$", re.I), "transfer_out"),
    (re.compile(r"^(?:received money from|from|topped up by|money added from) (?P<cp>.+?)"
                r"(?: with reference (?P<ref>.+))?$", re.I), "transfer_in"),
    (re.compile(r"^(?:added money|top ?up)\b", re.I), "transfer_in"),
]
_CONVERSION = re.compile(r"(?P<a>[\d.,]+)\s*(?P<ac>[A-Z]{3})\s+(?:to|for|into)\s+(?P<b>[\d.,]+)\s*(?P<bc>[A-Z]{3})")


def classify(tx: WiseTransaction) -> None:
    """Fill kind/merchant/counterparty/reference/fx from the description (unless already set)."""
    for pattern, kind in _DESCRIPTIONS:
        m = pattern.search(tx.description)
        if not m:
            continue
        if tx.kind == "other":
            tx.kind = kind
        groups = m.groupdict()
        tx.merchant = tx.merchant or (groups.get("merchant") or "").strip()
        tx.counterparty = tx.counterparty or (groups.get("cp") or "").strip()
        tx.reference = tx.reference or (groups.get("ref") or "").strip()
        break
    if tx.kind == "conversion" and tx.fx_from is None:
        m = _CONVERSION.search(tx.description)
        if m:
            a, b = parse_number_text(m["a"]), parse_number_text(m["b"])
            if a is not None and b is not None:
                tx.fx_from, tx.fx_to = (a, m["ac"]), (b, m["bc"])
    if tx.kind == "transfer_in" and tx.amount < 0:
        tx.kind = "transfer_out"
    elif tx.kind == "transfer_out" and tx.amount > 0:
        tx.kind = "transfer_in"


def check_running_balance(statement: Statement) -> None:
    """Sort chronologically and verify amount signs against the running balance."""
    txs = statement.transactions
    if not txs:
        return
    # Wise lists the newest first: reverse document order if dates are descending
    if txs[0].date > txs[-1].date:
        txs.reverse()
    txs.sort(key=lambda t: t.date)  # stable: keeps document order within a day
    prev = statement.opening_balance
    for tx in txs:
        if tx.balance is None:
            prev = None
            continue
        if prev is not None and prev + tx.amount != tx.balance:
            if prev - tx.amount == tx.balance:
                tx.amount = -tx.amount  # sign was not printed; the balance tells the truth
            else:
                statement.problems.append(
                    f"{tx.id} {tx.date:%d-%m-%Y}: balance {prev} {tx.amount:+} != {tx.balance} "
                    "(missing transaction or parsing problem?)")
        prev = tx.balance
    if statement.opening_balance is None and txs[0].balance is not None:
        statement.opening_balance = txs[0].balance - txs[0].amount
    if statement.closing_balance is None and txs[-1].balance is not None:
        statement.closing_balance = txs[-1].balance
    elif statement.closing_balance is not None and txs[-1].balance is not None \
            and statement.closing_balance != txs[-1].balance:
        statement.problems.append(
            f"Closing balance {statement.closing_balance} != last running balance {txs[-1].balance}")
