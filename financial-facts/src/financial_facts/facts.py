"""Load and cross-check the facts in facts/*.toml.

The facts directory is, in order of priority:
  1. the `directory` argument of load_facts()
  2. the FINANCIAL_FACTS_DIR environment variable
  3. the facts/ folder inside this package
"""

from __future__ import annotations

import os
import re
import tomllib
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from .normalize import norm

PACKAGE_FACTS = Path(__file__).parent / "facts"
ENV_VAR = "FINANCIAL_FACTS_DIR"
RATE_QUOTES = ("base_per_100_units", "base_per_unit", "units_per_base")
WISE_KINDS = ("card", "transfer_in", "transfer_out", "conversion", "fee", "other")


class FactsError(Exception):
    pass


@dataclass(frozen=True)
class CurrencyFact:
    code: str
    name: str = ""
    rate_quote: str = "base_per_100_units"
    rate_column: str | None = None


@dataclass(frozen=True)
class Category:
    name: str
    account: int | None = None
    description: str = ""
    directions: tuple[str, ...] = ("ind", "ud")


@dataclass
class HoldingFact:
    name: str
    sheet: str
    currency: str
    file: str = "*"
    bank_account: int | None = None
    bank_column: str = "Bank"
    rate_column: str | None = None
    rate_quote: str = "base_per_100_units"


@dataclass
class LedgerVocabulary:
    fixed_headers: dict[str, str]  # normalised header -> date/type/text/voucher
    directions: dict[str, str]  # normalised header -> ind/ud
    fiscal_year_labels: set[str]
    opening_re: re.Pattern
    total_re: re.Pattern
    rate_re: re.Pattern
    bank_column: str = "Bank"
    info_columns: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class WiseRule:
    pattern: re.Pattern
    category: str
    direction: str | None = None  # "ind" / "ud"


@dataclass
class WiseFacts:
    fee_category: str = "Gebyrer"
    conversion_category: str = "Mellemregning"
    auto_voucher: bool = True
    highlight_uncategorised: str = "FFF2CC"
    accounts: dict[str, str] = field(default_factory=dict)  # Wise balance ID -> holding name
    balances: dict[str, str] = field(default_factory=dict)  # currency -> holding name (fallback only)
    type_labels: dict[str, str] = field(default_factory=dict)
    rules: list[WiseRule] = field(default_factory=list)


@dataclass
class Facts:
    base_currency: str
    sheet_date_formats: tuple[str, ...]
    sheet_date_number_format: str
    wise_date_formats: tuple[str, ...]
    currencies: dict[str, CurrencyFact]
    ledger: LedgerVocabulary
    categories: dict[str, Category]  # normalised name -> Category
    holdings: list[HoldingFact]
    wise: WiseFacts
    source: Path

    def currency(self, code: str) -> CurrencyFact:
        return self.currencies.get(code.upper(), CurrencyFact(code.upper()))

    def category(self, name: str) -> Category | None:
        return self.categories.get(norm(name))

    def account_for(self, category: str) -> int | None:
        cat = self.category(category)
        return cat.account if cat else None

    def holding(self, name: str) -> HoldingFact | None:
        return next((h for h in self.holdings if norm(h.name) == norm(name)), None)

    def wise_holding(self, account_id: str = "", currency: str = "") -> HoldingFact | None:
        """Holding for a Wise balance: by balance ID; by currency only when the ID is unknown."""
        if account_id:
            name = self.wise.accounts.get(str(account_id))
        else:
            name = self.wise.balances.get(currency.upper())
        return self.holding(name) if name else None


def load_facts(directory: Path | str | None = None) -> Facts:
    path = Path(directory or os.environ.get(ENV_VAR) or PACKAGE_FACTS).expanduser().resolve()
    return _load(path)


@lru_cache(maxsize=8)
def _load(directory: Path) -> Facts:
    if not directory.is_dir():
        raise FactsError(f"Facts directory not found: {directory}")
    data: dict = {}
    files = sorted(directory.glob("*.toml"))
    if not files:
        raise FactsError(f"No *.toml files in {directory}")
    for f in files:
        try:
            with open(f, "rb") as fh:
                part = tomllib.load(fh)
        except tomllib.TOMLDecodeError as exc:
            raise FactsError(f"{f}: {exc}") from None
        for key, value in part.items():
            if key in data:
                raise FactsError(f"'{key}' is defined in more than one facts file (again in {f.name})")
            data[key] = value
    return _build(data, directory)


def _words(labels: list[str]) -> re.Pattern:
    if not labels:
        return re.compile(r"(?!x)x")  # never matches
    return re.compile(r"\b(" + "|".join(re.escape(norm(x)) for x in labels) + r")\b")


def _account(value: object, where: str) -> int | None:
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, int):
        raise FactsError(f"{where}: account must be an integer, got {value!r}")
    return value


def _quote(value: str, where: str) -> str:
    if value not in RATE_QUOTES:
        raise FactsError(f"{where}: rate_quote must be one of {RATE_QUOTES}, got {value!r}")
    return value


def _build(data: dict, directory: Path) -> Facts:
    fm = data.get("formats", {})
    base = str(fm.get("base_currency", "DKK")).upper()

    currencies = {}
    for code, v in data.get("currencies", {}).items():
        code = code.upper()
        currencies[code] = CurrencyFact(code, v.get("name", ""),
                                        _quote(v.get("rate_quote", "base_per_100_units"), f"currencies.{code}"),
                                        v.get("rate_column"))

    lg = data.get("ledger", {})
    cols = lg.get("columns", {})
    defaults = {"date": ["Dato"], "type": ["Type"], "text": ["Forklaring"], "voucher": ["Bilag"]}
    fixed = {norm(label): role for role in defaults for label in cols.get(role, defaults[role])}
    directions = {norm(label): d.lower()
                  for d, labels in lg.get("directions", {"ind": ["Ind"], "ud": ["Ud"]}).items() for label in labels}
    vocab = LedgerVocabulary(
        fixed_headers=fixed,
        directions=directions,
        fiscal_year_labels={norm(x) for x in lg.get("fiscal_year_labels", ["Regnskabsår"])},
        opening_re=_words(lg.get("opening_labels", ["primo"])),
        total_re=_words(lg.get("total_labels", ["i alt", "total", "saldo"])),
        rate_re=_words(lg.get("rate_column_keywords", ["rate", "kurs"])),
        bank_column=lg.get("bank_column", "Bank"),
        info_columns=list(lg.get("info_columns", [])),
    )

    categories = {}
    for name, v in data.get("categories", {}).items():
        categories[norm(name)] = Category(
            name=name,
            account=_account(v.get("account"), f'categories."{name}"'),
            description=v.get("description", ""),
            directions=tuple(d.lower() for d in v.get("directions", ["Ind", "Ud"])),
        )

    holdings = []
    for i, v in enumerate(data.get("holdings", []), start=1):
        where = f"holdings #{i}"
        if "name" not in v or "sheet" not in v:
            raise FactsError(f"{where}: 'name' and 'sheet' are required")
        currency = str(v.get("currency", base)).upper()
        cur = currencies.get(currency, CurrencyFact(currency))
        holdings.append(HoldingFact(
            name=v["name"],
            sheet=v["sheet"],
            currency=currency,
            file=v.get("file", "*"),
            bank_account=_account(v.get("bank_account"), where),
            bank_column=v.get("bank_column", vocab.bank_column),
            rate_column=v.get("rate_column", cur.rate_column),
            rate_quote=_quote(v.get("rate_quote", cur.rate_quote), where),
        ))

    w = data.get("wise", {})
    wise = WiseFacts(
        fee_category=w.get("fee_category", "Gebyrer"),
        conversion_category=w.get("conversion_category", "Mellemregning"),
        auto_voucher=bool(w.get("auto_voucher", True)),
        highlight_uncategorised=w.get("highlight_uncategorised", "FFF2CC"),
        accounts={str(k): v for k, v in w.get("accounts", {}).items()},
        balances={k.upper(): v for k, v in w.get("balances", {}).items()},
        type_labels={k: w.get("type_labels", {}).get(k, "Wise") for k in WISE_KINDS},
    )
    for i, r in enumerate(w.get("rules", []), start=1):
        try:
            pattern = re.compile(r["match"], re.IGNORECASE)
        except (KeyError, re.error) as exc:
            raise FactsError(f"wise.rules #{i}: invalid 'match': {exc}") from None
        direction = (r.get("direction") or "").lower() or None
        wise.rules.append(WiseRule(pattern, r["category"], direction))

    facts = Facts(
        base_currency=base,
        sheet_date_formats=tuple(fm.get("sheet_date_formats", ["%d-%m-%Y"])),
        sheet_date_number_format=fm.get("sheet_date_number_format", "DD-MM-YYYY"),
        wise_date_formats=tuple(fm.get("wise_date_formats", ["%d %B %Y", "%d-%m-%Y"])),
        currencies=currencies,
        ledger=vocab,
        categories=categories,
        holdings=holdings,
        wise=wise,
        source=directory,
    )
    _cross_check(facts)
    return facts


def _cross_check(facts: Facts) -> None:
    """The facts must agree with each other."""
    problems = []
    if categories := facts.categories:
        for label, name in (("wise.fee_category", facts.wise.fee_category),
                            ("wise.conversion_category", facts.wise.conversion_category)):
            if norm(name) not in categories:
                problems.append(f"{label} '{name}' is not a category in accounts.toml")
        for rule in facts.wise.rules:
            if norm(rule.category) not in categories:
                problems.append(f"wise rule '{rule.pattern.pattern}' uses unknown category '{rule.category}'")
    for currency, holding in facts.wise.balances.items():
        h = facts.holding(holding)
        if h is None:
            problems.append(f"wise.balances.{currency} refers to unknown holding '{holding}'")
        elif h.currency != currency:
            problems.append(f"wise.balances.{currency} -> holding '{holding}' has currency {h.currency}")
    for account_id, holding in facts.wise.accounts.items():
        if not account_id.isdigit():
            problems.append(f"wise.accounts: balance ID '{account_id}' should be a number (from the statement file name)")
        if facts.holding(holding) is None:
            problems.append(f"wise.accounts.{account_id} refers to unknown holding '{holding}'")
    names = [norm(h.name) for h in facts.holdings]
    if len(names) != len(set(names)):
        problems.append("holding names must be unique")
    if problems:
        raise FactsError("Inconsistent facts:\n  - " + "\n  - ".join(problems))
