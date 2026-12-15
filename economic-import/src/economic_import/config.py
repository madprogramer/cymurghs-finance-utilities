"""Configuration: account mapping, holdings (sheet -> bank account/currency) and export format."""

from __future__ import annotations

import fnmatch
import tomllib
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from .normalize import norm

RATE_QUOTES = ("base_per_100_units", "base_per_unit", "units_per_base")


class ConfigError(Exception):
    pass


@dataclass
class ExportSettings:
    delimiter: str = ";"
    decimal_separator: str = ","
    date_format: str = "%d-%m-%Y"
    encoding: str = "utf-8-sig"  # BOM so Excel opens Danish characters correctly
    rate_per_100: bool = True  # Danish convention: exchange rate expressed per 100 units


@dataclass
class Holding:
    """One ledger sheet = one holding (a bank account / currency balance)."""

    sheet: str = "*"
    file: str = "*"
    name: str = ""
    currency: str = "DKK"
    bank_column: str = "Bank"
    bank_account: int | None = None
    rate_column: str | None = None
    rate_quote: str = "base_per_100_units"
    accounts: dict[str, int] = field(default_factory=dict)  # normalised category -> account
    ignore_columns: list[str] = field(default_factory=list)

    def matches(self, file_name: str, sheet_name: str) -> bool:
        return fnmatch.fnmatch(file_name.casefold(), self.file.casefold()) and fnmatch.fnmatch(
            sheet_name.casefold(), self.sheet.casefold()
        )


@dataclass
class Config:
    base_currency: str = "DKK"
    tolerance: Decimal = Decimal("0.01")
    rate_outlier_percent: Decimal = Decimal("20")
    header_search_rows: int = 15
    accounts: dict[str, int] = field(default_factory=dict)  # normalised category -> account
    ignore_columns: list[str] = field(default_factory=list)
    holdings: list[Holding] = field(default_factory=list)
    export: ExportSettings = field(default_factory=ExportSettings)
    source: Path | None = None

    def holding_for(self, file_name: str, sheet_name: str) -> Holding | None:
        for holding in self.holdings:
            if holding.matches(file_name, sheet_name):
                return holding
        return None

    def default_holding(self, sheet_name: str) -> Holding:
        return Holding(sheet=sheet_name, name=sheet_name, currency=self.base_currency)

    def account_for(self, holding: Holding, category: str) -> int | None:
        key = norm(category)
        if key in holding.accounts:
            return holding.accounts[key]
        return self.accounts.get(key)


def _accounts(raw: object, where: str) -> dict[str, int]:
    if not isinstance(raw, dict):
        raise ConfigError(f"{where} must be a table of 'Column header' = account number")
    result: dict[str, int] = {}
    for key, value in raw.items():
        if isinstance(value, bool) or not isinstance(value, int):
            raise ConfigError(f"{where}: account for '{key}' must be an integer, got {value!r}")
        result[norm(key)] = value
    return result


def _str_list(raw: object, where: str) -> list[str]:
    if not isinstance(raw, list) or not all(isinstance(x, str) for x in raw):
        raise ConfigError(f"{where} must be a list of strings")
    return list(raw)


def load_config(path: Path | None) -> Config:
    if path is None:
        return Config()
    try:
        with open(path, "rb") as fh:
            data = tomllib.load(fh)
    except FileNotFoundError:
        raise ConfigError(f"Config file not found: {path}") from None
    except tomllib.TOMLDecodeError as exc:
        raise ConfigError(f"Invalid TOML in {path}: {exc}") from None

    cfg = Config(source=path)
    cfg.base_currency = str(data.get("base_currency", cfg.base_currency)).upper()
    if "tolerance" in data:
        cfg.tolerance = Decimal(str(data["tolerance"]))
    if "rate_outlier_percent" in data:
        cfg.rate_outlier_percent = Decimal(str(data["rate_outlier_percent"]))
    cfg.header_search_rows = int(data.get("header_search_rows", cfg.header_search_rows))
    cfg.accounts = _accounts(data.get("accounts", {}), "[accounts]")
    cfg.ignore_columns = _str_list(data.get("ignore_columns", []), "ignore_columns")

    exp = data.get("export", {})
    cfg.export = ExportSettings(
        delimiter=exp.get("delimiter", ";"),
        decimal_separator=exp.get("decimal_separator", ","),
        date_format=exp.get("date_format", "%d-%m-%Y"),
        encoding=exp.get("encoding", "utf-8-sig"),
        rate_per_100=bool(exp.get("rate_per_100", True)),
    )

    for i, raw in enumerate(data.get("holdings", []), start=1):
        where = f"[[holdings]] #{i}"
        if "sheet" not in raw:
            raise ConfigError(f"{where}: 'sheet' is required (sheet name or pattern like 'Bank*')")
        quote = raw.get("rate_quote", "base_per_100_units")
        if quote not in RATE_QUOTES:
            raise ConfigError(f"{where}: rate_quote must be one of {RATE_QUOTES}")
        account = raw.get("bank_account")
        if account is not None and (isinstance(account, bool) or not isinstance(account, int)):
            raise ConfigError(f"{where}: bank_account must be an integer")
        cfg.holdings.append(
            Holding(
                sheet=raw["sheet"],
                file=raw.get("file", "*"),
                name=raw.get("name", raw["sheet"]),
                currency=str(raw.get("currency", cfg.base_currency)).upper(),
                bank_column=raw.get("bank_column", "Bank"),
                bank_account=account,
                rate_column=raw.get("rate_column"),
                rate_quote=quote,
                accounts=_accounts(raw.get("accounts", {}), f"{where}.accounts"),
                ignore_columns=_str_list(raw.get("ignore_columns", []), f"{where}.ignore_columns"),
            )
        )
    return cfg
