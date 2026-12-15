"""Exchange-rate conventions (see formats.toml)."""

from __future__ import annotations

from decimal import Decimal


def base_per_unit(rate: Decimal, quote: str) -> Decimal:
    """Convert a rate as written in a sheet to 'base currency per 1 unit'."""
    if quote == "base_per_100_units":  # 14.02 = 100 TRY -> 14.02 DKK
        return rate / 100
    if quote == "base_per_unit":
        return rate
    if quote == "units_per_base":
        return Decimal(1) / rate
    raise ValueError(f"Unknown rate quote {quote!r}")


def rate_in_quote(base_amount: Decimal, foreign_amount: Decimal, quote: str) -> Decimal:
    """Rate to write in a sheet, given the same value in base and in foreign currency."""
    per_unit = abs(base_amount) / abs(foreign_amount)
    if quote == "base_per_100_units":
        return (per_unit * 100).quantize(Decimal("0.0001"))
    if quote == "base_per_unit":
        return per_unit.quantize(Decimal("0.000001"))
    if quote == "units_per_base":
        return (Decimal(1) / per_unit).quantize(Decimal("0.0001"))
    raise ValueError(f"Unknown rate quote {quote!r}")
