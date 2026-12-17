import shutil
from decimal import Decimal

import pytest

from financial_facts import PACKAGE_FACTS, FactsError, base_per_unit, load_facts, rate_in_quote


def test_package_facts_load_and_agree():
    facts = load_facts(PACKAGE_FACTS)
    assert facts.base_currency == "DKK"
    assert facts.category(" gebyrer ") is not None
    assert facts.currency("TRY").rate_quote == "base_per_100_units"
    assert facts.ledger.fixed_headers["billag"] == "voucher"


def test_inconsistent_facts_are_rejected(tmp_path):
    d = tmp_path / "facts"
    shutil.copytree(PACKAGE_FACTS, d)
    wise = d / "wise.toml"
    wise.write_text(wise.read_text(encoding="utf-8").replace('category = "AI udgifter"', 'category = "Nope"'),
                    encoding="utf-8")
    with pytest.raises(FactsError, match="unknown category 'Nope'"):
        load_facts(d)


def test_rates():
    assert base_per_unit(Decimal("14.02"), "base_per_100_units") == Decimal("0.1402")
    assert rate_in_quote(Decimal("2000"), Decimal("10500"), "base_per_100_units") == Decimal("19.0476")


def test_wise_accounts_by_balance_id(tmp_path):
    d = tmp_path / "facts"
    shutil.copytree(PACKAGE_FACTS, d)
    wise = d / "wise.toml"
    wise.write_text(wise.read_text(encoding="utf-8").replace("[wise.balances]\n", '[wise.balances]\nTRY = "CYMURGHS-TRY"\n'),
                    encoding="utf-8")
    facts = load_facts(d)
    assert facts.wise_holding("155658818", "TRY").name == "FRC7466-TRY"
    assert facts.wise_holding("999", "TRY") is None  # an unknown ID never falls back to the currency
    assert facts.wise_holding("", "TRY").name == "CYMURGHS-TRY"  # no ID at all: currency fallback
