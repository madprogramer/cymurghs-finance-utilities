from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from economic_import.cli import main
from economic_import.config import ConfigError, load_config
from economic_import.export import build_lines
from economic_import.issues import Severity
from economic_import.normalize import norm, parse_number_text
from economic_import.reader import read_workbook
from economic_import.sample import build_sample
from economic_import.validate import summarize, validate

CONFIG = """
base_currency = "DKK"
ignore_columns = ["TRY"]

[accounts]
"Gebyrer" = 7220
"Mellemregning" = 5900
"AI udgifter" = 3610
"Forening Kontingenter" = 1010
"7466 Udgifter Eventuelle" = 3600
"7466 ROBOT" = 3620
"7466 Ekvipering" = 3630
"7466 Indkvartering" = 3640
"7466 Transport" = 3650
"7466 Udgifter Digitalt" = 3660
"Diverse udgifter" = 3690

[[holdings]]
name = "Bank DKK"
sheet = "Bank DKK"
currency = "DKK"
bank_account = 5820

[[holdings]]
name = "Bank TRY"
sheet = "bank try"
currency = "TRY"
bank_account = 5830
rate_column = "Market Rate TRY/DKK"
rate_quote = "base_per_100_units"
"""


@pytest.fixture
def config_path(tmp_path: Path) -> Path:
    p = tmp_path / "config.toml"
    p.write_text(CONFIG, encoding="utf-8")
    return p


def _ledgers(path: Path, config_path: Path):
    config = load_config(config_path)
    ledgers, skipped = read_workbook(path, config)
    for ledger in ledgers:
        validate(ledger, config)
    return config, {l.sheet: l for l in ledgers}, skipped


def _codes(ledger, severity=None):
    return {i.code for i in ledger.issues if severity is None or i.severity == severity}


def test_normalize_helpers():
    assert norm("  Market Rate TRY/DKK? ") == "market rate try/dkk"
    assert parse_number_text("1.234,50") == Decimal("1234.50")
    assert parse_number_text("1,234.50") == Decimal("1234.50")
    assert parse_number_text("-100 kr") == Decimal("-100")
    assert parse_number_text("(250)") == Decimal("-250")
    assert parse_number_text("abc") is None


def test_header_detection(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=False)
    _, ledgers, skipped = _ledgers(path, config_path)
    assert skipped == ["Noter"]
    dkk = ledgers["Bank DKK"]
    assert dkk.fiscal_year == 2026
    roles = {c.label: c.role for c in dkk.columns}
    assert roles["Bank (Ind)"] == "bank" and roles["Bank (Ud)"] == "bank"
    assert roles["Mellemregning (Ud)"] == "category"  # inherited from the left
    assert roles["Market Rate TRY/DKK?"] == "rate"
    assert roles["TRY"] == "info"
    assert len(dkk.opening_rows) == 1 and len(dkk.footer_rows) == 2


def test_clean_sample_has_no_errors_or_warnings(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=False)
    _, ledgers, _ = _ledgers(path, config_path)
    for ledger in ledgers.values():
        bad = [i for i in ledger.issues if i.severity >= Severity.WARNING]
        assert not bad, bad
    s = summarize(ledgers["Bank DKK"])
    assert s.opening == 10000
    assert s.closing == Decimal("10000") + Decimal("1500") - Decimal("3481.5")


def test_error_sample_is_flagged(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=True)
    _, ledgers, _ = _ledgers(path, config_path)
    dkk, tr = ledgers["Bank DKK"], ledgers["Bank TRY"]
    assert {"row-unbalanced", "sum-range"} <= _codes(dkk, Severity.ERROR)
    assert {"missing-voucher", "number-as-text", "date-order", "date-outside-year"} <= _codes(dkk, Severity.WARNING)
    assert "rate-outlier" in _codes(tr, Severity.WARNING)


def test_export_lines_and_signs(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=False)
    config, ledgers, _ = _ledgers(path, config_path)

    lines = build_lines(ledgers["Bank DKK"], config)
    income = next(l for l in lines if l.text == "Kontingent jan")
    assert (income.account, income.contra, income.amount) == (1010, 5820, Decimal("-1500"))
    fee = next(l for l in lines if l.account == 7220)
    assert fee.amount == Decimal("2.5") and fee.date == date(2026, 1, 9)
    # Bank net effect = -(sum of amounts) = in - out
    assert -sum(l.amount for l in lines) == Decimal("1500") - Decimal("3481.5")

    try_lines = build_lines(ledgers["Bank TRY"], config)
    hotel = next(l for l in try_lines if l.text == "Hotel Istanbul")
    assert hotel.currency == "TRY" and hotel.rate == Decimal("0.19")
    assert hotel.amount_base == Decimal("798.00")


def test_cli_export(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=False)
    out = tmp_path / "out"
    assert main(["export", str(path), "-c", str(config_path), "-o", str(out)]) == 0
    csv_text = (out / "s__Bank-TRY.csv").read_text(encoding="utf-8-sig")
    assert csv_text.splitlines()[0].startswith("Dato;Bilagsnr.;Tekst;Konto;Modkonto;Beløb;Valuta;Kurs")
    assert "20-02-2026;102;Hotel Istanbul;3640;5830;4200,00;TRY;19,00;798,00" in csv_text


def test_cli_export_blocked_on_errors(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=True)
    out = tmp_path / "out"
    assert main(["export", str(path), "-c", str(config_path), "-o", str(out)]) == 1
    assert not out.exists()
    assert main(["validate", str(path), "-c", str(config_path), "--report", str(tmp_path / "r.csv")]) == 1
    assert "row-unbalanced" in (tmp_path / "r.csv").read_text(encoding="utf-8-sig")


def test_unmapped_category_is_error(tmp_path, config_path):
    path = build_sample(tmp_path / "s.xlsx", errors=False)
    config_path.write_text(CONFIG.replace('"7466 ROBOT" = 3620\n', ""), encoding="utf-8")
    _, ledgers, _ = _ledgers(path, config_path)
    assert "unmapped-category" in _codes(ledgers["Bank DKK"], Severity.ERROR)


def test_bad_config(tmp_path):
    p = tmp_path / "c.toml"
    p.write_text('[accounts]\n"Gebyrer" = "abc"\n', encoding="utf-8")
    with pytest.raises(ConfigError):
        load_config(p)
