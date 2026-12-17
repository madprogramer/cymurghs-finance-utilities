import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from economic_import.sample import build_sample
from financial_facts import PACKAGE_FACTS, load_facts
from openpyxl import load_workbook

from wise_importer.cli import expand_statements, main
from wise_importer.csv_reader import parse_csv, parse_xlsx
from wise_importer.models import apply_filename
from wise_importer.pdf import parse_lines
from wise_importer.workbook import shift_formula

# Synthetic text in the layout of a Wise PDF statement (newest first)
STATEMENT_LINES = """\
TRY statement
1 February 2026 [GMT+03:00] - 28 February 2026 [GMT+03:00]
Description Incoming Outgoing Amount Balance
Received money from ALI VELI with reference Kontingent feb 500.00 6,325.00
23 February 2026 Transaction: TRANSFER-555
Wise Charges for: CARD-444 5.00 5,825.00
22 February 2026 Transaction: FEE-CARD-444
Card transaction of 120.00 TRY issued by Openai *chatgpt Subscr -120.00 5,830.00
22 February 2026 Card ending in 1234 Transaction: CARD-444
Card transaction of 350.00 TRY issued by Bitaksi ISTANBUL -350.00 5,950.00
21 February 2026 Card ending in 1234 Transaction: CARD-333
Card transaction of 4,200.00 TRY issued by Hotel Istanbul -4,200.00 6,300.00
20 February 2026 Card ending in 1234 Transaction: CARD-222
Converted 2,000.00 DKK to 10,500.00 TRY 10,500.00 10,500.00
15 February 2026 Transaction: BALANCE-111
Page 1 of 1""".splitlines()


@pytest.fixture
def facts_dir(tmp_path: Path) -> Path:
    d = tmp_path / "facts"
    d.mkdir()
    for name in ("formats.toml", "ledger.toml", "accounts.toml"):
        shutil.copy(PACKAGE_FACTS / name, d / name)
    (d / "holdings.toml").write_text(
        '[[holdings]]\nname = "Bank DKK"\nsheet = "Bank DKK"\ncurrency = "DKK"\nbank_account = 5820\n\n'
        '[[holdings]]\nname = "Wise TRY"\nsheet = "Bank TRY"\ncurrency = "TRY"\nbank_account = 5830\n',
        encoding="utf-8")
    (d / "wise.toml").write_text(
        '[wise]\nfee_category = "Gebyrer"\nconversion_category = "Mellemregning"\n'
        '[wise.accounts]\n155658818 = "Wise TRY"\n'
        '[wise.balances]\nTRY = "Wise TRY"\n'
        '[[wise.rules]]\nmatch = "openai"\ncategory = "AI udgifter"\n'
        '[[wise.rules]]\nmatch = "bitaksi|taxi"\ncategory = "7466 Transport"\n'
        '[[wise.rules]]\nmatch = "kontingent"\ndirection = "Ind"\ncategory = "Forening Kontingenter"\n',
        encoding="utf-8")
    return d


def test_parse_pdf_text():
    st = parse_lines(STATEMENT_LINES, source="t.pdf")
    assert st.problems == []
    assert st.currency == "TRY" and st.period_end == date(2026, 2, 28)
    assert [t.id for t in st.transactions] == ["BALANCE-111", "CARD-222", "CARD-333", "CARD-444", "FEE-CARD-444",
                                               "TRANSFER-555"]
    fee = st.transactions[4]
    assert fee.kind == "fee" and fee.amount == Decimal("-5.00")  # unsigned in the text, sign from kind/balance
    conv = st.transactions[0]
    assert conv.kind == "conversion" and conv.fx_from == (Decimal("2000.00"), "DKK")
    assert st.transactions[1].merchant == "Hotel Istanbul"
    assert st.transactions[5].kind == "transfer_in" and st.transactions[5].counterparty == "ALI VELI"
    assert st.opening_balance == 0 and st.closing_balance == Decimal("6325.00")


def test_running_balance_detects_gap():
    lines = [l for l in STATEMENT_LINES if "Bitaksi" not in l and "CARD-333" not in l]
    st = parse_lines(lines)
    assert any("balance" in p for p in st.problems)


def test_parse_csv(tmp_path):
    p = tmp_path / "s.csv"
    p.write_text(
        '"TransferWise ID","Date","Amount","Currency","Description","Payment Reference","Running Balance",'
        '"Exchange From","Exchange To","Exchange Rate","Payer Name","Payee Name","Merchant","Total fees",'
        '"Exchange To Amount"\n'
        '"CARD-2","20-02-2026","-4200.00","TRY","Card transaction of 4200.00 TRY issued by Hotel","","6300.00",'
        '"","","","","","Hotel Istanbul","0.00",""\n'
        '"BALANCE-1","15-02-2026","10500.00","TRY","Converted 2000.00 DKK to 10500.00 TRY","","10500.00",'
        '"DKK","TRY","5.25","","","","0.00",""\n', encoding="utf-8")
    st = parse_csv(p)
    assert st.problems == []
    assert [t.id for t in st.transactions] == ["BALANCE-1", "CARD-2"]
    assert st.transactions[0].kind == "conversion" and st.transactions[0].fx_from == (Decimal("2000.00"), "DKK")


def test_parse_xlsx(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.append(["Wise statement export"])  # title row above the header is fine
    ws.append(["TransferWise ID", "Date", "Amount", "Currency", "Description", "Running Balance",
               "Exchange From", "Exchange To", "Exchange Rate", "Total fees"])
    ws.append(["CARD-2", date(2026, 2, 20), -4200, "TRY", "Card transaction of 4200.00 TRY issued by Hotel",
               6300, None, None, None, 0])
    ws.append(["BALANCE-1", "15-02-2026", 10500.0, "TRY", "Converted 2000.00 DKK to 10500.00 TRY", 10500,
               "DKK", "TRY", 5.25, 0])
    p = tmp_path / "statement.xlsx"
    wb.save(p)
    st = parse_xlsx(p)
    assert st.problems == []
    assert st.currency == "TRY" and [t.id for t in st.transactions] == ["BALANCE-1", "CARD-2"]
    assert st.transactions[1].amount == Decimal("-4200") and st.transactions[1].date == date(2026, 2, 20)
    assert st.transactions[0].fx_from == (Decimal("2000.00"), "DKK")
    assert st.closing_balance == Decimal("6300")


WISE_XLSX_HEADER = ["ID", "Date", "Date Time", "Amount", "Currency", "Description", "Payment Reference",
                    "Running Balance", "Exchange From", "Exchange To", "Exchange Rate", "Total Fees", "Payer Name",
                    "Payee Name", "Payee Account Number", "Merchant", "Card Last Four Digits",
                    "Card Holder Full Name", "Attachment", "Note", "Exchange To Amount", "Transaction Type",
                    "Transaction Details Type"]


def _wise_style_xlsx(path: Path, rows: list[list]) -> Path:
    """Write an XLSX like Wise does: real header, but a wrong <dimension ref="A1"/> in the sheet XML."""
    import re
    import zipfile

    from openpyxl import Workbook

    wb = Workbook()
    wb.active.title = "All transactions"
    wb.active.append(WISE_XLSX_HEADER)
    for r in rows:
        wb.active.append(r)
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet"):
                data = re.sub(rb'<dimension ref="[^"]+"/>', b'<dimension ref="A1"/>', data)
            zout.writestr(item, data)
    tmp.unlink()
    return path


def test_parse_wise_xlsx_with_wrong_dimension(tmp_path):
    row = [None] * len(WISE_XLSX_HEADER)
    values = {"ID": "CARD-9", "Date": "22-02-2026", "Amount": 120, "Currency": "TRY",
              "Description": "Card transaction of 120.00 TRY issued by Openai", "Running Balance": 5830,
              "Transaction Type": "DEBIT", "Transaction Details Type": "CARD"}
    for k, v in values.items():
        row[WISE_XLSX_HEADER.index(k)] = v
    p = _wise_style_xlsx(tmp_path / "statement_1_TRY_2026-02-01_2026-02-28.xlsx", [row])
    st = parse_xlsx(p)
    assert st.problems == []
    tx = st.transactions[0]
    assert tx.amount == Decimal("-120") and tx.kind == "card"  # sign from DEBIT
    assert st.period_end == date(2026, 2, 28)


def test_parse_empty_wise_xlsx(tmp_path):
    p = _wise_style_xlsx(tmp_path / "statement_157561168_DKK_2026-04-11_2026-12-15.xlsx", [])
    st = parse_xlsx(p)
    assert st.empty and st.problems == [] and st.currency == "DKK" and st.account_id == "157561168"
    assert st.period_start == date(2026, 4, 11)


def test_shift_formula():
    args = ("Bank TRY", "Bank TRY", 7, 3, 6)
    assert shift_formula("=SUM(G3:G6)", *args) == "=SUM(G3:G9)"
    assert shift_formula("=G8-H8", *args) == "=G11-H11"
    assert shift_formula("=SUM($G$3:$G$6)", *args) == "=SUM($G$3:$G$9)"
    assert shift_formula('=IF(A1="G8",G8,0)', *args) == '=IF(A1="G8",G11,0)'
    assert shift_formula("='Bank TRY'!G8+Other!G8", "Bank TRY", "Summary", 7, 3, 6) == "='Bank TRY'!G11+Other!G8"
    assert shift_formula("=G8", "Bank TRY", "Other", 7, 3, 6) == "=G8"  # refers to another sheet


def test_update_workbook(tmp_path, facts_dir, monkeypatch):
    monkeypatch.setenv("FINANCIAL_FACTS_DIR", str(facts_dir))
    wb_path = build_sample(tmp_path / "ledger.xlsx", errors=False)
    stmt = tmp_path / "statement.pdf"
    stmt.write_text("placeholder", encoding="utf-8")
    monkeypatch.setattr("wise_importer.cli.parse_pdf", lambda path, fmts: parse_lines(STATEMENT_LINES, "s.pdf"))

    out = tmp_path / "out.xlsx"
    assert main(["update", str(stmt), "-w", str(wb_path), "-o", str(out)]) == 0

    ws = load_workbook(out)["Bank TRY"]
    # 3 transactions were already in the sheet (rows 4-6); 3 new rows inserted at 7-9
    assert [ws.cell(r, 3).value for r in (7, 8, 9)] == [
        "Card transaction of 120.00 TRY issued by Openai *chatgpt Subscr",
        "Wise Charges for: CARD-444",
        "Received money from ALI VELI with reference Kontingent feb",
    ]
    assert ws.cell(7, 8).value == 120 and ws.cell(7, 12).value == 120  # Bank Ud, AI udgifter Ud
    assert ws.cell(8, 9).value == 5  # Gebyrer Ud
    assert ws.cell(9, 7).value == 500 and ws.cell(9, 14).value == 500  # Bank Ind, Forening Kontingenter Ind
    assert "Wise ID: CARD-444" in ws.cell(7, 3).comment.text
    assert ws.cell(7, 4).value == 104  # next Bilag
    # Totals moved down and extended
    assert ws.cell(11, 3).value == "I alt" and ws.cell(11, 7).value == "=SUM(G3:G9)"
    assert ws.cell(12, 7).value == "=G11-H11"

    # Balance IDs from Wise's file names decide the sheet; unknown IDs are refused
    for name, expected in (("statement_155658818_TRY_2026-02-01_2026-02-28.pdf", 0),
                           ("statement_999_TRY_2026-02-01_2026-02-28.pdf", 1)):
        named = tmp_path / name
        named.write_text("placeholder", encoding="utf-8")
        monkeypatch.setattr("wise_importer.cli.parse_pdf", lambda path, fmts: apply_filename(
            parse_lines(STATEMENT_LINES, path.name), path))
        assert main(["update", str(named), "-w", str(wb_path), "--dry-run"]) == expected

    # Running again adds nothing (Wise IDs are recognised)
    out2 = tmp_path / "out2.xlsx"
    assert main(["update", str(stmt), "-w", str(out), "-o", str(out2)]) == 0
    assert not out2.exists()


def test_expand_statement_folder(tmp_path):
    batch = tmp_path / "batch"
    batch.mkdir()
    for name in ("b_TRY.xlsx", "a_DKK.csv", "c.pdf", "notes.txt", "~$b_TRY.xlsx", ".DS_Store"):
        (batch / name).write_text("x", encoding="utf-8")
    single = tmp_path / "single.csv"
    single.write_text("x", encoding="utf-8")
    found = expand_statements([batch, single, batch / "a_DKK.csv"])
    assert [f.name for f in found] == ["a_DKK.csv", "b_TRY.xlsx", "c.pdf", "single.csv"]
    assert [f.name for f in expand_statements([batch], (".pdf",))] == ["c.pdf"]


def test_update_rejects_bad_workbook_path(tmp_path, capsys):
    stmt = tmp_path / "s.csv"
    stmt.write_text("x", encoding="utf-8")
    for bad in ("", str(tmp_path), str(tmp_path / "missing.xlsx"), str(stmt)):
        assert main(["update", str(stmt), "-w", bad, "--dry-run"]) == 2
    err = capsys.readouterr().err
    assert "empty" in err and "folder" in err and "not found" in err and ".xlsx/.xlsm" in err


def test_shell_escaped_paths_are_accepted(tmp_path):
    from wise_importer.cli import _unescape

    real = tmp_path / "My Ledger 2026.xlsx"
    real.write_text("x", encoding="utf-8")
    assert _unescape(Path(str(tmp_path / "My\\ Ledger\\ 2026.xlsx"))) == real
    assert _unescape(tmp_path / "missing.xlsx") == tmp_path / "missing.xlsx"
