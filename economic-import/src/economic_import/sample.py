"""Generate a sample workbook that mirrors our real sheet layout (for demos and tests).

With errors=True, the workbook contains deliberate mistakes that the validator should catch.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

# (category in row 1, direction in row 2). An empty category inherits the one to its left.
LAYOUT = [
    ("TRY", None), ("Market Rate TRY/DKK?", None),
    ("Bank", "Ind"), ("", "Ud"),
    ("Gebyrer", "Ud"),
    ("Mellemregning", "Ind"), ("", "Ud"),
    ("AI udgifter", "Ud"), ("", "Ind"),
    ("Forening Kontingenter", "Ind"), ("", "Ud"),
    ("7466 Udgifter Eventuelle", "Ud"),
    ("7466 ROBOT", "Ud"),
    ("7466 Ekvipering", "Ud"),
    ("7466 Indkvartering", "Ud"),
    ("7466 Transport", "Ud"),
    ("7466 Udgifter Digitalt", "Ud"),
    ("Diverse udgifter", "Ud"), ("", "Ind"),
]
FIRST_COL = 5  # A-D: Dato, Type, Forklaring, Bilag


def _col(category: str, direction: str) -> int:
    current = ""
    for offset, (cat, d) in enumerate(LAYOUT):
        current = cat or current
        if current == category and d == direction:
            return FIRST_COL + offset
    raise KeyError((category, direction))


def _sheet(wb: Workbook, title: str, opening: float, rows: list[dict], *, sum_gap: int = 0,
           rate: bool = False) -> None:
    ws = wb.create_sheet(title)
    ws.cell(1, 1, "Regnskabsår")
    ws.cell(1, 2, 2026)
    for i, h in enumerate(["Dato", "Type", "Forklaring", "Billag"], start=1):
        ws.cell(2, i, h)
    for offset, (cat, d) in enumerate(LAYOUT):
        if cat:
            ws.cell(1, FIRST_COL + offset, f" {cat} ")  # stray spaces, like the real sheets
        if d:
            ws.cell(2, FIRST_COL + offset, f" {d} ")
    for c in range(1, FIRST_COL + len(LAYOUT)):
        ws.cell(1, c).font = ws.cell(2, c).font = Font(bold=True)

    r = 3
    ws.cell(r, 3, "Saldo primo")
    ws.cell(r, _col("Bank", "Ind"), opening)
    for data in rows:
        r += 1
        ws.cell(r, 1, data["date"])
        ws.cell(r, 1).number_format = "DD-MM-YYYY"
        ws.cell(r, 2, data.get("type", ""))
        ws.cell(r, 3, data.get("text", ""))
        if data.get("voucher") is not None:
            ws.cell(r, 4, data["voucher"])
        if rate and "rate" in data:
            ws.cell(r, FIRST_COL + 1, data["rate"])  # "Market Rate TRY/DKK?" column
        for (cat, d), value in data["amounts"].items():
            ws.cell(r, _col(cat, d), value)
    last = r
    total = last + 2
    ws.cell(total, 3, "I alt")
    for offset, (_, d) in enumerate(LAYOUT):
        if d:
            col = ws.cell(total, FIRST_COL + offset).column_letter
            ws.cell(total, FIRST_COL + offset, f"=SUM({col}3:{col}{last - sum_gap})")
    bal = total + 1
    bi, bu = ws.cell(total, _col("Bank", "Ind")).column_letter, ws.cell(total, _col("Bank", "Ud")).column_letter
    ws.cell(bal, 3, "Saldo")
    ws.cell(bal, _col("Bank", "Ind"), f"={bi}{total}-{bu}{total}")


def build_sample(path: Path, errors: bool = True) -> Path:
    wb = Workbook()
    wb.remove(wb.active)

    dkk = [
        {"date": date(2026, 1, 5), "type": "Overførsel", "text": "Kontingent jan", "voucher": 1,
         "amounts": {("Bank", "Ind"): 1500, ("Forening Kontingenter", "Ind"): 1500}},
        {"date": date(2026, 1, 9), "type": "Kort", "text": "OpenAI abonnement", "voucher": 2,
         "amounts": {("Bank", "Ud"): 162.5, ("AI udgifter", "Ud"): 160, ("Gebyrer", "Ud"): 2.5}},
        {"date": date(2026, 2, 2), "type": "Kort", "text": "Togbilletter", "voucher": 3,
         "amounts": {("Bank", "Ud"): 420, ("7466 Transport", "Ud"): 420}},
        {"date": date(2026, 2, 14), "type": "Overførsel", "text": "Til TRY konto", "voucher": 4,
         "amounts": {("Bank", "Ud"): 2000, ("Mellemregning", "Ud"): 2000}},
        {"date": date(2026, 3, 1), "type": "Kort", "text": "Servo motorer", "voucher": 5,
         "amounts": {("Bank", "Ud"): 899, ("7466 ROBOT", "Ud"): 899}},
    ]
    try_rows = [
        {"date": date(2026, 2, 15), "type": "Overførsel", "text": "Fra DKK konto", "voucher": 101, "rate": 19,
         "amounts": {("Bank", "Ind"): 10500, ("Mellemregning", "Ind"): 10500}},
        {"date": date(2026, 2, 20), "type": "Kort", "text": "Hotel Istanbul", "voucher": 102, "rate": 19,
         "amounts": {("Bank", "Ud"): 4200, ("7466 Indkvartering", "Ud"): 4200}},
        {"date": date(2026, 2, 21), "type": "Kort", "text": "Taxi", "voucher": 103, "rate": 18.8,
         "amounts": {("Bank", "Ud"): 350, ("7466 Transport", "Ud"): 350}},
    ]

    if errors:
        dkk += [
            # Row does not balance (categories 400 vs bank 450) and has no Bilag
            {"date": date(2026, 3, 10), "type": "Kort", "text": "Kabler og værktøj", "voucher": None,
             "amounts": {("Bank", "Ud"): 450, ("7466 Ekvipering", "Ud"): 400}},
            # Number typed as text, and the date is out of order
            {"date": date(2026, 3, 5), "type": "Kort", "text": "Domæne", "voucher": 7,
             "amounts": {("Bank", "Ud"): "1.250,00", ("7466 Udgifter Digitalt", "Ud"): 1250}},
            # Wrong year
            {"date": date(2025, 12, 30), "type": "Kort", "text": "Diverse", "voucher": 8,
             "amounts": {("Bank", "Ud"): 75, ("Diverse udgifter", "Ud"): 75}},
        ]
        try_rows.append(
            # Rate typo (530 instead of ~19 DKK per 100 TRY)
            {"date": date(2026, 2, 25), "type": "Kort", "text": "Restaurant", "voucher": 104, "rate": 530,
             "amounts": {("Bank", "Ud"): 800, ("Diverse udgifter", "Ud"): 800}},
        )

    _sheet(wb, "Bank DKK", 10000, dkk, sum_gap=1 if errors else 0)
    _sheet(wb, "Bank TRY", 0, try_rows, rate=True)
    notes = wb.create_sheet("Noter")
    notes["A1"] = "This sheet has no ledger header and is skipped."
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
