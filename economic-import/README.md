# economic-import

Validates our ledger workbooks (Google Sheets/Excel) and converts them into
**e-conomic daybook (kassekladde) import files**. It supports multiple holdings
(one sheet per bank account or currency balance) in multiple currencies.

Everything runs locally. Workbooks are only read, never modified.

## What it does

1. **Reads** every sheet that has a `Dato` header row and detects the two-row header:
   - The upper row holds the category (`Bank`, `Gebyrer`, `Mellemregning`, `7466 ROBOT`, …) and `Regnskabsår 2026`.
   - The lower row holds `Dato | Type | Forklaring | Bilag` plus `Ind`/`Ud` for each category.
   - A blank category cell above `Ind`/`Ud` inherits the category to its left, so `Bank` spans `Ind` and `Ud`.
   - Headers match even with extra spaces, different case or a trailing `?`. `Billag` is also accepted.
2. **Classifies rows** as an opening balance (`Saldo primo`, `Overført`, …), transactions, or
   the totals/balance block at the bottom (`I alt`, `Saldo`, or `SUM(...)` formulas).
3. **Validates** the data (see [Checks](#checks)).
4. **Exports** one e-conomic import CSV per holding, but only when there are no errors.

## Setup

Requires Python 3.11+. Install it together with the shared facts (see the root README for
the shared virtual environment):

```bash
pip install -e financial-facts -e "economic-import[dev]"
```

Account numbers, holdings, currencies and the sheet vocabulary come from
[`financial-facts`](../financial-facts/README.md). Fill them in there, not here.

Download the Google Sheet as `.xlsx` (File › Download › Microsoft Excel). Old `.xls` files
must be re-saved as `.xlsx`.

## Usage

```bash
# 1. See how sheets and columns are detected and which e-conomic account each column maps to
economic-import inspect Regnskab2026.xlsx

# 2. Check for problems (-v also shows INFO; --report writes all issues to a CSV you can open in Excel)
economic-import validate Regnskab2026.xlsx Wise.xlsx -v --report issues.csv

# 3. Write e-conomic import files to output/ (refuses if there are errors, unless --force)
economic-import export Regnskab2026.xlsx Wise.xlsx -o output/
```

`config.toml` in the current folder is used automatically if present. You can also pass `-c path/to/config.toml`.
The exit code is `1` when there are errors, so the tool can be used in scripts. Use `validate --strict`
to fail on warnings too.

### Try it without real data

```bash
economic-import sample demo.xlsx            # workbook with deliberate mistakes
economic-import validate demo.xlsx -c config.example.toml
economic-import sample clean.xlsx --clean
economic-import export clean.xlsx -c config.example.toml -o output/
```

## Configuration

The defaults come from **financial-facts**:
- `accounts.toml`: category header → e-conomic account
- `holdings.toml`: sheet → currency, bank account, rate column and convention
- `ledger.toml`: header names, row labels, informational columns
- `formats.toml`: base currency, date formats

An optional `config.toml` ([example](config.example.toml)) can **override** them for a run.
`[accounts]` or `[[holdings]]` there replace the facts' versions. Settings specific to
economic-import live only in this file: `tolerance`, `rate_outlier_percent`, extra
`ignore_columns` and `[export]` (CSV format).

- Sheets that look like ledgers but match no holding are still validated. You get a
  warning, and they are not exported.
- Columns without `Ind`/`Ud` (e.g. `TRY`) are informational and never posted. Use
  `ignore_columns` to exclude any other column.
- The `[holdings.accounts]` table can override the account mapping for a single holding.

## How rows are posted

Each spreadsheet row becomes one daybook line per non-empty category cell:

| Sheet cell | Konto | Modkonto | Beløb |
| --- | --- | --- | --- |
| category **Ud** 100 (expense) | category account | holding's `bank_account` | `+100` (debit) |
| category **Ind** 100 (income) | category account | holding's `bank_account` | `-100` (credit) |

So a row with `Bank Ud 162,50 = AI udgifter 160 + Gebyrer 2,50` becomes two lines that
together credit the bank with 162,50. Rows without a bank movement (reclassifications
between categories) are exported without a Modkonto. Their lines net to zero.

Output columns (`;`-separated, decimal comma, `dd-mm-yyyy`, UTF-8):

```
Dato;Bilagsnr.;Tekst;Konto;Modkonto;Beløb;Valuta;Kurs;Beløb DKK;Kilde række
20-02-2026;102;Hotel Istanbul;3640;5830;4200,00;TRY;19,00;798,00;5
```

`Kurs` is DKK per 100 units (Danish convention; set `rate_per_100 = false` for per-unit rates).
`Kilde række` is the source spreadsheet row, which helps when tracing a line back.

### Importing into e-conomic

In e-conomic, open a daybook (*Kassekladde*), choose the import option, select the CSV and
map the columns (Dato, Bilagsnr., Tekst, Konto, Modkonto, Beløb, Valuta, …). Review the
entries in the daybook before posting (*bogfør*).

> **Verify first:** e-conomic's import dialog and field names may differ from the column
> names used here, and foreign-currency handling depends on your agreement settings.
> Do a test import of one small file in a test or demo agreement first, and adjust
> `[export]` (delimiter, date format, rate convention) if needed. The opening balance
> (`Saldo primo`) is **not** exported. Enter opening balances once, as part of the
> migration.

## Checks

Severity **ERROR** blocks export, **WARNING** should be reviewed, and **INFO** is for awareness.

| Area | Check | Severity |
| --- | --- | --- |
| Balance | Bank net (Ind − Ud) ≠ categories net (Ind − Ud) on a row | ERROR |
| Balance | Bank movement not assigned to any category | ERROR |
| Totals | `SUM(...)` in a totals row leaves out transaction rows (e.g. rows added below the range) | ERROR |
| Totals | Transaction placed below the totals rows | ERROR |
| Totals | `SUM` range includes another totals row (double counting) | WARNING |
| Totals | Typed-in total that doesn't match the column sum | WARNING |
| Cells | `#REF!`, `#VALUE!`, … errors; text in amount columns; formulas without saved values | ERROR |
| Cells | Numbers stored as text (`"1.250,00"`), which Excel's SUM silently skips | WARNING |
| Cells | Negative amounts, more than 2 decimals | WARNING |
| Dates | Missing/unreadable date on a row with amounts | ERROR |
| Dates | Outside `Regnskabsår`, out of chronological order, stored as text/number | WARNING |
| Bilag | Missing, non-numeric, or reused on another date | WARNING |
| Duplicates | Same date + text + amounts as another row | WARNING |
| Currency | Missing/non-positive exchange rate, or a rate > 20 % off the sheet median (inverted?) | WARNING/ERROR |
| Config | Category with values but no account mapping; holding without `bank_account`; no `Bank` columns | ERROR |
| Config | Duplicate category/direction headers; sheet not configured; holding matching no sheet | WARNING |

The summary for each sheet also shows `primo + ind − ud = ultimo` for the bank columns.
Compare this with the bank statement.

## Project layout

```
economic-import/
├── config.example.toml     # optional overrides (demo accounts, export format)
├── pyproject.toml
├── src/economic_import/
│   ├── cli.py              # inspect / validate / export / sample
│   ├── config.py           # TOML config loading
│   ├── reader.py           # sheet -> Ledger (header detection, row classification)
│   ├── validate.py         # all checks + summary
│   ├── export.py           # Ledger -> daybook lines -> CSV
│   ├── normalize.py        # re-export of financial_facts.normalize
│   ├── issues.py
│   └── sample.py           # sample workbook generator (demo + tests)
└── tests/
```

Run the tests with `pytest`.

## Limitations / ideas

- Only `.xlsx`/`.xlsm` files are supported. Formula results are read from the values saved
  in the file, so make sure the file was saved by Excel or exported by Google Sheets.
- VAT codes (*momskoder*) are not handled yet. A per-category `vat_code` could be added
  to the config and exported as an extra column.
- Direct upload via the e-conomic REST API is possible later, instead of the CSV import.
