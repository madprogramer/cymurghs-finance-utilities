# wise-importer

Reads **Wise statements** (PDF, CSV or Excel/XLSX) and adds the new transactions to the matching ledger
sheet in our Excel workbook. Each transaction is written in the sheet's own column layout:
Bank Ind/Ud, a category column, a Gebyrer split for fees, and Market Rate for conversions.

It builds on:
- **pdfplumber** to extract text from PDFs. I found no maintained Wise-specific PDF parser
  to reuse.
- **economic-import's** sheet reader and validator, so the layout is detected the same way
  and the result is checked afterwards.
- **financial-facts** for the sheet each Wise balance goes to, the categories and rules,
  and the formats.

## Usage

```bash
# What does the tool see in a statement? (+ how each line would be categorised)
wise-importer parse statement_TRY_2026-02.pdf

# Preview the update, then write <workbook>.wise.xlsx (the original is never modified)
wise-importer update statement_TRY_2026-02.pdf -w Regnskab2026.xlsx --dry-run
wise-importer update statement_TRY_2026-02.pdf statement_EUR_2026-02.csv statement_USD_2026-02.xlsx -w Regnskab2026.xlsx

# Wise exports in batches: pass the (unzipped) folder instead of single files
wise-importer parse statement_2026-04-11_2026-12-15_xlsx/
wise-importer update statement_2026-04-11_2026-12-15_xlsx/ -w Regnskab2026.xlsx --dry-run

# Or overwrite the workbook itself (a timestamped backup is made first)
wise-importer update statement.pdf -w Regnskab2026.xlsx --in-place

# PDF not understood? Show the raw text it contains
wise-importer dump statement.pdf
```

Any argument can be a file or a folder. A folder means every `.csv`, `.xlsx`, `.xlsm` and `.pdf`
directly inside it (not in subfolders); hidden files and Excel lock files are skipped. Each
statement goes to its own sheet by balance ID. If a folder contains both a PDF and a CSV/XLSX
of the same statement, transactions with the same Wise ID are only added once.

Then open the result in Excel or Google Sheets once (so the totals recalculate). Fill in
the highlighted rows and run `economic-import validate`.

## What `update` does

1. **Parses** each statement, sorts it by date and checks every amount against Wise's
   running balance. If a transaction is missing or misread, nothing is written (unless `--force`).
2. **Finds the target sheet by Wise balance ID.** Wise groups transactions per balance
   (one per currency). The balance ID is in the statement file name:
   `statement_<ID>_<CUR>_<from>_<to>.xlsx`. `[wise.accounts]` in `financial-facts/…/wise.toml`
   maps each ID to a holding (sheet), and the holding's currency must match the statement's.
   An unmapped ID stops the import and shows the exact line to add. Keep Wise's file names:
   `[wise.balances]` (by currency) is only a fallback for files without an ID. `--sheet`
   overrides everything.
3. **Skips duplicates.** It skips transactions whose Wise ID is already in the sheet. The ID
   is stored as a note on the Forklaring cell. Older rows without a note are matched by
   date and amount. It also skips dates outside the sheet's `Regnskabsår`.
4. **Inserts rows** below the last transaction, above `I alt`/`Saldo`. Formulas are fixed in
   the whole workbook: references move down, and `SUM` ranges ending at the last
   transaction are extended. Formatting is copied from the row above.
5. **Fills each row:**
   - Dato, Type (`Kort`, `Overførsel`, `Veksling`, `Gebyr`), Forklaring, and the next Bilag number
   - Bank Ind/Ud
   - the category from the facts' rules: fees go to `Gebyrer`, conversions to `Mellemregning`
   - the Wise fee split out into `Gebyrer`
   - `Market Rate` for DKK conversions, written per 100 units
   Rows that no rule matches get only the bank amount and are **highlighted**. economic-import
   reports them as uncategorised until you choose a category.
6. **Reconciles** the sheet's ultimo balance with Wise's closing balance, then re-validates
   the new rows with economic-import.

## Statement formats

| Format | Reliability | How to get it |
| --- | --- | --- |
| **CSV** | High: Wise's documented columns are matched by name | Wise › Balance › Statements › CSV |
| **Excel (XLSX)** | High: same columns as CSV. Real dates and numbers are read directly, and a title row above the header is fine. | Wise › Balance › Statements › XLSX |
| **PDF** | Best effort: the layout is parsed heuristically and verified with the running balance | Wise › Balance › Statements › PDF |

> **The PDF parser has only been tested on synthetic text** modelled on Wise's layout
> (a description line with amount and balance, followed by a line with
> `<date> … Transaction: CARD-…`). If a real statement fails to parse, run `wise-importer dump`.
> Its output contains personal data, so share only a redacted excerpt. The patterns at the
> top of `src/wise_importer/pdf.py` can then be tuned.

## Known limitations

- openpyxl does not keep charts, images or pivot tables. It does not move conditional
  formatting or data-validation ranges (you get a note when the sheet has them). Keep the
  original file, which is why the default output is a new file.
- Formula results are only recalculated when the file is opened in Excel or Sheets.
- `Market Rate` is only filled for conversions involving DKK. Other foreign-currency rows
  still need the rate (economic-import warns about missing rates).
- Fees in the CSV are assumed to be included in `Amount` (`Total fees` is the part that is
  a fee). Verify this on a real statement.
