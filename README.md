# cymurghs7466 – Finance Utilities

Small, local-first tools for managing the finances of **cymurghs7466.com**.

Today, our bookkeeping lives in Google Sheets/Excel workbooks, with one sheet per
holding (bank account or currency balance). In 2027 we move to **e-conomic** (Denmark).
These utilities help us keep the sheets correct now and get there safely.

Each utility has its own folder, README and tests.

## Utilities

| Folder | Status | Purpose |
| --- | --- | --- |
| [`financial-facts/`](financial-facts/README.md) | Usable | **Shared facts** read by all tools: currencies and rate conventions, date/number formats, sheet vocabulary, line items with e-conomic accounts, holdings, and Wise rules. |
| [`economic-import/`](economic-import/README.md) | Usable | Validates the ledger workbooks and converts them to e-conomic daybook (kassekladde) import files. |
| [`wise-importer/`](wise-importer/README.md) | Usable (PDF parsing not yet tested on a real statement) | Reads Wise statements (PDF/CSV/XLSX) and adds new transactions to the matching Excel ledger sheet. |

```
financial-facts ──► economic-import   (sheet layout, accounts, holdings, formats)
        │                 ▲
        └──────► wise-importer        (Wise balances → sheets, categorisation rules;
                                       reuses economic-import to read and validate sheets)
```

## Setup

Python 3.11+. One shared virtual environment for all utilities:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e financial-facts -e "economic-import[dev]" -e "wise-importer[dev]"

financial-facts                 # check the facts and list what is still missing
pytest financial-facts economic-import wise-importer
```

## Typical monthly flow

```bash
wise-importer update wise_TRY_2026-03.pdf -w Regnskab2026.xlsx   # -> Regnskab2026.wise.xlsx
# open it in Excel/Sheets, fill in the highlighted rows, save
economic-import validate Regnskab2026.wise.xlsx
```

## Conventions

- Everything runs locally, and no data leaves the machine.
- **Never commit real financial data.** `.gitignore` excludes `*.xlsx`, `*.csv`, `*.pdf` and
  output folders. Facts (account numbers, rules) are fine to commit.
- Facts that more than one tool needs belong in `financial-facts`, not in tool-specific config.
- One folder per utility. Each one has its own `pyproject.toml`, `README.md` and `tests/`.
