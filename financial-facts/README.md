# financial-facts

The **single source of truth** for facts about our finances. The other utilities read it:

| File (`src/financial_facts/facts/`) | Contents | Used by |
| --- | --- | --- |
| `formats.toml` | Base currency (DKK), date formats (sheets and Wise), Danish number format, currencies and how their exchange rates are written (TRY: `14.02` = 100 TRY → 14.02 DKK) | both |
| `ledger.toml` | Sheet vocabulary: `Dato/Type/Forklaring/Bilag` (+ `Billag`), `Ind`/`Ud`, `Regnskabsår`, opening labels (`Saldo primo`), totals labels (`I alt`, `Saldo`), the `Bank` column, informational columns (`TRY`) | both |
| `accounts.toml` | Line items = category columns (`Gebyrer`, `Mellemregning`, `7466 ROBOT`, …), each with its e-conomic **account**, usual direction and description | both |
| `holdings.toml` | Holdings = ledger sheets: sheet name, currency, e-conomic bank account | both |
| `wise.toml` | Wise balance ID → holding (sheet), the fee and conversion categories, the Type labels, and the categorisation rules | wise-importer |

Edit the TOML files directly. They are plain text with comments. When loaded, the facts are
**cross-checked**: for example, a Wise rule pointing at an unknown category, or a Wise balance
mapped to a holding in another currency, is an error.

```bash
financial-facts            # validate the facts and list what is still missing (TODOs)
```

To use a different facts folder (e.g. a private copy with real numbers), set
`FINANCIAL_FACTS_DIR=/path/to/facts`, or pass `--facts` / `--dir` to the tools.

## Still to fill in

- `account` for every category (from the e-conomic chart of accounts, *Kontoplan*)
- the real holdings and their `bank_account`
- `[wise.accounts]`: each Wise balance ID (the number in `statement_<ID>_<CUR>_…` file names) → holding, plus more categorisation rules over time

## Python API

```python
from financial_facts import load_facts, base_per_unit, rate_in_quote

facts = load_facts()
facts.account_for("Gebyrer")          # -> int | None
facts.wise_holding("155658818", "TRY")  # -> HoldingFact for that Wise balance
base_per_unit(Decimal("14.02"), "base_per_100_units")   # -> 0.1402
```

`financial_facts.normalize` contains the shared cell-parsing helpers (Danish/English numbers,
dates, header normalisation).
