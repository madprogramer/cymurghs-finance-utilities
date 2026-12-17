"""wise-importer: dump / parse / update."""

from __future__ import annotations

import argparse
import shutil
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from economic_import.config import ConfigError, load_config
from economic_import.issues import Severity
from economic_import.reader import read_workbook
from economic_import.validate import validate
from financial_facts import FactsError, load_facts
from financial_facts.normalize import fmt_amount
from openpyxl import load_workbook

from .categorize import categorize
from .csv_reader import parse_csv, parse_xlsx
from .models import Statement
from .pdf import extract_lines, parse_pdf
from .workbook import update_sheet

# Issues that are expected right after openpyxl saved the file (Excel recalculates on open)
_RECALC_CODES = {"no-cached-value", "no-cached-totals"}


STATEMENT_SUFFIXES = (".csv", ".xlsx", ".xlsm", ".pdf")


def expand_statements(paths: list[Path], suffixes: tuple[str, ...] = STATEMENT_SUFFIXES) -> list[Path]:
    """Files are used as given; a folder expands to the statements directly inside it (sorted).

    Hidden files and Excel lock files (~$...) are ignored. Each file is used only once.
    """
    result: list[Path] = []
    for path in paths:
        path = _unescape(path)
        if path.is_dir():
            found = sorted(f for f in path.iterdir()
                           if f.is_file() and f.suffix.lower() in suffixes and not f.name.startswith((".", "~$")))
            if not found:
                print(f"No statements ({', '.join(suffixes)}) in folder {path}")
            result.extend(found)
        elif _unescape(path).exists():
            result.append(_unescape(path))
        else:
            raise SystemExit(f"Not found: {path}")
    unique: list[Path] = []
    for f in result:
        if f.resolve() not in {u.resolve() for u in unique}:
            unique.append(f)
    return unique


def _unescape(path: Path) -> Path:
    """Accept shell-escaped paths pasted inside quotes ("My\\ File.xlsx") when the literal path doesn't exist."""
    if not path.exists() and "\\" in str(path):
        fixed = Path(str(path).replace("\\ ", " ").replace("\\(", "(").replace("\\)", ")"))
        if fixed.exists():
            print(f"Note: removed shell escapes from path -> {fixed}")
            return fixed
    return path


def _parse(path: Path, facts) -> Statement:
    if path.suffix.lower() == ".pdf":
        return parse_pdf(path, facts.wise_date_formats)
    if path.suffix.lower() == ".csv":
        return parse_csv(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return parse_xlsx(path)
    raise SystemExit(f"Unsupported statement type: {path.name} (use .pdf, .csv or .xlsx)")


def _print_statement(st: Statement, facts, verbose: bool = True) -> None:
    period = (f"{st.period_start:%d-%m-%Y} → {st.period_end:%d-%m-%Y}"
              if st.period_start and st.period_end else "period unknown")
    balance = f"balance {st.account_id}" if st.account_id else "balance ID unknown"
    print(f"\n== {st.source}: {st.currency or '???'} · {balance} · {period} · {len(st.transactions)} transactions")
    if st.empty:
        print("   No transactions in this statement.")
    if st.opening_balance is not None or st.closing_balance is not None:
        print(f"   Opening {fmt_amount(st.opening_balance or 0)} · Closing {fmt_amount(st.closing_balance or 0)}")
    if verbose:
        for tx in st.transactions:
            cat = categorize(tx, facts) or "?"
            fee = f" (fee {fmt_amount(tx.fee)})" if tx.fee else ""
            print(f"   {tx.date:%d-%m-%Y} {fmt_amount(tx.amount):>12}{fee:<14} {tx.kind:<12} {cat:<24} "
                  f"{tx.description[:60]}  [{tx.id}]")
    for p in st.problems:
        print(f"   PROBLEM: {p}")


def cmd_dump(args) -> int:
    for path in expand_statements(args.statements, (".pdf",)):
        print(f"===== {path.name}")
        for no, line in enumerate(extract_lines(path), start=1):
            print(f"{no:4}: {line}")
    return 0


def cmd_parse(args) -> int:
    facts = load_facts(args.facts)
    problems = 0
    for path in expand_statements(args.statements):
        st = _parse(path, facts)
        _print_statement(st, facts)
        problems += len(st.problems)
    return 1 if problems else 0


def cmd_update(args) -> int:
    facts = load_facts(args.facts)
    config = load_config(None, facts)
    workbook: Path = _unescape(args.workbook)
    problem = None
    if str(workbook) in ("", "."):
        problem = "no workbook given (is the shell variable used for -w empty?)"
    elif not workbook.exists():
        problem = f"workbook not found: {workbook}"
    elif workbook.is_dir():
        problem = f"-w must be an Excel file, but {workbook} is a folder"
    elif workbook.suffix.lower() not in (".xlsx", ".xlsm"):
        problem = (f"-w must be an .xlsx/.xlsm file, got {workbook.name!r}. Download Google Sheets as "
                   "Microsoft Excel (.xlsx); re-save old .xls files as .xlsx")
    if problem:
        print(f"Error: {problem}", file=sys.stderr)
        return 2
    if args.in_place:
        out = workbook
    else:
        out = args.output or workbook.with_name(f"{workbook.stem}.wise{workbook.suffix}")
    if out.resolve() == workbook.resolve() and not args.in_place:
        print("Refusing to overwrite the input workbook; use --in-place (a backup is made).", file=sys.stderr)
        return 2

    # Parse statements and group by target sheet
    ledgers, _ = read_workbook(workbook, config)
    by_sheet = {l.sheet: l for l in ledgers}
    groups: dict[str, list[Statement]] = defaultdict(list)
    failed = False
    statements = expand_statements(args.statements)
    if not statements:
        print("No statements to import.")
        return 1
    if any(f.resolve() == workbook.resolve() for f in statements):
        print(f"The workbook {workbook.name} is in the statements folder; keep them apart.", file=sys.stderr)
        return 2
    for path in statements:
        st = _parse(path, facts)
        _print_statement(st, facts, verbose=args.verbose)
        if st.empty:
            continue
        if st.problems and not args.force:
            failed = True
        if args.sheet:
            sheet = args.sheet
        else:
            holding = facts.wise_holding(st.account_id, st.currency)
            if holding is None:
                if st.account_id:
                    print(f"   Wise balance {st.account_id} ({st.currency}) is not mapped. Add it to financial-facts "
                          f"(wise.toml):\n       [wise.accounts]\n       {st.account_id} = \"<holding name>\"")
                else:
                    print(f"   No balance ID in the file name and no [wise.balances] fallback for {st.currency}. "
                          "Keep Wise's original file name, or use --sheet.")
                failed = True
                continue
            if not st.account_id:
                print(f"   NOTE: no balance ID in the file name; matched by currency {st.currency} -> {holding.name}")
            if st.currency and holding.currency != st.currency:
                print(f"   Balance {st.account_id} is {st.currency} but holding '{holding.name}' is {holding.currency}.")
                failed = True
                continue
            ledger = next((l for l in ledgers if l.configured and l.holding.name == holding.name), None)
            if ledger is None:
                print(f"   Holding '{holding.name}' has no sheet in {workbook.name} (sheet pattern "
                      f"'{holding.sheet}'), or use --sheet.")
                failed = True
                continue
            sheet = ledger.sheet
        if sheet not in by_sheet:
            print(f"   Sheet '{sheet}' not found or has no 'Dato' header.")
            failed = True
            continue
        groups[sheet].append(st)
    if failed:
        print("\nNothing written: fix the problems above (or use --force to import anyway).")
        return 1

    wb = load_workbook(workbook, keep_vba=workbook.suffix.lower() == ".xlsm")
    total_added = 0
    for sheet, statements in groups.items():
        ledger = by_sheet[sheet]
        txs = [tx for st in statements for tx in st.transactions]
        last = max(statements, key=lambda s: s.period_end or datetime.min.date())
        res = update_sheet(wb, ledger, txs, facts, last.closing_balance, last.period_end)
        total_added += len(res.added)
        print(f"\n== {sheet}: {len(res.added)} new, {len(res.duplicates)} already present, {len(res.skipped)} skipped")
        for a in res.added:
            flag = "" if a.category else "  <- NEEDS CATEGORY" + (f" ({a.note})" if a.note else "")
            print(f"   + row {a.row}: {a.tx.date:%d-%m-%Y} {fmt_amount(a.tx.amount):>12}  "
                  f"{a.category or '?':<24} {a.tx.description[:50]}{flag}")
        if args.verbose:
            for tx, why in res.duplicates:
                print(f"   = {tx.date:%d-%m-%Y} {fmt_amount(tx.amount):>12}  {tx.description[:50]} ({why})")
        for tx, why in res.skipped:
            print(f"   - {tx.date:%d-%m-%Y} {fmt_amount(tx.amount):>12}  {tx.description[:50]} ({why})")
        for note in res.notes:
            print(f"   NOTE: {note}")
        if res.statement_closing is not None:
            diff = res.closing_after - res.statement_closing
            status = "matches" if diff == 0 else f"differs by {fmt_amount(diff)}"
            end = f" on {res.statement_end:%d-%m-%Y}" if res.statement_end else ""
            print(f"   Balance: sheet ultimo {fmt_amount(res.closing_after)} vs Wise{end} "
                  f"{fmt_amount(res.statement_closing)}: {status}")

    if args.dry_run:
        print("\nDry run: nothing written.")
        return 0
    if total_added == 0:
        print("\nNo new transactions: workbook not written.")
        return 0
    if args.in_place:
        backup = workbook.with_name(f"{workbook.stem}.backup-{datetime.now():%Y%m%d-%H%M%S}{workbook.suffix}")
        shutil.copy2(workbook, backup)
        print(f"\nBackup: {backup}")
    wb.save(out)
    print(f"\nWritten: {out}")

    # Re-check the result with economic-import's validator
    new_ledgers, _ = read_workbook(out, config)
    shown = 0
    for ledger in new_ledgers:
        if ledger.sheet not in groups:
            continue
        validate(ledger, config)
        for issue in ledger.issues:
            if issue.code in _RECALC_CODES or issue.severity < Severity.WARNING:
                continue
            if issue.code.startswith("sum") or issue.code in ("row-below-totals", "uncategorised", "row-unbalanced",
                                                               "date-order", "missing-rate", "possible-duplicate"):
                print(f"   {issue.severity.name:<7} {ledger.sheet} {issue.location:<8} {issue.message}")
                shown += 1
    print("Validation of new rows: " + ("OK" if not shown else f"{shown} item(s) above to review"))
    print("Open the file in Excel/Google Sheets once to recalculate totals, then run `economic-import validate`.")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="wise-importer",
                                description="Read Wise statements (PDF/CSV/XLSX) and add them to our Excel ledger sheets.")
    p.add_argument("--facts", help="financial-facts directory (default: built-in or $FINANCIAL_FACTS_DIR)")
    sub = p.add_subparsers(dest="command", required=True)

    sp = sub.add_parser("dump", help="print the raw text of a PDF statement (for troubleshooting)")
    sp.add_argument("statements", nargs="+", type=Path, help="statement files and/or folders of statements")
    sp.set_defaults(func=cmd_dump)

    sp = sub.add_parser("parse", help="show the transactions found in statements and how they will be categorised")
    sp.add_argument("statements", nargs="+", type=Path, help="statement files and/or folders of statements")
    sp.set_defaults(func=cmd_parse)

    sp = sub.add_parser("update", help="add new statement transactions to the workbook")
    sp.add_argument("statements", nargs="+", type=Path, help="statement files and/or folders of statements")
    sp.add_argument("-w", "--workbook", type=Path, required=True, help="ledger workbook (.xlsx)")
    sp.add_argument("-o", "--output", type=Path, help="output file (default: <workbook>.wise.xlsx)")
    sp.add_argument("--in-place", action="store_true", help="overwrite the workbook (a timestamped backup is made)")
    sp.add_argument("--sheet", help="target sheet (default: from [wise.balances] in financial-facts)")
    sp.add_argument("--dry-run", action="store_true", help="show what would be added, write nothing")
    sp.add_argument("--force", action="store_true", help="import even if the statement had parsing problems")
    sp.add_argument("-v", "--verbose", action="store_true", help="list all transactions and duplicates")
    sp.set_defaults(func=cmd_update)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return args.func(args)
    except (FactsError, ConfigError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
