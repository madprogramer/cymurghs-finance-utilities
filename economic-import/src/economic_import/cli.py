"""Command line interface: inspect / validate / export / sample."""

from __future__ import annotations

import argparse
import csv
import sys
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

from financial_facts import FactsError
from openpyxl.utils import get_column_letter

from . import __version__
from .config import Config, ConfigError, load_config
from .export import build_lines, output_name, write_csv
from .issues import Issue, Severity
from .normalize import fmt_amount
from .reader import Ledger, read_workbook
from .sample import build_sample
from .validate import summarize, validate

DEFAULT_CONFIG = Path("config.toml")


def _load(args) -> tuple[Config, list[Ledger], list[Issue]]:
    path = args.config
    if path is None and DEFAULT_CONFIG.exists():
        path = DEFAULT_CONFIG
    config = load_config(path)
    if path:
        print(f"Config: {path}")
    else:
        print(f"Config: financial-facts ({config.facts.source})")

    ledgers: list[Ledger] = []
    general: list[Issue] = []
    for file in args.files:
        if file.suffix.lower() not in (".xlsx", ".xlsm"):
            general.append(Issue(Severity.ERROR, "file-type",
                                 f"{file.name}: only .xlsx/.xlsm are supported (save .xls / Google Sheets as .xlsx)",
                                 file=file.name))
            continue
        if not file.exists():
            general.append(Issue(Severity.ERROR, "file-missing", f"File not found: {file}", file=file.name))
            continue
        found, skipped = read_workbook(file, config)
        for sheet in skipped:
            general.append(Issue(Severity.INFO, "sheet-skipped",
                                 f"Sheet '{sheet}' has no 'Dato' header row, so it was skipped.",
                                 file=file.name, sheet=sheet))
        for ledger in found:
            validate(ledger, config)
        ledgers.extend(found)

    for holding in config.holdings:
        if not any(l.configured and l.holding is holding for l in ledgers):
            general.append(Issue(Severity.WARNING, "holding-unmatched",
                                 f"Holding '{holding.name}' (sheet '{holding.sheet}', file '{holding.file}') did "
                                 "not match any sheet."))
    return config, ledgers, general


def _print_report(ledgers: list[Ledger], general: list[Issue], min_sev: Severity) -> dict[Severity, int]:
    counts: dict[Severity, int] = defaultdict(int)
    for ledger in ledgers:
        h = ledger.holding
        s = summarize(ledger)
        status = f"holding '{h.name}', {h.currency}" + (f", bank account {h.bank_account}"
                                                        if h.bank_account else "")
        if not ledger.configured:
            status = "NOT CONFIGURED"
        print(f"\n== {ledger.file.name} › {ledger.sheet}  ({status})")
        period = f"{s.first_date:%d-%m-%Y} → {s.last_date:%d-%m-%Y}" if s.first_date else "no dates"
        fy = f" · Regnskabsår {ledger.fiscal_year}" if ledger.fiscal_year else ""
        print(f"   {s.transactions} transactions · {period}{fy}")
        if ledger.bank_columns:
            print(f"   Bank: primo {fmt_amount(s.opening)} + ind {fmt_amount(s.bank_in)} − ud "
                  f"{fmt_amount(s.bank_out)} = ultimo {fmt_amount(s.closing)} {h.currency}")
        for issue in sorted(ledger.issues, key=lambda i: (i.row or 0, -i.severity)):
            counts[issue.severity] += 1
            if issue.severity >= min_sev:
                print(f"   {issue.severity.name:<7} {issue.location:<9} {issue.message}")
    shown = [i for i in general if i.severity >= min_sev]
    if shown:
        print("\n== General")
        for issue in shown:
            print(f"   {issue.severity.name:<7} {issue.message}")
    for issue in general:
        counts[issue.severity] += 1
    print(f"\nResult: {len(ledgers)} ledger sheet(s) · {counts[Severity.ERROR]} error(s) · "
          f"{counts[Severity.WARNING]} warning(s) · {counts[Severity.INFO]} info")
    return counts


def _write_issue_csv(path: Path, ledgers: list[Ledger], general: list[Issue]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["Severity", "File", "Sheet", "Cell", "Row", "Code", "Message"])
        for issue in general + [i for l in ledgers for i in l.issues]:
            w.writerow([issue.severity.name, issue.file, issue.sheet, issue.cell, issue.row or "", issue.code,
                        issue.message])
    print(f"Issue report written to {path}")


def cmd_inspect(args) -> int:
    config, ledgers, general = _load(args)
    for ledger in ledgers:
        h = ledger.holding
        print(f"\n== {ledger.file.name} › {ledger.sheet}")
        print(f"   Header row: {ledger.header_row} · Regnskabsår: {ledger.fiscal_year or '?'} · "
              f"Holding: {h.name if ledger.configured else 'NOT CONFIGURED'} ({h.currency})")
        print("   Fixed columns: " + ", ".join(f"{role}={get_column_letter(c)}" for role, c in ledger.fixed.items()))
        print(f"   {'Col':<4} {'Role':<9} {'Header':<48} Account")
        for col in ledger.columns:
            acct = ""
            if col.role == "category":
                a = config.account_for(h, col.category)
                acct = str(a) if a is not None else "— unmapped —"
            elif col.role == "bank":
                acct = str(h.bank_account or "— set bank_account —")
            note = " (inherited header)" if col.inherited else ""
            print(f"   {col.letter:<4} {col.role:<9} {col.label + note:<48} {acct}")
        kinds = defaultdict(int)
        for r in ledger.rows:
            kinds[r.kind] += 1
        print(f"   Rows: {kinds['data']} data, {kinds['opening']} opening balance, {kinds['footer']} totals/balance")
    for issue in general:
        if issue.code in ("sheet-skipped", "holding-unmatched", "file-type", "file-missing"):
            print(f"\n{issue.severity.name}: {issue.message}")
    return 0


def cmd_validate(args) -> int:
    _, ledgers, general = _load(args)
    counts = _print_report(ledgers, general, Severity.INFO if args.verbose else Severity.WARNING)
    if args.report:
        _write_issue_csv(args.report, ledgers, general)
    if counts[Severity.ERROR] or (args.strict and counts[Severity.WARNING]):
        return 1
    return 0


def cmd_export(args) -> int:
    config, ledgers, general = _load(args)
    if not config.accounts:
        print("No account numbers known yet: fill in 'account' in financial-facts (accounts.toml) "
              "or [accounts] in a config file.", file=sys.stderr)
        return 2
    counts = _print_report(ledgers, general, Severity.INFO if args.verbose else Severity.WARNING)
    if counts[Severity.ERROR] and not args.force:
        print("\nExport cancelled: fix the errors above, or use --force to export the rows that can be posted.")
        return 1

    print()
    written = 0
    for ledger in ledgers:
        if not ledger.configured:
            print(f"Skipped {ledger.file.name} › {ledger.sheet} (not configured as a holding)")
            continue
        before = len(ledger.issues)
        lines = build_lines(ledger, config)
        for issue in ledger.issues[before:]:
            print(f"   {issue.severity.name:<7} {issue.location:<9} {issue.message}")
        # Sanity check: lines without a Modkonto must net to zero per voucher
        open_by_voucher: dict[str, Decimal] = defaultdict(Decimal)
        for ln in lines:
            if ln.contra is None:
                open_by_voucher[ln.voucher] += ln.amount_base
        for voucher, net in open_by_voucher.items():
            if net != 0:
                print(f"   WARNING  Bilag {voucher or '(blank)'}: lines without a Modkonto net to "
                      f"{fmt_amount(net)} instead of 0")
        out = args.output / output_name(ledger)
        write_csv(lines, out, config)
        written += 1
        total = sum((ln.amount_base for ln in lines if ln.contra is not None), Decimal(0))
        print(f"Wrote {out}  ({len(lines)} lines, net effect on bank account {ledger.holding.bank_account}: "
              f"{fmt_amount(-total)} {config.base_currency})")
    if args.report:
        _write_issue_csv(args.report, ledgers, general)
    return 0 if written else 1


def cmd_sample(args) -> int:
    path = build_sample(args.path, errors=not args.clean)
    print(f"Sample workbook written to {path}" + ("" if args.clean else " (contains deliberate errors)"))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="economic-import",
        description="Validate ledger workbooks and convert them to e-conomic daybook import files.",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = p.add_subparsers(dest="command", required=True)

    def common(sp, files=True):
        if files:
            sp.add_argument("files", nargs="+", type=Path, help="Excel workbook(s) (.xlsx)")
        sp.add_argument("-c", "--config", type=Path, help="config TOML (default: ./config.toml if present)")

    sp = sub.add_parser("inspect", help="show how sheets/columns are detected and mapped")
    common(sp)
    sp.set_defaults(func=cmd_inspect)

    sp = sub.add_parser("validate", help="check workbooks and report issues")
    common(sp)
    sp.add_argument("-v", "--verbose", action="store_true", help="also show INFO messages")
    sp.add_argument("--strict", action="store_true", help="exit with code 1 on warnings too")
    sp.add_argument("--report", type=Path, help="also write all issues to this CSV file")
    sp.set_defaults(func=cmd_validate)

    sp = sub.add_parser("export", help="validate, then write e-conomic import CSV per holding")
    common(sp)
    sp.add_argument("-o", "--output", type=Path, default=Path("output"), help="output folder (default: output/)")
    sp.add_argument("--force", action="store_true", help="export even if there are errors")
    sp.add_argument("-v", "--verbose", action="store_true", help="also show INFO messages")
    sp.add_argument("--report", type=Path, help="also write all issues to this CSV file")
    sp.set_defaults(func=cmd_export)

    sp = sub.add_parser("sample", help="generate a sample workbook for trying the tool")
    sp.add_argument("path", type=Path, nargs="?", default=Path("sample.xlsx"))
    sp.add_argument("--clean", action="store_true", help="without deliberate errors")
    sp.set_defaults(func=cmd_sample)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return args.func(args)
    except (ConfigError, FactsError) as exc:
        print(f"Config error: {exc}", file=sys.stderr)
        return 2
