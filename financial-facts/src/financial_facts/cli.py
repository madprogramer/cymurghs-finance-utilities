"""`financial-facts` – check the facts and show what is still missing."""

from __future__ import annotations

import argparse
import sys

from .facts import FactsError, load_facts


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="financial-facts", description="Check and show the shared financial facts.")
    p.add_argument("--dir", help="facts directory (default: $FINANCIAL_FACTS_DIR or the built-in facts/)")
    args = p.parse_args(argv)
    try:
        facts = load_facts(args.dir)
    except FactsError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    todo = []
    print(f"Facts: {facts.source}\nBase currency: {facts.base_currency}\n\nCategories:")
    for cat in facts.categories.values():
        print(f"  {cat.name:<28} {str(cat.account or '—'):>6}  {'/'.join(d.capitalize() for d in cat.directions):<7} "
              f"{cat.description}")
        if cat.account is None:
            todo.append(f"account for category '{cat.name}'")
    print("\nHoldings:")
    for h in facts.holdings:
        print(f"  {h.name:<20} sheet '{h.sheet}'  {h.currency}  bank account {h.bank_account or '—'}  "
              f"rate {h.rate_quote}")
        if h.bank_account is None:
            todo.append(f"bank_account for holding '{h.name}'")
    print("\nWise balance IDs: " + (", ".join(f"{i} -> {n}" for i, n in facts.wise.accounts.items()) or "none"))
    print("Wise currency fallback: " + (", ".join(f"{c} -> {n}" for c, n in facts.wise.balances.items()) or "none"))
    if not facts.wise.accounts:
        todo.append("[wise.accounts]: map each Wise balance ID (from the statement file names) to a holding")
    print(f"Wise rules: {len(facts.wise.rules)}")
    if todo:
        print(f"\nStill missing ({len(todo)}):")
        for t in todo:
            print(f"  - {t}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
