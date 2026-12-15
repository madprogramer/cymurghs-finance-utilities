from __future__ import annotations

from financial_facts import Facts

from .models import WiseTransaction


def categorize(tx: WiseTransaction, facts: Facts) -> str | None:
    """Category (sheet column) for a Wise transaction, or None if it needs manual review."""
    wise = facts.wise
    if tx.kind == "fee":
        return wise.fee_category
    if tx.kind == "conversion":
        return wise.conversion_category
    text = tx.search_text
    for rule in wise.rules:
        if rule.direction and rule.direction != tx.direction:
            continue
        if rule.pattern.search(text):
            return rule.category
    return None
