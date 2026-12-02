"""Turn a GnuCash book into monthly money flows per bank account and category."""

from __future__ import annotations

import datetime as dt
from collections import defaultdict
from dataclasses import dataclass, field
from fractions import Fraction

from condo_budget.gnucash import Book

BANK_TYPES = {"BANK", "CASH", "ASSET"}
TRANSFER_FROM = "Transfer from:"
TRANSFER_TO = "Transfer to:"
MULTI = "Split across several bank accounts"
SUSPECT_PREFIXES = ("Imbalance", "Orphan")
SUSPECT_NAMES = ("Unresolved",)


def month_add(d: dt.date, n: int) -> dt.date:
    """First day of the month n months after d's month."""
    m = d.year * 12 + d.month - 1 + n
    return dt.date(m // 12, m % 12 + 1, 1)


def month_of(d: dt.date) -> dt.date:
    return d.replace(day=1)


@dataclass(frozen=True)
class Category:
    key: str  # full GnuCash account name, or "Transfer to:<bank>" / "Transfer from:<bank>"
    label: str
    group: str  # "in", "out" or "other" (row group on the Cash flow sheet)
    section: str  # heading on the "Vs last year" sheet; "" = left out (transfers)


@dataclass
class Flows:
    banks: list[str]
    # (bank, category key, first day of month) -> amount; money in > 0, money out < 0
    amounts: dict[tuple[str, str, dt.date], Fraction] = field(default_factory=dict)
    categories: dict[str, Category] = field(default_factory=dict)
    first_month: dt.date | None = None
    last_month: dt.date | None = None
    warnings: list[str] = field(default_factory=list)

    def balance(self, bank: str, before: dt.date) -> Fraction:
        """Balance of a bank account from all flows in months before `before`."""
        return sum(
            (v for (b, _, m), v in self.amounts.items() if b == bank and m < before), Fraction(0)
        )

    def months(self) -> list[dt.date]:
        if self.first_month is None:
            return []
        out, m = [], self.first_month
        while m <= self.last_month:
            out.append(m)
            m = month_add(m, 1)
        return out


def default_banks(book: Book) -> list[str]:
    """Asset accounts under "Assets" that hold transactions, in name order."""
    used = {s.account for t in book.transactions for s in t.splits if s.value}
    return sorted(
        a.name
        for a in book.accounts.values()
        if a.type in BANK_TYPES and a.name.startswith("Assets:") and a.name in used
    )


def _short(name: str) -> str:
    return name.split(":", 1)[1] if ":" in name else name


def _category(book: Book, key: str, labels: dict[str, str]) -> Category:
    if key.startswith((TRANSFER_FROM, TRANSFER_TO)):
        prefix = TRANSFER_FROM if key.startswith(TRANSFER_FROM) else TRANSFER_TO
        bank = key[len(prefix) :]
        label = labels.get(bank, _short(bank))
        return Category(
            key, f"{prefix[:-1]} {label}", "in" if prefix == TRANSFER_FROM else "out", ""
        )
    if key == MULTI:
        return Category(key, MULTI, "other", "Other")
    acc = book.accounts.get(key)
    typ = acc.type if acc else ""
    label = labels.get(key, _short(key))
    if typ == "INCOME":
        return Category(key, label, "in", "Income")
    if typ == "EXPENSE":
        parts = key.split(":")
        return Category(key, label, "out", parts[1] if len(parts) > 2 else parts[0])
    if typ == "EQUITY":  # opening balances: not income, not expense
        return Category(key, label, "other", "")
    return Category(key, label, "other", "Other")


def compute_flows(book: Book, banks: list[str], labels: dict[str, str] | None = None) -> Flows:
    """Monthly flows for each bank account, from the bank account's point of view."""
    labels = labels or {}
    missing = [b for b in banks if b not in book.accounts]
    if missing:
        raise ValueError(f"account(s) not in the GnuCash book: {', '.join(missing)}")
    bankset = set(banks)
    flows = Flows(banks=list(banks))
    amounts: dict[tuple[str, str, dt.date], Fraction] = defaultdict(Fraction)

    for t in book.transactions:
        bank_splits = [s for s in t.splits if s.account in bankset]
        others = [s for s in t.splits if s.account not in bankset]
        if not bank_splits or not any(s.value for s in bank_splits):
            continue
        m = month_of(t.date)
        if len(bank_splits) == 1:
            bank = bank_splits[0].account
            for s in others:
                amounts[(bank, s.account, m)] -= s.value
        elif len(bank_splits) == 2 and not others:
            a, b = bank_splits
            for this, other in ((a, b), (b, a)):
                prefix = TRANSFER_FROM if this.value > 0 else TRANSFER_TO
                amounts[(this.account, prefix + other.account, m)] += this.value
        else:
            for s in bank_splits:
                amounts[(s.account, MULTI, m)] += s.value
            flows.warnings.append(
                f"{t.date} {t.description!r}: split across several bank accounts; "
                f"shown as '{MULTI}'."
            )

    flows.amounts = {k: v for k, v in amounts.items() if v}
    for _, key, _ in flows.amounts:
        if key not in flows.categories:
            flows.categories[key] = _category(book, key, labels)
    months = [m for _, _, m in flows.amounts]
    if months:
        flows.first_month, flows.last_month = min(months), max(months)

    suspect: dict[str, set[dt.date]] = defaultdict(set)
    for _, key, m in flows.amounts:
        leaf = key.rsplit(":", 1)[-1]
        if key.startswith(SUSPECT_PREFIXES) or leaf in SUSPECT_NAMES:
            suspect[key].add(m)
    for key, ms in sorted(suspect.items()):
        when = ", ".join(m.strftime("%Y-%m") for m in sorted(ms))
        flows.warnings.append(f"amounts booked to '{key}' in {when}: recategorise them in GnuCash.")
    return flows


def last_actual_month(flows: Flows, today: dt.date) -> dt.date | None:
    """Last month with data, but never the current (unfinished) month."""
    if flows.last_month is None:
        return None
    return min(flows.last_month, month_add(today, -1))
