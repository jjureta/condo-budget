"""A small synthetic GnuCash book, written on the fly (no real financial data in the repo)."""

from __future__ import annotations

import gzip
import itertools
from pathlib import Path

import pytest

ACCOUNTS = [
    # (name, type, parent)
    ("Root Account", "ROOT", None),
    ("Assets", "ASSET", "Root Account"),
    ("Chequing", "BANK", "Assets"),
    ("Savings", "BANK", "Assets"),
    ("Equity", "EQUITY", "Root Account"),
    ("Opening Balances", "EQUITY", "Equity"),
    ("Income", "INCOME", "Root Account"),
    ("Condo Fees", "INCOME", "Income"),
    ("Interest Income", "INCOME", "Income"),
    ("Expenses", "EXPENSE", "Root Account"),
    ("Operating Expenses", "EXPENSE", "Expenses"),
    ("Insurance", "EXPENSE", "Operating Expenses"),
    ("Unresolved", "EXPENSE", "Operating Expenses"),
]

# (date, description, [(account full name, value in cents)])
TRANSACTIONS = [
    ("2025-01-01", "Opening", [("Assets:Chequing", 100000), ("Equity:Opening Balances", -100000)]),
    ("2025-01-01", "Opening", [("Assets:Savings", 50000), ("Equity:Opening Balances", -50000)]),
    ("2025-02-15", "Fees", [("Assets:Chequing", 20000), ("Income:Condo Fees", -20000)]),
    (
        "2025-02-20",
        "Insurance",
        [("Expenses:Operating Expenses:Insurance", 5000), ("Assets:Chequing", -5000)],
    ),
    ("2025-03-15", "Fees", [("Assets:Chequing", 20000), ("Income:Condo Fees", -20000)]),
    ("2025-03-31", "Interest", [("Assets:Savings", 12), ("Income:Interest Income", -12)]),
    ("2026-01-15", "Fees", [("Assets:Chequing", 21000), ("Income:Condo Fees", -21000)]),
    (
        "2026-01-20",
        "Insurance",
        [("Expenses:Operating Expenses:Insurance", 6000), ("Assets:Chequing", -6000)],
    ),
    ("2026-02-10", "To savings", [("Assets:Chequing", -30000), ("Assets:Savings", 30000)]),
    ("2026-02-15", "Fees", [("Assets:Chequing", 21000), ("Income:Condo Fees", -21000)]),
    ("2026-02-28", "Interest", [("Assets:Savings", 7), ("Income:Interest Income", -7)]),
]


_COUNTER = itertools.count(1)


def _guid() -> str:
    return f"{next(_COUNTER):032x}"


def book_xml(accounts=ACCOUNTS, transactions=TRANSACTIONS, template=True) -> str:
    guids, full = {}, {}
    acc_xml = []
    for name, typ, parent in accounts:
        guids[name] = _guid()
        full_name = name if parent in (None, "Root Account") else f"{full[parent]}:{name}"
        full[name] = full_name if typ != "ROOT" else name
        p = f'<act:parent type="guid">{guids[parent]}</act:parent>' if parent else ""
        acc_xml.append(
            f'<gnc:account version="2.0.0"><act:name>{name}</act:name>'
            f'<act:id type="guid">{guids[name]}</act:id><act:type>{typ}</act:type>{p}'
            "</gnc:account>"
        )
    by_full = {full[n]: guids[n] for n, _, _ in accounts}

    def txn(date, desc, splits) -> str:
        sp = "".join(
            f'<trn:split><split:id type="guid">{_guid()}</split:id>'
            f"<split:value>{cents}/100</split:value><split:quantity>{cents}/100</split:quantity>"
            f'<split:account type="guid">{by_full[acc]}</split:account></trn:split>'
            for acc, cents in splits
        )
        return (
            f'<gnc:transaction version="2.0.0"><trn:id type="guid">{_guid()}</trn:id>'
            f"<trn:date-posted><ts:date>{date} 10:59:00 +0000</ts:date></trn:date-posted>"
            f"<trn:description>{desc}</trn:description><trn:splits>{sp}</trn:splits>"
            "</gnc:transaction>"
        )

    # A scheduled-transaction template that must be ignored.
    tmpl = (
        "<gnc:template-transactions>"
        + txn(
            "2030-01-01", "Template", [("Assets:Chequing", 999900), ("Income:Condo Fees", -999900)]
        )
        + "</gnc:template-transactions>"
        if template
        else ""
    )
    return (
        '<?xml version="1.0" encoding="utf-8" ?>\n'
        '<gnc-v2 xmlns:gnc="http://www.gnucash.org/XML/gnc" '
        'xmlns:act="http://www.gnucash.org/XML/act" xmlns:trn="http://www.gnucash.org/XML/trn" '
        'xmlns:split="http://www.gnucash.org/XML/split" xmlns:ts="http://www.gnucash.org/XML/ts">'
        '<gnc:count-data cd:type="book" xmlns:cd="http://www.gnucash.org/XML/cd">1</gnc:count-data>'
        '<gnc:book version="2.0.0">'
        + "".join(acc_xml)
        + "".join(txn(*t) for t in transactions)
        + tmpl
        + "</gnc:book></gnc-v2>"
    )


@pytest.fixture
def book_path(tmp_path: Path) -> Path:
    path = tmp_path / "test.gnucash"
    path.write_bytes(gzip.compress(book_xml().encode()))
    return path
