"""Read accounts and transactions from a GnuCash book (XML, compressed or not, or SQLite)."""

from __future__ import annotations

import datetime as dt
import gzip
import sqlite3
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from fractions import Fraction
from pathlib import Path

NS = {
    "gnc": "http://www.gnucash.org/XML/gnc",
    "act": "http://www.gnucash.org/XML/act",
    "trn": "http://www.gnucash.org/XML/trn",
    "split": "http://www.gnucash.org/XML/split",
    "ts": "http://www.gnucash.org/XML/ts",
}


class BookError(Exception):
    """The file is not a GnuCash book this tool can read."""


@dataclass(frozen=True)
class Account:
    name: str  # full name, e.g. "Expenses:Operating Expenses:Insurance"
    type: str  # GnuCash account type: BANK, INCOME, EXPENSE, EQUITY, ...


@dataclass(frozen=True)
class Split:
    account: str  # full account name
    value: Fraction  # in the transaction currency; positive = debit
    memo: str = ""


@dataclass(frozen=True)
class Transaction:
    date: dt.date
    description: str
    splits: tuple[Split, ...]


@dataclass
class Book:
    accounts: dict[str, Account] = field(default_factory=dict)  # keyed by full name
    transactions: list[Transaction] = field(default_factory=list)


def _full_names(raw: dict[str, tuple[str, str, str | None]]) -> dict[str, str]:
    """Map account guid -> full colon-separated name, leaving out the root account."""
    names: dict[str, str] = {}

    def full(guid: str) -> str:
        if guid not in names:
            name, _, parent = raw[guid]
            if parent is None or raw[parent][1] == "ROOT":
                names[guid] = name
            else:
                names[guid] = f"{full(parent)}:{name}"
        return names[guid]

    for guid, (_, typ, _) in raw.items():
        if typ != "ROOT":
            full(guid)
    return names


def _book(raw_accounts, raw_txns) -> Book:
    names = _full_names(raw_accounts)
    book = Book()
    for guid, name in names.items():
        book.accounts[name] = Account(name, raw_accounts[guid][1])
    for date, desc, splits in raw_txns:
        book.transactions.append(
            Transaction(
                date,
                desc or "",
                tuple(Split(names[g], v, m or "") for g, v, m in splits if g in names),
            )
        )
    book.transactions.sort(key=lambda t: t.date)
    return book


def _text(el, path: str) -> str | None:
    found = el.find(path, NS)
    return found.text if found is not None else None


def _read_xml(data: bytes) -> Book:
    try:
        root = ET.fromstring(data)
    except ET.ParseError as e:
        raise BookError(f"not a GnuCash XML file: {e}") from e
    book_el = root.find("gnc:book", NS)
    if book_el is None:
        raise BookError("no <gnc:book> element found")
    # Only direct children of the book: scheduled-transaction templates live elsewhere.
    raw_accounts = {}
    for a in book_el.findall("gnc:account", NS):
        raw_accounts[_text(a, "act:id")] = (
            _text(a, "act:name") or "",
            _text(a, "act:type") or "",
            _text(a, "act:parent"),
        )
    raw_txns = []
    for t in book_el.findall("gnc:transaction", NS):
        date = dt.date.fromisoformat(_text(t, "trn:date-posted/ts:date")[:10])
        splits = []
        for s in t.findall("trn:splits/trn:split", NS):
            num, den = _text(s, "split:value").split("/")
            splits.append(
                (_text(s, "split:account"), Fraction(int(num), int(den)), _text(s, "split:memo"))
            )
        raw_txns.append((date, _text(t, "trn:description"), splits))
    return _book(raw_accounts, raw_txns)


def _read_sqlite(path: Path) -> Book:
    con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
    try:
        raw_accounts = {
            g: (n, t, p)
            for g, n, t, p in con.execute(
                "SELECT guid, name, account_type, parent_guid FROM accounts"
            )
        }
        splits: dict[str, list] = {}
        for tx, acc, num, den, memo in con.execute(
            "SELECT tx_guid, account_guid, value_num, value_denom, memo FROM splits"
        ):
            splits.setdefault(tx, []).append((acc, Fraction(num, den), memo))
        raw_txns = [
            (dt.date.fromisoformat(str(post_date)[:10]), desc, splits.get(guid, []))
            for guid, post_date, desc in con.execute(
                "SELECT guid, post_date, description FROM transactions"
            )
        ]
    except sqlite3.DatabaseError as e:
        raise BookError(f"not a GnuCash SQLite book: {e}") from e
    finally:
        con.close()
    return _book(raw_accounts, raw_txns)


def read_book(path: str | Path) -> Book:
    """Read a GnuCash book. The file is opened read-only and never modified."""
    path = Path(path)
    with path.open("rb") as f:
        head = f.read(16)
    if head.startswith(b"SQLite format 3"):
        return _read_sqlite(path)
    data = path.read_bytes()
    if head.startswith(b"\x1f\x8b"):
        data = gzip.decompress(data)
    return _read_xml(data)
