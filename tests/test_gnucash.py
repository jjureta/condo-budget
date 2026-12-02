import datetime as dt
import gzip
import sqlite3
from fractions import Fraction

import pytest

from condo_budget.gnucash import BookError, read_book
from tests.conftest import book_xml


def test_reads_compressed_xml(book_path):
    book = read_book(book_path)
    assert book.accounts["Expenses:Operating Expenses:Insurance"].type == "EXPENSE"
    assert "Root Account" not in book.accounts
    first = book.transactions[0]
    assert first.date == dt.date(2025, 1, 1)
    assert {s.account: s.value for s in first.splits}["Assets:Chequing"] == Fraction(1000)


def test_ignores_scheduled_transaction_templates(book_path):
    book = read_book(book_path)
    assert all(t.description != "Template" for t in book.transactions)


def test_reads_uncompressed_xml(tmp_path):
    path = tmp_path / "plain.gnucash"
    path.write_text(book_xml(), encoding="utf-8")
    assert len(read_book(path).transactions) == 11


def test_reads_sqlite(tmp_path):
    path = tmp_path / "book.gnucash"
    con = sqlite3.connect(path)
    con.executescript(
        """
        CREATE TABLE accounts (guid TEXT, name TEXT, account_type TEXT, parent_guid TEXT);
        CREATE TABLE transactions (guid TEXT, post_date TEXT, description TEXT);
        CREATE TABLE splits (tx_guid TEXT, account_guid TEXT, value_num INT, value_denom INT,
                             memo TEXT);
        INSERT INTO accounts VALUES ('r','Root Account','ROOT',NULL), ('a','Assets','ASSET','r'),
            ('b','Bank','BANK','a'), ('i','Income','INCOME','r');
        INSERT INTO transactions VALUES ('t','2026-03-04 10:59:00','Fees');
        INSERT INTO splits VALUES ('t','b',12345,100,''), ('t','i',-12345,100,'');
        """
    )
    con.commit()
    con.close()
    book = read_book(path)
    assert book.transactions[0].date == dt.date(2026, 3, 4)
    assert book.transactions[0].splits[0].account == "Assets:Bank"
    assert book.transactions[0].splits[0].value == Fraction(12345, 100)


@pytest.mark.parametrize("content", [b"not a book", gzip.compress(b"<x/>")])
def test_rejects_other_files(tmp_path, content):
    path = tmp_path / "bad.gnucash"
    path.write_bytes(content)
    with pytest.raises(BookError):
        read_book(path)
