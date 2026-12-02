import datetime as dt
from fractions import Fraction

import pytest

from condo_budget.flows import (
    MULTI,
    compute_flows,
    default_banks,
    last_actual_month,
    month_add,
)
from condo_budget.gnucash import Book, Split, Transaction, read_book

CHQ, SAV = "Assets:Chequing", "Assets:Savings"
D = dt.date


@pytest.fixture
def flows(book_path):
    book = read_book(book_path)
    return compute_flows(book, default_banks(book), {"Income:Condo Fees": "Condo fees"})


def test_month_add():
    assert month_add(D(2026, 11, 15), 2) == D(2027, 1, 1)
    assert month_add(D(2026, 1, 1), -12) == D(2025, 1, 1)


def test_default_banks(book_path):
    assert default_banks(read_book(book_path)) == [CHQ, SAV]


def test_income_and_expense_signs(flows):
    assert flows.amounts[(CHQ, "Income:Condo Fees", D(2025, 2, 1))] == 200
    assert flows.amounts[(CHQ, "Expenses:Operating Expenses:Insurance", D(2025, 2, 1))] == -50


def test_transfer_between_own_accounts_shows_on_both_sides(flows):
    assert flows.amounts[(CHQ, "Transfer to:" + SAV, D(2026, 2, 1))] == -300
    assert flows.amounts[(SAV, "Transfer from:" + CHQ, D(2026, 2, 1))] == 300
    assert flows.categories["Transfer to:" + SAV].group == "out"
    assert flows.categories["Transfer from:" + CHQ].section == ""


def test_categories(flows):
    fees = flows.categories["Income:Condo Fees"]
    assert (fees.label, fees.group, fees.section) == ("Condo fees", "in", "Income")
    ins = flows.categories["Expenses:Operating Expenses:Insurance"]
    assert (ins.label, ins.group, ins.section) == (
        "Operating Expenses:Insurance",
        "out",
        "Operating Expenses",
    )
    assert flows.categories["Equity:Opening Balances"].section == ""


def test_balances(flows):
    assert flows.balance(CHQ, D(2026, 1, 1)) == Fraction(1000 + 200 - 50 + 200)
    assert flows.balance(CHQ, D(2026, 3, 1)) == Fraction(1350 + 210 - 60 - 300 + 210)
    assert flows.balance(SAV, D(2026, 3, 1)) == Fraction(50000 + 12 + 30000 + 7, 100)


def test_month_range(flows):
    assert flows.first_month == D(2025, 1, 1)
    assert flows.last_month == D(2026, 2, 1)
    assert len(flows.months()) == 14


def test_last_actual_never_current_month(flows):
    assert last_actual_month(flows, D(2026, 2, 20)) == D(2026, 1, 1)
    assert last_actual_month(flows, D(2026, 6, 1)) == D(2026, 2, 1)


def _book(*txns):
    from condo_budget.gnucash import Account

    names = {
        CHQ: "BANK",
        SAV: "BANK",
        "Expenses:Operating Expenses:Unresolved": "EXPENSE",
        "Imbalance-CAD": "BANK",
        "Expenses:Fees": "EXPENSE",
    }
    return Book({n: Account(n, t) for n, t in names.items()}, list(txns))


def test_warns_about_unresolved_and_imbalance():
    book = _book(
        Transaction(
            D(2026, 8, 31),
            "x",
            (
                Split(CHQ, Fraction(4, 100)),
                Split("Expenses:Operating Expenses:Unresolved", Fraction(-4, 100)),
            ),
        ),
        Transaction(
            D(2026, 11, 30),
            "y",
            (Split(CHQ, Fraction(194, 100)), Split("Imbalance-CAD", Fraction(-194, 100))),
        ),
    )
    flows = compute_flows(book, [CHQ, SAV])
    text = "\n".join(flows.warnings)
    assert "Unresolved' in 2026-08" in text
    assert "Imbalance-CAD' in 2026-11" in text


def test_transfer_with_fee_is_flagged():
    book = _book(
        Transaction(
            D(2026, 5, 1),
            "transfer + fee",
            (
                Split(CHQ, Fraction(-101)),
                Split(SAV, Fraction(100)),
                Split("Expenses:Fees", Fraction(1)),
            ),
        )
    )
    flows = compute_flows(book, [CHQ, SAV])
    assert flows.amounts[(CHQ, MULTI, D(2026, 5, 1))] == -101
    assert flows.warnings


def test_unknown_bank_is_an_error(book_path):
    with pytest.raises(ValueError, match="Assets:Nope"):
        compute_flows(read_book(book_path), ["Assets:Nope"])
