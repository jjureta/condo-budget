import datetime as dt

import pytest
from openpyxl import load_workbook

from condo_budget.flows import compute_flows, default_banks
from condo_budget.gnucash import read_book
from condo_budget.workbook import (
    CASH_FLOW,
    DATA,
    INPUTS,
    VS,
    Settings,
    build_workbook,
    read_overrides,
)

CHQ, SAV = "Assets:Chequing", "Assets:Savings"
FEES = "Income:Condo Fees"
D = dt.date


@pytest.fixture
def flows(book_path):
    book = read_book(book_path)
    return compute_flows(book, default_banks(book))


def settings(**kw):
    base = dict(year_start=D(2026, 1, 1), last_actual=D(2026, 2, 1), codes={CHQ: "CHQ"})
    return Settings(**{**base, **kw})


def labels_in(ws, column=3):
    return [
        str(ws.cell(r, column).value).strip()
        for r in range(1, ws.max_row + 1)
        if ws.cell(r, column).value
    ]


def test_sheets_and_print_setup(flows):
    wb = build_workbook(flows, settings())
    assert wb.sheetnames == [CASH_FLOW, INPUTS, VS, DATA]
    cf = wb[CASH_FLOW]
    assert cf.page_setup.orientation == "landscape"
    assert cf.sheet_properties.pageSetUpPr.fitToPage
    assert cf["C1"].value.startswith("Budget and cash flow — 1 January 2026 to 31 December 2026")


def test_cash_flow_layout(flows):
    cf = build_workbook(flows, settings())[CASH_FLOW]
    text = labels_in(cf)
    assert "Chequing (CHQ)" in text and "Savings" in text
    assert text.count("Opening balance") == 3  # two banks + all accounts
    assert "Transfer to Savings" in text and "Transfer from Chequing" in text
    # Opening balances (equity) only before the year: no row for them.
    assert "Opening Balances" not in text
    assert "Check: Feb 2026 closing vs GnuCash" in text


def test_status_row_uses_last_actual_setting(flows):
    wb = build_workbook(flows, settings())
    assert wb[CASH_FLOW]["D5"].value == '=IF(D$4<=\'Forecast inputs\'!$C$6,"Actual","Forecast")'
    assert wb[INPUTS]["C6"].value == D(2026, 2, 1)


def test_data_sheet_values(flows):
    da = build_workbook(flows, settings())[DATA]
    rows = {(da.cell(r, 1).value, da.cell(r, 2).value): r for r in range(5, da.max_row + 1)}
    r = rows[(CHQ, FEES)]
    months = [da.cell(4, c).value for c in range(4, da.max_column + 1)]
    assert da.cell(r, 4 + months.index(D(2026, 2, 1))).value == 210


def test_check_row_compares_with_gnucash_balance(flows):
    cf = build_workbook(flows, settings())[CASH_FLOW]
    checks = [
        cf.cell(r, 4).value
        for r in range(1, cf.max_row + 1)
        if "difference (should be 0)" in str(cf.cell(r, 3).value)
    ]
    assert len(checks) == 2
    assert checks[0].endswith("-1410.0,2)")  # Chequing balance at end of Feb 2026


def test_no_check_row_before_year_starts(flows):
    cf = build_workbook(flows, settings(year_start=D(2027, 1, 1)))[CASH_FLOW]
    assert not any("Check:" in t for t in labels_in(cf))


def test_overrides_round_trip(flows, tmp_path):
    path = tmp_path / "budget.xlsx"
    ov = {(CHQ, FEES, D(2026, 6, 1)): 2093, (CHQ, FEES, D(2026, 7, 1)): 2093}
    build_workbook(flows, settings(), ov).save(path)
    read, warnings = read_overrides(path, flows.banks, list(flows.categories))
    assert read == ov and warnings == []


def test_overrides_match_old_short_names(flows, tmp_path):
    path = tmp_path / "budget.xlsx"
    build_workbook(flows, settings(), {(CHQ, FEES, D(2026, 6, 1)): 5}).save(path)
    wb = load_workbook(path)
    ws = wb[INPUTS]
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 2).value == FEES and ws.cell(r, 9).value == 5:
            ws.cell(r, 1).value, ws.cell(r, 2).value = "Chequing", "Condo Fees"
    wb.save(path)
    read, _ = read_overrides(path, flows.banks, list(flows.categories))
    assert read == {(CHQ, FEES, D(2026, 6, 1)): 5}


def test_unknown_override_is_reported(flows, tmp_path):
    path = tmp_path / "budget.xlsx"
    build_workbook(flows, settings(), {(CHQ, FEES, D(2026, 6, 1)): 5}).save(path)
    read, warnings = read_overrides(path, flows.banks, ["Income:Other"])
    assert read == {} and "dropped" in warnings[0]


def test_vs_last_year_sections(flows):
    vs = build_workbook(flows, settings())[VS]
    text = labels_in(vs, 2)
    assert text.index("Income") < text.index("Operating Expenses")
    assert "Transfer to Savings" not in text
    assert vs["C4"].value == "Last year Jan–Feb 2025" and vs["D4"].value == "This year Jan–Feb 2026"
