# condo-budget

Builds a monthly **cash-flow budget workbook** (`.xlsx`) from a GnuCash book:
opening balance, money in and out by category, and closing balance for each bank
account, month by month. Past months show GnuCash actuals; later months show a
forecast based on the same month last year, which you can override.

It reads the `.gnucash` file directly (compressed XML, plain XML or SQLite) and never
modifies it. Re-running it gives the same workbook from the same data, and keeps the
forecast amounts you typed.

## Install

Needs Python 3.11+.

```bash
make install            # into .venv/
.venv/bin/condo-budget --help
```

To run it from anywhere, link it into a folder on your `PATH`:

```bash
ln -s ~/Projects/condo-budget/.venv/bin/condo-budget ~/.local/bin/condo-budget
```

## Monthly use

1. Import the month's statements into GnuCash and **save** the book.
2. Close the workbook if it is open in LibreOffice or Excel.
3. Run:

   ```bash
   condo-budget ~/Documents/Condominium/Budget/condominium.gnucash
   ```

The month that just ended switches from forecast to actual on its own: months up to
the last complete month with transactions are actual (never the current month; use
`--last-actual YYYY-MM` to choose).

The previous workbook is copied to `backups/` before it is replaced.

### Warnings

The run ends with warnings when something in GnuCash needs attention:

- amounts in **Unresolved**, **Imbalance-…** or **Orphan-…** accounts (usually an
  import that was not categorised, or a transfer between your own accounts booked twice);
- a transaction split across several bank accounts plus another category;
- a forecast amount you typed that no longer matches an account or category.

The *Cash flow* sheet also has a check row comparing each account's closing balance
for the last actual month with the GnuCash balance. It should show 0.

## A new budget year

```bash
condo-budget condominium.gnucash --year-start 2027-06
```

This writes `budget-2027-2028.xlsx` and leaves the previous year's workbook alone.
To make it the default, change `year_start` in `condo-budget.toml`.

## Settings

`condo-budget.toml` next to the book (or `--config PATH`) sets the budget year, the
title, which bank accounts to show (with their codes) and display names for
categories. See [condo-budget.example.toml](condo-budget.example.toml).

## The workbook

| Sheet | Contents |
|---|---|
| **Cash flow** | One block per bank account (opening balance, money in, money out, net, closing balance) and a total for all accounts. Forecast months are shaded. Prints on one landscape page. |
| **Forecast inputs** | Block 1: same month last year, from GnuCash. Block 2 (yellow): your amounts, which replace block 1 for that month. Leave a cell empty to use last year; type 0 to forecast nothing. Money out is negative. |
| **Vs last year** | All accounts combined, by category: year to date and the full-year budget against last year. |
| **GnuCash data** | The monthly amounts read from the book. Do not edit: re-run the tool. |

Everything is calculated with formulas, so changing a forecast amount updates the
balances straight away. Your entries in block 2 are kept when the tool runs again;
anything else you change in the workbook is overwritten.

Transfers between your own accounts appear in both accounts (out of one, into the
other) and cancel out in the all-accounts total.

## Printing the Cash flow sheet (LibreOffice)

**File → Export as → Export as PDF…**, then under *Range* choose
**Selection/Selected sheet(s)**. The sheet is already set to landscape, one page.

## Development

```bash
make dev     # editable install with test tools
make test
make lint
```

The tests build a small synthetic GnuCash book on the fly; no real financial data is
stored in this repository (`.gitignore` blocks `.gnucash`, `.xlsx`, `.csv` and `.pdf`).
