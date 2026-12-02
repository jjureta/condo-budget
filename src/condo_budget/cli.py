"""Command line: condo-budget BOOK [options]."""

from __future__ import annotations

import argparse
import datetime as dt
import os
import shutil
import sys
import tempfile
from pathlib import Path

from condo_budget import __version__
from condo_budget.config import CONFIG_NAME, ConfigError, load_config
from condo_budget.flows import compute_flows, default_banks, last_actual_month, month_add
from condo_budget.gnucash import BookError, read_book
from condo_budget.workbook import Settings, bank_title, build_workbook, read_overrides


def _month(value: str) -> dt.date:
    try:
        d = dt.date.fromisoformat(value if len(value) > 7 else value + "-01")
    except ValueError as e:
        raise argparse.ArgumentTypeError(f"expected YYYY-MM or YYYY-MM-DD, got {value!r}") from e
    return d.replace(day=1)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="condo-budget",
        description="Build a monthly cash-flow budget workbook (.xlsx) from a GnuCash book.",
    )
    p.add_argument("book", type=Path, help="GnuCash book (.gnucash, XML or SQLite)")
    p.add_argument(
        "--year-start",
        type=_month,
        metavar="YYYY-MM",
        help="first month of the budget year (default: year_start in the config)",
    )
    p.add_argument(
        "--last-actual",
        type=_month,
        metavar="YYYY-MM",
        help="last month shown as actual (default: last complete month with data)",
    )
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        help="workbook to write (default: budget-YYYY-YYYY.xlsx next to the book)",
    )
    p.add_argument(
        "-c",
        "--config",
        type=Path,
        help=f"settings file (default: {CONFIG_NAME} next to the book, if present)",
    )
    p.add_argument(
        "--no-backup",
        action="store_true",
        help="do not keep a copy of the previous workbook in backups/",
    )
    p.add_argument(
        "--force",
        action="store_true",
        help="write even if the workbook looks open in LibreOffice or Excel",
    )
    p.add_argument("--today", type=dt.date.fromisoformat, help=argparse.SUPPRESS)
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def _open_lock(path: Path) -> Path | None:
    for name in (f".~lock.{path.name}#", f"~${path.name}"):
        lock = path.with_name(name)
        if lock.exists():
            return lock
    return None


def run(args: argparse.Namespace) -> int:
    book_path: Path = args.book.expanduser()
    if not book_path.is_file():
        print(f"error: {book_path} not found", file=sys.stderr)
        return 1
    config_path = args.config or book_path.with_name(CONFIG_NAME)
    if args.config and not args.config.is_file():
        print(f"error: {args.config} not found", file=sys.stderr)
        return 1
    cfg = load_config(config_path)

    year_start = args.year_start or cfg.year_start
    if year_start is None:
        print("error: give --year-start, or set year_start in the config", file=sys.stderr)
        return 1
    if args.output:
        output = args.output.expanduser()
    elif cfg.output and not args.year_start:
        output = book_path.with_name(cfg.output)
    else:
        output = book_path.with_name(f"budget-{year_start.year}-{year_start.year + 1}.xlsx")

    lock = _open_lock(output)
    if lock and not args.force:
        print(
            f"error: {output.name} is open ({lock.name} exists). Close it first, or use --force.",
            file=sys.stderr,
        )
        return 1
    if book_path.with_name(book_path.name + ".LCK").exists():
        print("note: GnuCash has this book open; unsaved changes are not included.")

    book = read_book(book_path)
    banks = list(cfg.accounts) or default_banks(book)
    if not banks:
        print("error: no bank accounts found under 'Assets'", file=sys.stderr)
        return 1
    flows = compute_flows(book, banks, {**cfg.labels})
    today = args.today or dt.date.today()
    last_actual = args.last_actual or last_actual_month(flows, today)

    warnings = list(flows.warnings)
    overrides = {}
    if output.exists():
        overrides, w = read_overrides(output, banks, list(flows.categories))
        warnings += w

    settings = Settings(
        year_start=year_start,
        last_actual=last_actual,
        title=cfg.title,
        codes=cfg.accounts,
        source=book_path.name,
        extracted_on=today,
    )
    wb = build_workbook(flows, settings, overrides, cfg.labels)

    output.parent.mkdir(parents=True, exist_ok=True)
    backup = None
    if output.exists() and not args.no_backup:
        backup = output.parent / "backups" / f"{output.stem}-{dt.datetime.now():%Y%m%d-%H%M%S}.xlsx"
        backup.parent.mkdir(exist_ok=True)
        shutil.copy2(output, backup)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=output.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, output)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)

    year_end = month_add(year_start, 11)
    print(f"Wrote {output}")
    print(f"  Budget year: {year_start:%b %Y} – {year_end:%b %Y}")
    if last_actual and last_actual >= year_start:
        print(f"  Actual up to {last_actual:%b %Y}, forecast after.")
    else:
        print("  No actual month in this budget year yet: every month is a forecast.")
    for bank in banks:
        opening = float(flows.balance(bank, year_start))
        line = f"  {bank_title(bank, cfg.accounts):<45} opening {opening:>12,.2f}"
        if last_actual:
            bal = float(flows.balance(bank, month_add(last_actual, 1)))
            line += f"   at end of {last_actual:%b %Y} {bal:>12,.2f}"
        print(line)
    if overrides:
        print(f"  Kept {len(overrides)} override amount(s) from the previous workbook.")
    if backup:
        print(f"  Previous version saved as backups/{backup.name}")
    for w in warnings:
        print(f"warning: {w}")
    return 0


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        return run(args)
    except (BookError, ConfigError, ValueError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 1
