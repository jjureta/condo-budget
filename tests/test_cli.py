import datetime as dt

from openpyxl import load_workbook

from condo_budget.cli import main
from condo_budget.workbook import INPUTS


def run(book_path, *extra):
    return main([str(book_path), "--year-start", "2026-01", "--today", "2026-03-05", *extra])


def test_writes_default_output_name(book_path, capsys):
    assert run(book_path) == 0
    out = book_path.with_name("budget-2026-2027.xlsx")
    assert out.exists()
    text = capsys.readouterr().out
    assert "Actual up to Feb 2026" in text
    assert "Chequing" in text and "1,410.00" in text


def test_rerun_keeps_overrides_and_makes_backup(book_path, capsys):
    run(book_path)
    out = book_path.with_name("budget-2026-2027.xlsx")
    wb = load_workbook(out)
    ws = wb[INPUTS]
    row = next(
        r
        for r in range(1, ws.max_row + 1)
        if ws.cell(r, 2).value == "Income:Condo Fees"
        and ws.cell(r, 5).fill.fgColor.rgb == "00FFFF00"
    )
    ws.cell(row, 10).value = 2093  # Jul 2026
    wb.save(out)

    assert run(book_path) == 0
    assert "Kept 1 override" in capsys.readouterr().out
    assert len(list((out.parent / "backups").iterdir())) == 1
    assert load_workbook(out)[INPUTS].cell(row, 10).value == 2093


def test_refuses_when_workbook_is_open(book_path, capsys):
    run(book_path)
    book_path.with_name(".~lock.budget-2026-2027.xlsx#").write_text("")
    assert run(book_path) == 1
    assert "is open" in capsys.readouterr().err
    assert run(book_path, "--force") == 0


def test_config_file_next_to_book(book_path, capsys):
    book_path.with_name("condo-budget.toml").write_text(
        'year_start = 2025-07-01\ntitle = "Condo"\n'
        '[accounts]\n"Assets:Chequing" = "CHQ"\n'
        '[labels]\n"Income:Condo Fees" = "Condo fees"\n',
        encoding="utf-8",
    )
    assert main([str(book_path), "--today", "2026-03-05"]) == 0
    out = book_path.with_name("budget-2025-2026.xlsx")
    cf = load_workbook(out)["Cash flow"]
    labels = [str(c.value).strip() for c in cf["C"] if c.value]
    assert "Chequing (CHQ)" in labels
    assert labels.count("Opening balance") == 2  # one bank + all accounts
    assert "Condo fees" in labels
    assert cf["C1"].value.startswith("Condo — 1 July 2025")


def test_needs_a_year_start(book_path, capsys):
    assert main([str(book_path)]) == 1
    assert "--year-start" in capsys.readouterr().err


def test_missing_book(tmp_path, capsys):
    assert main([str(tmp_path / "nope.gnucash"), "--year-start", "2026-01"]) == 1


def test_today_default_is_used(book_path):
    assert dt.date.today()  # smoke: the hidden --today flag is optional
    assert main([str(book_path), "--year-start", "2026-01"]) == 0
