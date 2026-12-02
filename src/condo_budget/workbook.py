"""Write the budget workbook: Cash flow, Forecast inputs, Vs last year, GnuCash data."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.workbook.properties import CalcProperties

from condo_budget.flows import Category, Flows, month_add

CASH_FLOW = "Cash flow"
INPUTS = "Forecast inputs"
VS = "Vs last year"
DATA = "GnuCash data"
NM = 12  # months in a budget year
C0 = 4  # first month column (D)
BLOCK2_TITLE = "Block 2 — Override (optional input)"

FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_ITALIC_BOLD = Font(name=FONT, size=10, bold=True, italic=True)
F_TITLE = Font(name=FONT, size=14, bold=True)
F_NOTE = Font(name=FONT, size=9, italic=True, color="666666")
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_ACCOUNT = Font(name=FONT, size=11, bold=True, color="1F3864")
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
FILL_ACCOUNT = PatternFill("solid", fgColor="D9E1F2")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")
FILL_FORECAST = PatternFill("solid", fgColor="FFF2CC")
FILL_PAST = PatternFill("solid", fgColor="E7E6E6")
NO_FILL = PatternFill()
NUM = '#,##0.00;(#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
MON = "mmm yyyy"
THIN = Side(style="thin", color="808080")
TOP = Border(top=THIN)
DOUBLE = Border(top=THIN, bottom=Side(style="double", color="808080"))

START = f"'{INPUTS}'!$C$5"
LAST_ACTUAL = f"'{INPUTS}'!$C$6"


@dataclass
class Settings:
    year_start: dt.date
    last_actual: dt.date | None
    title: str = "Budget and cash flow"
    codes: dict[str, str] = field(default_factory=dict)  # bank -> short code
    source: str = ""  # book file name, for notes
    extracted_on: dt.date | None = None


Overrides = dict[tuple[str, str, dt.date], object]


def short(name: str) -> str:
    return name.split(":", 1)[1] if ":" in name else name


def bank_title(bank: str, codes: dict[str, str]) -> str:
    code = codes.get(bank)
    return f"{short(bank)} ({code})" if code else short(bank)


def _period(a: dt.date, b: dt.date) -> str:
    if a.year == b.year:
        return f"{a:%b}–{b:%b %Y}"
    return f"{a:%b %Y}–{b:%b %Y}"


# --------------------------------------------------------------------------- overrides


def read_overrides(path: Path, banks: list[str], keys: list[str]) -> tuple[Overrides, list[str]]:
    """Read the yellow override cells of an existing workbook, so a rebuild keeps them."""
    warnings: list[str] = []
    wb = load_workbook(path)
    if INPUTS not in wb.sheetnames:
        return {}, [f"{path.name}: no '{INPUTS}' sheet, no overrides carried over."]
    ws = wb[INPUTS]
    start = ws["C5"].value
    if isinstance(start, dt.datetime):
        start = start.date()
    title_row = next(
        (
            r
            for r in range(1, ws.max_row + 1)
            if str(ws.cell(r, 1).value or "").startswith("Block 2")
        ),
        None,
    )
    if not isinstance(start, dt.date) or title_row is None:
        return {}, [f"{path.name}: override block not found, no overrides carried over."]
    header = title_row + 1
    ncols = 0
    while ws.cell(header, C0 + ncols).value not in (None, "Year total"):
        ncols += 1

    def match(value: str, candidates: list[str]) -> str | None:
        if value in candidates:
            return value
        hits = [c for c in candidates if c.endswith(":" + value) or short(c) == value]
        return hits[0] if len(hits) == 1 else None

    out: Overrides = {}
    r = header + 1
    while ws.cell(r, 1).value:
        a, k = str(ws.cell(r, 1).value), str(ws.cell(r, 2).value or "")
        cells = [(i, ws.cell(r, C0 + i).value) for i in range(ncols)]
        cells = [(i, v) for i, v in cells if v not in (None, "")]
        if cells:
            bank, key = match(a, banks), match(k, keys)
            if bank is None or key is None:
                warnings.append(
                    f"override for '{a}' / '{k}' dropped: no such account or category any more."
                )
            else:
                for i, v in cells:
                    out[(bank, key, month_add(start, i))] = v
        r += 1
    return out, warnings


# --------------------------------------------------------------------------- helpers


def _head(ws, row: int, c: int, value, fmt: str | None = None):
    x = ws.cell(row, c, value)
    x.font, x.fill = F_HEAD, FILL_HEAD
    if fmt:
        x.number_format = fmt
        x.alignment = Alignment(horizontal="center")
    return x


def _style_row(ws, row: int, first: int, last: int, font, fill=NO_FILL, border=None, fmt=None):
    for c in range(first, last + 1):
        x = ws.cell(row, c)
        x.font, x.fill = font, fill
        if border:
            x.border = border
        if fmt and c >= C0:
            x.number_format = fmt


def _month_headers(ws, row: int, first_label: str = "Category"):
    for c, h in enumerate(["Account", "Category (GnuCash)", first_label], 1):
        _head(ws, row, c, h)
    for i in range(NM):
        _head(ws, row, C0 + i, f"=EDATE({START},{i})", MON)
    _head(ws, row, C0 + NM, "Year total")


def _order(categories: dict[str, Category], labels: dict[str, str]):
    label_order = {k: i for i, k in enumerate(labels)}
    groups = {"in": 0, "out": 1, "other": 2}

    def key(k: str):
        c = categories[k]
        return (groups[c.group], label_order.get(k, len(label_order)), c.label.lower())

    return key


# --------------------------------------------------------------------------- build


def build_workbook(
    flows: Flows,
    settings: Settings,
    overrides: Overrides | None = None,
    labels: dict[str, str] | None = None,
) -> Workbook:
    overrides = overrides or {}
    order = _order(flows.categories, labels or {})
    ys = settings.year_start
    window_lo, window_hi = month_add(ys, -12), month_add(ys, NM - 1)

    wb = Workbook()
    cf = wb.active
    cf.title = CASH_FLOW
    fi, vs, da = wb.create_sheet(INPUTS), wb.create_sheet(VS), wb.create_sheet(DATA)

    # ---------------------------------------------------------------- GnuCash data
    months = flows.months() or [ys]
    da["A1"] = "GnuCash actuals by bank account and category"
    da["A1"].font = F_TITLE
    when = f", extracted {settings.extracted_on}" if settings.extracted_on else ""
    da["A2"] = (
        f"Source: {settings.source}{when}. Amounts as seen by the bank account: money in "
        "positive, money out negative. Written by condo-budget: do not edit, re-run it instead."
    )
    da["A2"].font = F_NOTE
    dh = 4
    for c, h in enumerate(["Account", "Category (GnuCash)", "Category"], 1):
        _head(da, dh, c, h)
    for i, m in enumerate(months):
        _head(da, dh, C0 + i, m, MON)
    combos = sorted(
        {(b, k) for b, k, _ in flows.amounts},
        key=lambda t: (flows.banks.index(t[0]), order(t[1])),
    )
    r = dh + 1
    for bank, key in combos:
        da.cell(r, 1, bank).font = F_BASE
        da.cell(r, 2, key).font = F_BASE
        da.cell(r, 3, flows.categories[key].label).font = F_BASE
        for i, m in enumerate(months):
            x = da.cell(r, C0 + i, round(float(flows.amounts.get((bank, key, m), 0)), 2))
            x.font, x.number_format = F_INPUT, NUM
        r += 1
    last_row = max(r - 1, dh + 1)
    mlast = col(C0 + len(months) - 1)
    d_acc = f"'{DATA}'!$A${dh + 1}:$A${last_row}"
    d_cat = f"'{DATA}'!$B${dh + 1}:$B${last_row}"
    d_val = f"'{DATA}'!$D${dh + 1}:${mlast}${last_row}"
    d_hdr = f"'{DATA}'!$D${dh}:${mlast}${dh}"
    da.column_dimensions["A"].width = 40
    da.column_dimensions["B"].width = 50
    da.column_dimensions["C"].width = 36
    for i in range(len(months)):
        da.column_dimensions[col(C0 + i)].width = 11
    da.freeze_panes = f"D{dh + 1}"

    def lookup(month_ref: str, acc_ref: str, key_ref: str) -> str:
        return (
            f"IFERROR(SUMIFS(INDEX({d_val},0,MATCH({month_ref},{d_hdr},0)),"
            f"{d_acc},{acc_ref},{d_cat},{key_ref}),0)"
        )

    # ---------------------------------------------------------------- rows per bank
    rows_by_bank: dict[str, list[str]] = {}
    for bank in flows.banks:
        keys = {
            k
            for b, k, m in flows.amounts
            if b == bank
            and (ys <= m <= window_hi or (window_lo <= m and flows.categories[k].group != "other"))
        }
        keys |= {k for b, k, _ in overrides if b == bank and k in flows.categories}
        rows_by_bank[bank] = sorted(keys, key=order)
    flat = [(b, k) for b in flows.banks for k in rows_by_bank[b]]

    # ---------------------------------------------------------------- Forecast inputs
    fi["A1"] = "Forecast inputs"
    fi["A1"].font = F_TITLE
    fi["A2"] = (
        "Forecast months use the same month last year (block 1) "
        "unless you type an amount in block 2."
    )
    fi["A2"].font = F_NOTE
    fi["A4"] = "Settings"
    fi["A4"].font = F_BOLD
    fi["A5"], fi["C5"] = "Budget year starts", ys
    fi["A6"], fi["C6"] = "Last month with actual data", settings.last_actual or month_add(ys, -1)
    for c in ("C5", "C6"):
        fi[c].font, fi[c].fill, fi[c].number_format = F_INPUT, FILL_INPUT, "yyyy-mm-dd"
    fi["C5"].comment = Comment("Set by condo-budget (--year-start or year_start).", "condo-budget")
    fi["C6"].comment = Comment(
        "Months up to and including this one show GnuCash actuals; later months show the "
        "forecast. condo-budget sets it to the last complete month with data.",
        "condo-budget",
    )
    fi["A8"] = "How to use"
    fi["A8"].font = F_BOLD
    notes = [
        "Yellow cells are inputs. Type an amount in block 2 to replace the "
        '"same month last year" value for that month.',
        "Sign convention: money in is positive, money out is negative (e.g. insurance = -606.35).",
        "Leave a block 2 cell empty to use last year's amount. Type 0 to forecast nothing.",
        "Grey columns are months that already have actuals: inputs there are ignored.",
        "Re-running condo-budget keeps what you typed in block 2.",
    ]
    for i, t in enumerate(notes, 9):
        fi.cell(i, 1, "• " + t).font = F_BASE

    b1h = 9 + len(notes) + 2
    b1 = b1h + 1
    b2h = b1 + len(flat) + 3
    b2 = b2h + 1
    fi.cell(
        b1h - 1, 1, "Block 1 — Same month last year (from GnuCash, do not edit)"
    ).font = F_ACCOUNT
    fi.cell(b2h - 1, 1, BLOCK2_TITLE).font = F_ACCOUNT
    _month_headers(fi, b1h)
    _month_headers(fi, b2h)
    ly_row, ov_row = {}, {}
    for j, (bank, key) in enumerate(flat):
        for base in (b1, b2):
            rr = base + j
            fi.cell(rr, 1, bank).font = F_BASE
            fi.cell(rr, 2, key).font = F_BASE
            fi.cell(rr, 3, flows.categories[key].label).font = F_BASE
            for i in range(NM):
                if base == b1:
                    x = fi.cell(
                        rr,
                        C0 + i,
                        "=" + lookup(f"EDATE({col(C0 + i)}${b1h},-12)", f"$A{rr}", f"$B{rr}"),
                    )
                    x.font = F_LINK
                else:
                    v = overrides.get((bank, key, month_add(ys, i)))
                    x = fi.cell(rr, C0 + i, v)
                    x.font, x.fill = F_INPUT, FILL_INPUT
                x.number_format = NUM
            x = fi.cell(rr, C0 + NM, f"=SUM({col(C0)}{rr}:{col(C0 + NM - 1)}{rr})")
            x.font, x.number_format = F_BOLD, NUM
        ly_row[(bank, key)], ov_row[(bank, key)] = b1 + j, b2 + j
    if flows.first_month and flows.first_month > window_lo:
        fi.cell(
            b1 + len(flat),
            3,
            f"Note: GnuCash data starts {flows.first_month:%B %Y}; earlier months show 0.",
        ).font = F_NOTE
    lastm = col(C0 + NM - 1)
    for first, hdr in ((b1, b1h), (b2, b2h)):
        if flat:
            fi.conditional_formatting.add(
                f"D{first}:{lastm}{first + len(flat) - 1}",
                FormulaRule(
                    formula=[f"D${hdr}<={LAST_ACTUAL}"], fill=FILL_PAST, font=Font(color="999999")
                ),
            )
    fi.column_dimensions["A"].width = 34
    fi.column_dimensions["B"].hidden = True
    fi.column_dimensions["C"].width = 38
    for i in range(NM + 1):
        fi.column_dimensions[col(C0 + i)].width = 12
    fi.freeze_panes = f"D{b1}"

    # ---------------------------------------------------------------- Cash flow
    end = month_add(ys, NM - 1)
    year_end = month_add(ys, NM) - dt.timedelta(days=1)
    cf["C1"] = f"{settings.title} — {ys.day} {ys:%B %Y} to {year_end.day} {year_end:%B %Y}"
    cf["C1"].font = F_TITLE
    cf["C2"] = (
        "Amounts in CAD. Actual months come from GnuCash; forecast months (shaded) come from "
        '"Forecast inputs". Money out shown in (parentheses).'
    )
    cf["C2"].font = F_NOTE
    hr, st = 4, 5
    _month_headers(cf, hr, "")
    for i in range(NM):
        c = col(C0 + i)
        x = cf.cell(st, C0 + i, f'=IF({c}${hr}<={LAST_ACTUAL},"Actual","Forecast")')
        x.font, x.alignment = F_BOLD, Alignment(horizontal="center")
    cf.cell(st, 3, "Status").font = F_BOLD
    tc = col(C0 + NM)
    width = C0 + NM

    r = st + 2
    bank_rows: dict[str, dict] = {}
    for bank in flows.banks:
        cf.cell(r, 3, bank_title(bank, settings.codes)).font = F_ACCOUNT
        for c in range(1, width + 1):
            cf.cell(r, c).fill = FILL_ACCOUNT
        r += 1
        op = r
        cf.cell(op, 1, bank)
        cf.cell(op, 3, "Opening balance")
        cf.cell(op, C0, f"=SUMPRODUCT(({d_acc}=$A{op})*({d_hdr}<{col(C0)}${hr})*{d_val})")
        cf.cell(op, C0 + NM, f"={col(C0)}{op}")
        _style_row(cf, op, 3, width, F_BOLD, FILL_TOTAL, fmt=NUM)
        r += 1
        cat_rows: dict[str, list[int]] = {"in": [], "out": [], "other": []}
        for group, title in (("in", "Money in"), ("out", "Money out"), ("other", "Other")):
            keys = [k for k in rows_by_bank[bank] if flows.categories[k].group == group]
            if not keys and group == "other":
                continue
            cf.cell(r, 3, title).font = F_ITALIC_BOLD
            r += 1
            for key in keys:
                cf.cell(r, 1, bank)
                cf.cell(r, 2, key)
                cf.cell(r, 3, "   " + flows.categories[key].label).font = F_BASE
                ly, ov = ly_row[(bank, key)], ov_row[(bank, key)]
                for i in range(NM):
                    c = col(C0 + i)
                    actual = lookup(f"{c}${hr}", f"$A{r}", f"$B{r}")
                    x = cf.cell(
                        r,
                        C0 + i,
                        f'=IF({c}${st}="Actual",{actual},'
                        f"IF('{INPUTS}'!{c}{ov}=\"\",'{INPUTS}'!{c}{ly},'{INPUTS}'!{c}{ov}))",
                    )
                    x.font, x.number_format = F_BASE, NUM
                x = cf.cell(r, C0 + NM, f"=SUM({col(C0)}{r}:{lastm}{r})")
                x.font, x.number_format = F_BOLD, NUM
                cat_rows[group].append(r)
                r += 1
        net = r
        cf.cell(net, 3, "Net movement")
        all_rows = cat_rows["in"] + cat_rows["out"] + cat_rows["other"]
        for i in range(NM + 1):
            c = col(C0 + i)
            cf.cell(net, C0 + i, "=" + ("+".join(f"{c}{x}" for x in all_rows) if all_rows else "0"))
        _style_row(cf, net, 3, width, F_BOLD, border=TOP, fmt=NUM)
        r += 1
        close = r
        cf.cell(close, 3, "Closing balance")
        for i in range(NM):
            c = col(C0 + i)
            cf.cell(close, C0 + i, f"={c}{op}+{c}{net}")
            if i:
                cf.cell(op, C0 + i, f"={col(C0 + i - 1)}{close}")
        cf.cell(close, C0 + NM, f"={lastm}{close}")
        _style_row(cf, close, 3, width, F_BOLD, FILL_TOTAL, DOUBLE, NUM)
        _style_row(cf, op, 3, width, F_BOLD, FILL_TOTAL, fmt=NUM)
        bank_rows[bank] = dict(op=op, net=net, close=close, **cat_rows)
        r += 2

    cf.cell(r, 3, "All accounts").font = F_ACCOUNT
    for c in range(1, width + 1):
        cf.cell(r, c).fill = FILL_ACCOUNT
    r += 1
    total_close = None
    for name, kind in (
        ("Opening balance", "op"),
        ("Money in", "in"),
        ("Money out", "out"),
        ("Other", "other"),
        ("Net movement", "net"),
        ("Closing balance", "close"),
    ):
        if kind in ("in", "out", "other"):
            refs = [x for b in flows.banks for x in bank_rows[b][kind]]
            if kind == "other" and not refs:
                continue
        else:
            refs = [bank_rows[b][kind] for b in flows.banks]
        cf.cell(r, 3, name)
        for i in range(NM + 1):
            c = col(C0 + i)
            cf.cell(r, C0 + i, "=" + ("+".join(f"{c}{x}" for x in refs) if refs else "0"))
        if kind == "op":
            _style_row(cf, r, 3, width, F_BOLD, FILL_TOTAL, fmt=NUM)
        elif kind == "close":
            _style_row(cf, r, 3, width, F_BOLD, FILL_TOTAL, DOUBLE, NUM)
            total_close = r
        elif kind == "net":
            _style_row(cf, r, 3, width, F_BOLD, border=TOP, fmt=NUM)
        else:
            _style_row(cf, r, 3, width, F_BASE, fmt=NUM)
        r += 1
    cf.cell(
        r,
        3,
        "Money in / out include transfers between your own accounts; "
        "they cancel out in Net movement.",
    ).font = F_NOTE
    r += 2

    la = settings.last_actual
    if la and ys <= la <= end:
        cf.cell(r, 3, f"Check: {la:%b %Y} closing vs GnuCash").font = F_BOLD
        for bank in flows.banks:
            r += 1
            label = settings.codes.get(bank) or short(bank)
            cf.cell(r, 3, f"   {label} difference (should be 0)").font = F_BASE
            bal = round(float(flows.balance(bank, month_add(la, 1))), 2)
            close = bank_rows[bank]["close"]
            x = cf.cell(
                r,
                C0,
                f"=ROUND(INDEX({col(C0)}{close}:{lastm}{close},"
                f"MATCH(DATE({la.year},{la.month},1),{col(C0)}${hr}:{lastm}${hr},0))-{bal},2)",
            )
            x.font, x.number_format = F_BOLD, NUM
            x.comment = Comment(f"GnuCash balance at end of {la:%b %Y}: {bal:,.2f}", "condo-budget")
    cf.conditional_formatting.add(
        f"{col(C0)}{st}:{lastm}{total_close}",
        FormulaRule(formula=[f'{col(C0)}${st}="Forecast"'], fill=FILL_FORECAST),
    )
    cf.column_dimensions["A"].hidden = True
    cf.column_dimensions["B"].hidden = True
    cf.column_dimensions["C"].width = 42
    for i in range(NM):
        cf.column_dimensions[col(C0 + i)].width = 12
    cf.column_dimensions[tc].width = 13
    cf.freeze_panes = f"D{st + 1}"
    cf.page_setup.orientation = "landscape"
    cf.page_setup.paperSize = cf.PAPERSIZE_LETTER
    cf.page_setup.fitToWidth = 1
    cf.page_setup.fitToHeight = 1
    cf.sheet_properties.pageSetUpPr.fitToPage = True
    cf.print_options.horizontalCentered = True
    cf.page_margins.left = cf.page_margins.right = 0.3
    cf.page_margins.top = cf.page_margins.bottom = 0.5
    cf.print_title_rows = f"{hr}:{st}"
    cf.print_area = f"C1:{tc}{r}"
    cf.oddFooter.center.text = "Page &P of &N"
    cf.oddFooter.right.text = "Printed &D"

    # ---------------------------------------------------------------- Vs last year
    _build_vs(vs, flows, settings, order, d_cat, d_hdr, d_val, tc)

    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    return wb


def _build_vs(vs, flows: Flows, settings: Settings, order, d_cat, d_hdr, d_val, tc):
    ys, la = settings.year_start, settings.last_actual
    has_ytd = la is not None and la >= ys
    ytd_end = min(la, month_add(ys, NM - 1)) if has_ytd else ys
    vs["B1"] = "Comparison with last year (all accounts combined)"
    vs["B1"].font = F_TITLE
    note = "Transfers between your own accounts and opening balances are excluded."
    if flows.first_month and flows.first_month > month_add(ys, -12):
        note += f" GnuCash data starts {flows.first_month:%B %Y}; earlier months count as 0."
    vs["B2"] = note
    vs["B2"].font = F_NOTE
    ly_lo, ly_hi = month_add(ys, -12), month_add(ys, -1)
    ytd = _period(ys, ytd_end) if has_ytd else "(none yet)"
    ytd_ly = _period(month_add(ys, -12), month_add(ytd_end, -12)) if has_ytd else "(none yet)"
    heads = [
        "Category (GnuCash)",
        "Category",
        f"Last year {ytd_ly}",
        f"This year {ytd}",
        "Difference",
        "%",
        f"Last year {ly_lo.year}-{str(ly_hi.year)[2:]} (actual)",
        f"Budget {ys.year}-{str(ys.year + 1)[2:]} (actual + forecast)",
        "Difference",
        "%",
    ]
    for c, h in enumerate(heads, 1):
        x = _head(vs, 4, c, h)
        x.alignment = Alignment(wrap_text=True, vertical="center")
    vs.row_dimensions[4].height = 42

    def period_sum(r: int, lo: str, hi: str) -> str:
        return f"=SUMPRODUCT(({d_cat}=$A{r})*({d_hdr}>={lo})*({d_hdr}<={hi})*{d_val})"

    sections: dict[str, list[str]] = {}
    for key in sorted(flows.categories, key=order):
        cat = flows.categories[key]
        if cat.section:
            sections.setdefault(cat.section, []).append(key)
    names = sorted(sections, key=lambda s: (s != "Income", s == "Other", s))
    ytd_lo_ref = START
    ytd_hi_ref = f"DATE({ytd_end.year},{ytd_end.month},1)" if has_ytd else f"EDATE({START},-1)"
    r, totals = 5, []
    for name in names:
        vs.cell(r, 2, name).font = F_ACCOUNT
        for c in range(1, 11):
            vs.cell(r, c).fill = FILL_ACCOUNT
        r += 1
        first = r
        for key in sections[name]:
            vs.cell(r, 1, key)
            vs.cell(r, 2, "   " + flows.categories[key].label).font = F_BASE
            vs.cell(r, 3, period_sum(r, f"EDATE({ytd_lo_ref},-12)", f"EDATE({ytd_hi_ref},-12)"))
            vs.cell(r, 4, period_sum(r, ytd_lo_ref, ytd_hi_ref))
            vs.cell(r, 7, period_sum(r, f"EDATE({START},-12)", f"EDATE({START},-1)"))
            vs.cell(r, 8, f"=SUMIF('{CASH_FLOW}'!$B:$B,$A{r},'{CASH_FLOW}'!${tc}:${tc})")
            r += 1
        vs.cell(r, 2, f"Total {name.lower()}")
        for c in (3, 4, 7, 8):
            vs.cell(r, c, f"=SUM({col(c)}{first}:{col(c)}{r - 1})")
        for c in range(2, 11):
            vs.cell(r, c).border, vs.cell(r, c).font = TOP, F_BOLD
        totals.append(r)
        r += 2
    vs.cell(r, 2, "Net (income − expenses)")
    for c in (3, 4, 7, 8):
        vs.cell(r, c, "=" + ("+".join(f"{col(c)}{x}" for x in totals) if totals else "0"))
    for c in range(2, 11):
        x = vs.cell(r, c)
        x.border, x.font, x.fill = DOUBLE, F_BOLD, FILL_TOTAL
    last = r
    for rr in range(5, last + 1):
        if vs.cell(rr, 3).value is None:
            continue
        vs.cell(rr, 5, f"=D{rr}-C{rr}")
        vs.cell(rr, 6, f'=IF(C{rr}=0,"",(D{rr}-C{rr})/ABS(C{rr}))')
        vs.cell(rr, 9, f"=H{rr}-G{rr}")
        vs.cell(rr, 10, f'=IF(G{rr}=0,"",(H{rr}-G{rr})/ABS(G{rr}))')
        for c in (3, 4, 5, 7, 8, 9):
            vs.cell(rr, c).number_format = NUM
        for c in (6, 10):
            vs.cell(rr, c).number_format = PCT
        for c in range(3, 11):
            if not vs.cell(rr, c).font.bold:
                vs.cell(rr, c).font = F_BASE
    vs.cell(
        last + 2,
        2,
        "Signs: income positive, expenses negative. "
        "A positive difference means better than last year.",
    ).font = F_NOTE
    vs.column_dimensions["A"].hidden = True
    vs.column_dimensions["B"].width = 40
    for c in "CDEFGHIJ":
        vs.column_dimensions[c].width = 15
    vs.freeze_panes = "C5"
