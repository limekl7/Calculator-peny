"""Выгрузка результатов расчёта в Word """

from __future__ import annotations

from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from calc_engine import CalcResult

_FONT = "Times New Roman"
_SIZE_DEBT = 10
_SIZE_PENALTY = 9
_SIZE_PENALTY_EVENT = 8

# ширины столбцов(dxa/twips)
_DEBT_COL_WIDTHS = (426, 1559, 1417, 1134, 1130, 1103, 1311, 959, 1167)
_PENALTY_COL_WIDTHS = (2283, 656, 2874, 1272, 2129, 992)


def _fmt_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def _fmt_period(start: date, end: date) -> str:
    return f"{start:%d.%m.%Y} – {end:%d.%m.%Y}"


def _fmt_money(value: Decimal) -> str:
    q = value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    sign = "-" if q < 0 else ""
    q = abs(q)
    whole, frac = f"{q:.2f}".split(".")
    parts: list[str] = []
    while whole:
        parts.insert(0, whole[-3:])
        whole = whole[:-3]
    return f"{sign}{' '.join(parts)},{frac}"


def _fmt_rate(value: Decimal) -> str:
    q = value.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    return f"{q:.4f}".replace(".", ",")


def _ru_decimal(value: Decimal) -> str:
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text.replace(".", ",")


def _fmt_penalty_formula(debt: Decimal, rate_pct: Decimal, days: int) -> str:
    coef = rate_pct / Decimal("100")
    return f"{_ru_decimal(debt)} × {_ru_decimal(coef)} × {days}"


def _set_cell_border(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tc_pr.append(borders)


def _set_cell_text(
    cell,
    text: str,
    *,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER,
    size_pt: int = _SIZE_DEBT,
    bold: bool = False,
) -> None:
    cell.text = ""
    para = cell.paragraphs[0]
    para.alignment = align
    run = para.add_run(text)
    run.font.name = _FONT
    run.font.size = Pt(size_pt)
    run.bold = bold
    r_pr = run._element.get_or_add_rPr()
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), _FONT)
    r_fonts.set(qn("w:hAnsi"), _FONT)
    r_fonts.set(qn("w:cs"), _FONT)
    r_pr.insert(0, r_fonts)
    _set_cell_border(cell)


def _set_table_col_widths(table, widths: tuple[int, ...]) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl.insert(0, tbl_pr)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(sum(widths)))

    grid = tbl.find(qn("w:tblGrid"))
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl.insert(1, grid)
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        grid.append(grid_col)


def _add_title_paragraph(doc: Document, text: str) -> None:
    para = doc.add_paragraph(text)
    para.style = doc.styles["Normal"]
    if para.runs:
        run = para.runs[0]
    else:
        run = para.add_run(text)
    run.font.name = _FONT
    run.font.size = Pt(_SIZE_DEBT)


def _write_debt_table(doc: Document, result: CalcResult, calc_date: date) -> None:
    rows = result.debt_period_rows
    table = doc.add_table(rows=1 + len(rows) + 1, cols=9)
    table.style = "Table Grid"
    _set_table_col_widths(table, _DEBT_COL_WIDTHS)

    debt_header = f"Остаток долга на {calc_date:%d.%m.%Y}, USD"
    headers = [
        "№", "Период аренды", "Срок уплаты по договору", "План, USD",
        "Дата фактич. оплаты", "Оплачено, BYN", "Оплачено в эквиваленте, USD",
        "Курс НБ РБ на дату оплаты", debt_header,
    ]
    for col, header in enumerate(headers):
        _set_cell_text(table.rows[0].cells[col], header, size_pt=_SIZE_DEBT)

    total_plan = Decimal("0")
    total_byn = Decimal("0")
    total_usd = Decimal("0")

    for i, dr in enumerate(rows, 1):
        row = table.rows[i].cells
        _set_cell_text(row[0], str(dr.n), align=WD_ALIGN_PARAGRAPH.RIGHT)
        _set_cell_text(row[1], dr.period_label, align=WD_ALIGN_PARAGRAPH.LEFT)
        _set_cell_text(row[2], dr.due_label)
        _set_cell_text(row[3], _fmt_money(dr.plan_usd))
        total_plan += dr.plan_usd

        if dr.pay_date:
            _set_cell_text(row[4], _fmt_date(dr.pay_date))
            _set_cell_text(row[5], _fmt_money(dr.pay_byn))
            _set_cell_text(row[6], _fmt_money(dr.pay_usd))
            _set_cell_text(row[7], _fmt_rate(dr.pay_rate))
            total_byn += dr.pay_byn
            total_usd += dr.pay_usd
        else:
            _set_cell_text(row[4], "нет")
            _set_cell_text(row[5], _fmt_money(Decimal("0")))
            _set_cell_text(row[6], _fmt_money(Decimal("0")))
            _set_cell_text(row[7], "—")

        _set_cell_text(row[8], _fmt_money(dr.remaining_usd))

    total_row = table.rows[len(rows) + 1].cells
    _set_cell_text(total_row[0], "", align=WD_ALIGN_PARAGRAPH.RIGHT)
    _set_cell_text(total_row[1], "ИТОГО:")
    _set_cell_text(total_row[2], "")
    _set_cell_text(total_row[3], _fmt_money(total_plan))
    _set_cell_text(total_row[4], "")
    _set_cell_text(total_row[5], _fmt_money(total_byn))
    _set_cell_text(total_row[6], _fmt_money(total_usd))
    _set_cell_text(total_row[7], "")
    total_remaining = result.total_planned_usd - result.total_paid_usd
    _set_cell_text(total_row[8], _fmt_money(total_remaining))


def _write_penalty_table(doc: Document, result: CalcResult, penalty_rate: Decimal) -> None:
    periods = result.penalty_periods
    table = doc.add_table(rows=1 + len(periods) + 1, cols=6)
    table.style = "Table Grid"
    _set_table_col_widths(table, _PENALTY_COL_WIDTHS)

    headers = [
        "Период просрочки", "Дней", "Событие, изменившее сумму долга",
        "Остаток долга, BYN",
        f"Формула расчета пени (База × {_ru_decimal(penalty_rate)}% × дни)",
        "Сумма пени, BYN",
    ]
    for col, header in enumerate(headers):
        _set_cell_text(table.rows[0].cells[col], header, size_pt=_SIZE_DEBT)

    for i, pp in enumerate(periods, 1):
        row = table.rows[i].cells
        _set_cell_text(row[0], _fmt_period(pp.start, pp.end), size_pt=_SIZE_PENALTY)
        _set_cell_text(row[1], str(pp.days), size_pt=_SIZE_PENALTY)
        _set_cell_text(
            row[2], pp.event,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=_SIZE_PENALTY_EVENT,
        )
        _set_cell_text(row[3], _fmt_money(pp.debt_byn), size_pt=_SIZE_PENALTY)
        _set_cell_text(
            row[4],
            _fmt_penalty_formula(pp.debt_byn, penalty_rate, pp.days),
            align=WD_ALIGN_PARAGRAPH.LEFT,
            size_pt=_SIZE_PENALTY,
        )
        _set_cell_text(
            row[5], _fmt_money(pp.penalty_byn),
            align=WD_ALIGN_PARAGRAPH.RIGHT,
            size_pt=_SIZE_PENALTY,
        )

    total_row = table.rows[len(periods) + 1].cells
    _set_cell_text(total_row[0], "ИТОГО ПЕНЯ:", size_pt=_SIZE_PENALTY)
    _set_cell_text(total_row[1], str(result.total_days), size_pt=_SIZE_PENALTY)
    _set_cell_text(total_row[2], "", align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=_SIZE_PENALTY)
    _set_cell_text(total_row[3], "", size_pt=_SIZE_PENALTY)
    _set_cell_text(total_row[4], "", align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=_SIZE_PENALTY)
    _set_cell_text(
        total_row[5], _fmt_money(result.total_penalty_byn),
        align=WD_ALIGN_PARAGRAPH.RIGHT,
        size_pt=_SIZE_PENALTY,
    )


def export_to_word(
    path: str | Path,
    result: CalcResult,
    *,
    calc_date: date,
    penalty_rate: Decimal,
) -> None:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = _FONT
    normal.font.size = Pt(_SIZE_DEBT)

    _add_title_paragraph(doc, "Сумма основного долга")
    doc.add_paragraph("")
    _write_debt_table(doc, result, calc_date)

    _add_title_paragraph(doc, "Сумма пени")
    doc.add_paragraph("")
    _write_penalty_table(doc, result, penalty_rate)

    doc.save(path)
