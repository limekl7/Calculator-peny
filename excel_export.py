"""Выгрузка результатов расчёта в Excel """

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from calc_engine import CalcResult

_NUM_FMT_RU = "# ##0,00"
_RATE_FMT = "0.0000"
_THIN = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_FONT = "Times New Roman"
_BODY_FONT = Font(name=_FONT, size=10)
_HEADER_FONT = Font(name=_FONT, bold=True, size=10)
_TITLE_FONT = Font(name=_FONT, bold=True, size=11)
_META_FONT = Font(name=_FONT, size=10)
_ALIGN_HDR = Alignment(wrap_text=True, horizontal="center", vertical="center")
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

# ширины столбцов (символы Excel)
_DEBT_COL_WIDTHS = (5, 14, 16, 12, 14, 14, 18, 16, 24)
_PENALTY_COL_WIDTHS = (22, 7, 30, 14, 34, 14)
_DATA_ROW_HEIGHT = 30
_HDR_ROW_HEIGHT = 52


def _ru_decimal(value: Decimal) -> str:
    text = format(value, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text.replace(".", ",")


def _set_num(cell, value: Decimal, fmt: str = _NUM_FMT_RU) -> None:
    cell.value = value
    cell.number_format = fmt


def _fmt_penalty_formula(debt: Decimal, rate_pct: Decimal, days: int) -> str:
    coef = rate_pct / Decimal("100")
    return f"{_ru_decimal(debt)} × {_ru_decimal(coef)} × {days}"


def _apply_table_style(
    ws,
    min_row: int,
    max_row: int,
    min_col: int,
    max_col: int,
    *,
    header_row: int | None = None,
) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.border = _BORDER
            if cell.row == header_row:
                cell.font = _HEADER_FONT
                cell.alignment = _ALIGN_HDR
            elif not cell.font or cell.font == Font():
                cell.font = _BODY_FONT


def _style_debt_table(ws, hdr_row: int, last_row: int) -> None:
    _set_row_heights(ws, hdr_row, last_row)
    for r in range(hdr_row + 1, last_row + 1):
        ws.cell(r, 1).alignment = _ALIGN_CENTER
        ws.cell(r, 2).alignment = _ALIGN_LEFT
        ws.cell(r, 3).alignment = _ALIGN_CENTER
        ws.cell(r, 5).alignment = _ALIGN_CENTER
        for c in (4, 6, 7, 9):
            ws.cell(r, c).alignment = _ALIGN_RIGHT
        rate_cell = ws.cell(r, 8)
        rate_cell.alignment = (
            _ALIGN_CENTER if isinstance(rate_cell.value, str) else _ALIGN_RIGHT
        )


def _style_penalty_table(ws, hdr_row: int, last_row: int) -> None:
    _set_row_heights(ws, hdr_row, last_row)
    for r in range(hdr_row + 1, last_row + 1):
        ws.cell(r, 1).alignment = _ALIGN_LEFT
        ws.cell(r, 2).alignment = _ALIGN_CENTER
        ws.cell(r, 3).alignment = _ALIGN_LEFT
        ws.cell(r, 5).alignment = _ALIGN_LEFT
        for c in (4, 6):
            ws.cell(r, c).alignment = _ALIGN_RIGHT


def _fmt_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def _fmt_period(start: date, end: date) -> str:
    return f"{start:%d.%m.%Y} – {end:%d.%m.%Y}"


def _set_col_widths(ws, widths: tuple[int, ...]) -> None:
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def _merge_col_widths(*width_sets: tuple[int, ...]) -> tuple[int, ...]:
    max_cols = max(len(w) for w in width_sets)
    merged: list[int] = []
    for i in range(max_cols):
        merged.append(max(w[i] for w in width_sets if i < len(w)))
    return tuple(merged)


def _set_row_heights(ws, hdr_row: int, last_row: int) -> None:
    ws.row_dimensions[hdr_row].height = _HDR_ROW_HEIGHT
    for r in range(hdr_row + 1, last_row + 1):
        ws.row_dimensions[r].height = _DATA_ROW_HEIGHT


def _write_debt_table(ws, result: CalcResult, calc_date: date, start_row: int) -> int:
    """Таблица «Сумма основного долга». Возвращает следующую свободную строку."""
    ws.cell(start_row, 1, "Сумма основного долга").font = _TITLE_FONT
    start_row += 1

    debt_header = f"Остаток долга на {calc_date:%d.%m.%Y}, USD"
    headers = [
        "№", "Период аренды", "Срок уплаты по договору", "План, USD",
        "Дата фактич. оплаты", "Оплачено, BYN", "Оплачено в эквиваленте, USD",
        "Курс НБ РБ на дату оплаты", debt_header,
    ]
    hdr_row = start_row
    for col, h in enumerate(headers, 1):
        ws.cell(hdr_row, col, h)
    start_row += 1

    total_plan = Decimal("0")
    total_byn = Decimal("0")
    total_usd = Decimal("0")

    for dr in result.debt_period_rows:
        ws.cell(start_row, 1, dr.n)
        ws.cell(start_row, 2, dr.period_label)
        ws.cell(start_row, 3, dr.due_label)
        _set_num(ws.cell(start_row, 4), dr.plan_usd)
        total_plan += dr.plan_usd

        if dr.pay_date:
            ws.cell(start_row, 5, _fmt_date(dr.pay_date))
            _set_num(ws.cell(start_row, 6), dr.pay_byn)
            _set_num(ws.cell(start_row, 7), dr.pay_usd)
            _set_num(ws.cell(start_row, 8), dr.pay_rate, _RATE_FMT)
            total_byn += dr.pay_byn
            total_usd += dr.pay_usd
        else:
            ws.cell(start_row, 5, "нет")
            ws.cell(start_row, 8, "—")

        _set_num(ws.cell(start_row, 9), dr.remaining_usd)
        start_row += 1

    total_remaining = result.total_planned_usd - result.total_paid_usd
    ws.cell(start_row, 3, "ИТОГО:").font = _HEADER_FONT
    c = ws.cell(start_row, 4, total_plan)
    c.font = _HEADER_FONT
    c.number_format = _NUM_FMT_RU
    c = ws.cell(start_row, 6, total_byn)
    c.font = _HEADER_FONT
    c.number_format = _NUM_FMT_RU
    c = ws.cell(start_row, 7, total_usd)
    c.font = _HEADER_FONT
    c.number_format = _NUM_FMT_RU
    c = ws.cell(start_row, 9, total_remaining)
    c.font = _HEADER_FONT
    c.number_format = _NUM_FMT_RU

    _apply_table_style(ws, hdr_row, start_row, 1, 9, header_row=hdr_row)
    _style_debt_table(ws, hdr_row, start_row)
    return start_row + 2


def _write_penalty_table(
    ws, result: CalcResult, penalty_rate: Decimal, start_row: int,
) -> int:
    ws.cell(start_row, 1, "Сумма пени").font = _TITLE_FONT
    start_row += 1

    headers = [
        "Период просрочки", "Дней", "Событие, изменившее сумму долга",
        "Остаток долга, BYN",
        f"Формула расчета пени (База × {_ru_decimal(penalty_rate)}% × дни)",
        "Сумма пени, BYN",
    ]
    hdr_row = start_row
    for col, h in enumerate(headers, 1):
        ws.cell(hdr_row, col, h)
    start_row += 1

    for pp in result.penalty_periods:
        ws.cell(start_row, 1, _fmt_period(pp.start, pp.end))
        ws.cell(start_row, 2, pp.days)
        ws.cell(start_row, 3, pp.event)
        _set_num(ws.cell(start_row, 4), pp.debt_byn)
        ws.cell(start_row, 5, _fmt_penalty_formula(pp.debt_byn, penalty_rate, pp.days))
        _set_num(ws.cell(start_row, 6), pp.penalty_byn)
        start_row += 1

    ws.cell(start_row, 1, "ИТОГО ПЕНЯ:").font = _HEADER_FONT
    ws.cell(start_row, 2, result.total_days).font = _HEADER_FONT
    c = ws.cell(start_row, 6, result.total_penalty_byn)
    c.font = _HEADER_FONT
    c.number_format = _NUM_FMT_RU

    _apply_table_style(ws, hdr_row, start_row, 1, 6, header_row=hdr_row)
    _style_penalty_table(ws, hdr_row, start_row)
    return start_row + 1


def export_to_excel(
    path: str | Path,
    result: CalcResult,
    *,
    contract_number: str = "",
    contract_name: str = "",
    contract_date: str = "",
    debtor: str = "",
    calc_date: date,
    penalty_rate: Decimal,
    planned_rows: list[tuple[str, ...]] | None = None,
    actual_rows: list[tuple[str, ...]] | None = None,
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Расчёт"

    row = 1
    title = f"{contract_name}  № {contract_number}".strip(" №")
    if title:
        ws.cell(row, 1, title).font = Font(name=_FONT, bold=True, size=12)
    else:
        ws.cell(row, 1, "Расчёт задолженности и пени").font = Font(name=_FONT, bold=True, size=12)
    row += 1

    meta_parts = []
    if debtor:
        meta_parts.append(f"Должник: {debtor}")
    if contract_date:
        meta_parts.append(f"Дата заключения: {contract_date}")
    ws.cell(row, 1, "    ".join(meta_parts) if meta_parts else "").font = _META_FONT
    row += 2

    row = _write_debt_table(ws, result, calc_date, row)
    _write_penalty_table(ws, result, penalty_rate, row)
    _set_col_widths(ws, _merge_col_widths(_DEBT_COL_WIDTHS, _PENALTY_COL_WIDTHS))

    if planned_rows is not None:
        ws_plan = wb.create_sheet("Плановые")
        ws_plan.append(["Срок оплаты", "Сумма USD", "Примечание"])
        for r in planned_rows:
            ws_plan.append(list(r) + [""] * max(0, 3 - len(r)))

    if actual_rows is not None:
        ws_pay = wb.create_sheet("Оплаты")
        ws_pay.append(["Дата оплаты", "Сумма BYN", "Примечание"])
        for r in actual_rows:
            ws_pay.append(list(r) + [""] * max(0, 3 - len(r)))

    ws_meta = wb.create_sheet("Ввод данных")
    ws_meta.append(["Реквизиты", "Значение"])
    for label, val in (
        ("Номер договора", contract_number),
        ("Название", contract_name),
        ("Дата заключения", contract_date),
        ("Должник", debtor),
        ("Дата расчёта", calc_date.strftime("%d.%m.%Y")),
        ("Ставка пени %/день", str(penalty_rate).replace(".", ",")),
    ):
        ws_meta.append([label, val])

    wb.save(path)
