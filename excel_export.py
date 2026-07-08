"""Выгрузка результатов расчёта в Excel."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

from calc_engine import ActualPayment, CalcResult


def _fmt_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def _fmt_money(v: Decimal) -> str:
    return f"{v:.2f}"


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
    actual_payments: list[ActualPayment] | None = None,
) -> None:
    wb = Workbook()

    # --- Лист 1: сводка ---
    ws = wb.active
    ws.title = "Расчёт"
    bold = Font(bold=True)
    ws["A1"] = "Расчёт задолженности и пени"
    ws["A1"].font = Font(bold=True, size=14)

    info = [
        ("Номер договора", contract_number),
        ("Название договора", contract_name),
        ("Дата заключения", contract_date),
        ("Должник", debtor),
        ("Дата расчёта", _fmt_date(calc_date)),
        ("Ставка пени, %/день", str(penalty_rate)),
    ]
    row = 3
    for label, val in info:
        ws.cell(row, 1, label).font = bold
        ws.cell(row, 2, val)
        row += 1

    row += 1
    ws.cell(row, 1, "Плановые платежи").font = bold
    row += 1
    headers = [
        "№", "Срок по договору", "Срок с учётом переноса",
        "Сумма USD", "Курс НБРБ", "Сумма BYN",
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row, col, h)
        c.font = bold
    row += 1
    for i, pr in enumerate(result.planned_rows, 1):
        ws.cell(row, 1, i)
        ws.cell(row, 2, _fmt_date(pr.due_date))
        ws.cell(row, 3, _fmt_date(pr.adjusted_due_date))
        ws.cell(row, 4, _fmt_money(pr.usd))
        ws.cell(row, 5, str(pr.rate))
        ws.cell(row, 6, _fmt_money(pr.byn))
        row += 1
    ws.cell(row, 2, "ИТОГО").font = bold
    ws.cell(row, 4, _fmt_money(result.total_planned_usd)).font = bold
    ws.cell(row, 6, _fmt_money(result.total_planned_byn)).font = bold

    row += 2
    ws.cell(row, 1, "Фактические оплаты").font = bold
    row += 1
    ws.cell(row, 1, "Дата").font = bold
    ws.cell(row, 2, "Сумма BYN").font = bold
    row += 1
    for ap in actual_payments or []:
        ws.cell(row, 1, _fmt_date(ap.pay_date))
        ws.cell(row, 2, _fmt_money(ap.byn))
        row += 1
    ws.cell(row, 1, "ИТОГО").font = bold
    ws.cell(row, 2, _fmt_money(result.total_paid_byn)).font = bold
    row += 1

    row += 1
    ws.cell(row, 1, "Калькуляция пени").font = bold
    row += 1
    pen_headers = [
        "Период с", "Период по", "Дней", "Событие",
        "Остаток долга BYN", "Формула", "Пеня BYN",
    ]
    for col, h in enumerate(pen_headers, 1):
        ws.cell(row, col, h).font = bold
    row += 1
    for pp in result.penalty_periods:
        ws.cell(row, 1, _fmt_date(pp.start))
        ws.cell(row, 2, _fmt_date(pp.end))
        ws.cell(row, 3, pp.days)
        ws.cell(row, 4, pp.event)
        ws.cell(row, 5, _fmt_money(pp.debt_byn))
        ws.cell(row, 6, pp.formula)
        ws.cell(row, 7, _fmt_money(pp.penalty_byn))
        row += 1

    row += 1
    totals = [
        ("Всего дней просрочки", result.total_days),
        ("Остаток основного долга, BYN", _fmt_money(result.debt_byn)),
        ("Всего начислено пени, BYN", _fmt_money(result.total_penalty_byn)),
        ("ИТОГО К ВЗЫСКАНИЮ, BYN", _fmt_money(result.total_claim_byn)),
    ]
    if result.debt_usd_equiv is not None:
        totals.insert(1, ("Остаток долга, USD (экв.)", _fmt_money(result.debt_usd_equiv)))
    for label, val in totals:
        ws.cell(row, 1, label).font = bold
        ws.cell(row, 2, val)
        row += 1

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 50)

    # --- Лист 2: пени ---
    ws2 = wb.create_sheet("Пени")
    ws2["A1"] = "Пошаговая калькуляция пени"
    ws2["A1"].font = Font(bold=True, size=12)
    headers2 = [
        "Остаток долга BYN", "Начало периода", "Конец периода",
        "Дней", "Формула", "Пеня BYN", "Событие",
    ]
    for col, h in enumerate(headers2, 1):
        ws2.cell(3, col, h).font = bold
    r = 4
    for pp in result.penalty_periods:
        ws2.cell(r, 1, _fmt_money(pp.debt_byn))
        ws2.cell(r, 2, _fmt_date(pp.start))
        ws2.cell(r, 3, _fmt_date(pp.end))
        ws2.cell(r, 4, pp.days)
        ws2.cell(r, 5, pp.formula)
        ws2.cell(r, 6, _fmt_money(pp.penalty_byn))
        ws2.cell(r, 7, pp.event)
        r += 1

    wb.save(path)
