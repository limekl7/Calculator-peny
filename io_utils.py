"""Импорт/экспорт данных и сохранение проекта."""

from __future__ import annotations

import json
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook


def parse_date(s: str) -> date:
    s = str(s).strip()
    if not s:
        raise ValueError("Пустая дата")
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Неверная дата: {s!r} (ожидается ДД.ММ.ГГГГ)")


def parse_decimal(s: str) -> Decimal:
    s = str(s).strip().replace(",", ".").replace(" ", "")
    if not s:
        raise ValueError("Пустое числовое поле")
    return Decimal(s)


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def import_table_from_excel(path: str | Path, sheet: str | None = None) -> list[tuple[str, ...]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows: list[tuple[str, ...]] = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        cells = [_cell_str(c) for c in row if c is not None]
        if not any(cells):
            continue
        # пропускаем заголовок, если первая строка текстовая
        if i == 0 and cells and not _looks_like_data_row(cells):
            continue
        rows.append(tuple(cells))
    wb.close()
    return rows


def _looks_like_data_row(cells: list[str]) -> bool:
    if not cells:
        return False
    try:
        parse_date(cells[0])
        return True
    except ValueError:
        pass
    try:
        parse_decimal(cells[0])
        return False
    except ValueError:
        return False


def export_input_template(path: str | Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Плановые"
    ws.append(["Срок оплаты", "Сумма USD", "Примечание"])
    ws.append(["10.01.2021", "996.00", ""])
    ws2 = wb.create_sheet("Оплаты")
    ws2.append(["Дата оплаты", "Сумма BYN", "Примечание"])
    ws2.append(["15.03.2021", "3000.00", ""])
    wb.save(path)


def save_project(path: str | Path, data: dict[str, Any]) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_project(path: str | Path) -> dict[str, Any]:
    with open(path, encoding="utf-8") as f:
        return json.load(f)
