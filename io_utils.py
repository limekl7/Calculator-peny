"""Импорт/экспорт данных и сохранение наборов ввода."""

from __future__ import annotations

import json
import uuid
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

_APP_DIR = Path(__file__).resolve().parent
SAVES_DIR = _APP_DIR / "data" / "saves"
INDEX_FILE = SAVES_DIR / "index.json"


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
    except (ValueError, InvalidOperation):
        return False


def import_contract_from_excel(path: str | Path) -> dict[str, str]:
    """Реквизиты из листа «Ввод данных» экспортированного файла."""
    wb = load_workbook(path, read_only=True, data_only=True)
    if "Ввод данных" not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb["Ввод данных"]
    mapping = {
        "Номер договора": "contract_num",
        "Название": "contract_name",
        "Дата заключения": "contract_date",
        "Должник": "debtor",
        "Дата расчёта": "calc_date",
        "Ставка пени %/день": "penalty_rate",
    }
    result: dict[str, str] = {}
    for row in ws.iter_rows(values_only=True):
        if not row or len(row) < 2:
            continue
        label = _cell_str(row[0])
        if label in mapping:
            result[mapping[label]] = _cell_str(row[1])
    wb.close()
    return result


def import_excel_input(path: str | Path) -> dict[str, Any]:
    """Импорт реквизитов и таблиц из экспортированного Excel."""
    contract = import_contract_from_excel(path)
    planned: list[tuple[str, ...]] = []
    actual: list[tuple[str, ...]] = []
    wb = load_workbook(path, read_only=True, data_only=True)
    sheets = wb.sheetnames
    wb.close()
    if "Плановые" in sheets:
        planned = import_table_from_excel(path, "Плановые")
    if "Оплаты" in sheets:
        actual = import_table_from_excel(path, "Оплаты")
    return {"contract": contract, "planned": planned, "actual": actual}


def _ensure_saves_dir() -> None:
    SAVES_DIR.mkdir(parents=True, exist_ok=True)


def _load_index() -> list[dict[str, Any]]:
    _ensure_saves_dir()
    if not INDEX_FILE.exists():
        return []
    with open(INDEX_FILE, encoding="utf-8") as f:
        data = json.load(f)
    return data if isinstance(data, list) else []


def _save_index(entries: list[dict[str, Any]]) -> None:
    _ensure_saves_dir()
    with open(INDEX_FILE, "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False, indent=2)


def list_saved_data() -> list[dict[str, Any]]:
    """Список сохранений: id, name, saved_at (ISO)."""
    entries = _load_index()
    return sorted(entries, key=lambda e: e.get("saved_at", ""), reverse=True)


def save_named_data(name: str, data: dict[str, Any]) -> dict[str, Any]:
    """Сохранить набор данных ввода с именем. Возвращает запись индекса."""
    name = name.strip()
    if not name:
        raise ValueError("Укажите название сохранения")

    _ensure_saves_dir()
    save_id = uuid.uuid4().hex[:12]
    saved_at = datetime.now().strftime("%d.%m.%Y %H:%M")
    filename = f"{save_id}.json"
    filepath = SAVES_DIR / filename

    payload = {
        "name": name,
        "saved_at": saved_at,
        **data,
    }
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    entry = {"id": save_id, "name": name, "saved_at": saved_at, "file": filename}
    entries = _load_index()
    entries.append(entry)
    _save_index(entries)
    return entry


def load_named_data(save_id: str) -> dict[str, Any]:
    entries = _load_index()
    entry = next((e for e in entries if e["id"] == save_id), None)
    if not entry:
        raise FileNotFoundError("Сохранение не найдено")
    filepath = SAVES_DIR / entry["file"]
    with open(filepath, encoding="utf-8") as f:
        return json.load(f)


def delete_named_data(save_id: str) -> None:
    entries = _load_index()
    entry = next((e for e in entries if e["id"] == save_id), None)
    if not entry:
        return
    filepath = SAVES_DIR / entry["file"]
    if filepath.exists():
        filepath.unlink()
    _save_index([e for e in entries if e["id"] != save_id])


# обратная совместимость
def save_project(path: str | Path, data: dict[str, Any]) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_project(path: str | Path) -> dict[str, Any]:
    with open(path, encoding="utf-8") as f:
        return json.load(f)
