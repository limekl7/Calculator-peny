"""Производственный календарь РБ: праздники, выходные и переносы."""

from __future__ import annotations

import json
import sys
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import date, timedelta
from functools import lru_cache
from pathlib import Path

CALENDAR_URL = "https://xmlcalendar.ru/data/by/{year}/calendar.json"


def _cache_dir() -> Path:
    """Записываемый каталог кэша (рядом с .exe или в проекте)."""
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).parent
    else:
        base = Path(__file__).parent
    path = base / "data" / "calendar"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _bundle_calendar_dir() -> Path:
    """Встроенные календари из сборки PyInstaller."""
    if getattr(sys, "frozen", False):
        return Path(sys._MEIPASS) / "data" / "calendar"
    return Path(__file__).parent / "data" / "calendar"

# Фиксированные государственные праздники РБ (ТК РБ)
FIXED_HOLIDAYS = {(1, 1), (1, 2), (1, 7), (3, 8), (5, 1), (5, 9), (7, 3), (11, 7), (12, 25)}


@dataclass
class YearCalendar:
    year: int
    non_work: set[date] = field(default_factory=set)
    work_override: set[date] = field(default_factory=set)
    transitions: list[dict[str, str]] = field(default_factory=list)
    source: str = "unknown"

    def is_workday(self, d: date) -> bool:
        if d.year != self.year:
            return _fallback_is_workday(d)
        if d in self.work_override:
            return True
        if d in self.non_work:
            return False
        return d.weekday() < 5

    def shift_info(self, d: date) -> str:
        """Пояснение переноса для отображения в UI."""
        if d.year != self.year:
            return ""
        if d in self.work_override:
            for tr in self.transitions:
                fp = tr.get("from", "").split(".")
                if len(fp) == 2:
                    try:
                        from_d = date(self.year, int(fp[1]), int(fp[0]))
                    except ValueError:
                        continue
                    if from_d == d:
                        return f"раб. (перенос на {tr.get('to')})"
            return "раб. (перенос)"
        if d in self.non_work:
            if d.weekday() >= 5:
                return "выходной"
            for tr in self.transitions:
                tp = tr.get("to", "").split(".")
                if len(tp) == 2:
                    try:
                        to_d = date(self.year, int(tp[1]), int(tp[0]))
                    except ValueError:
                        continue
                    if to_d == d:
                        return f"праздник (перенос с {tr.get('from')})"
            return "праздник"
        return ""


def _orthodox_easter(year: int) -> date:
    """Пасха по православному календарю (григорианская дата)."""
    a = year % 19
    b = year % 4
    c = year % 7
    d = (19 * a + 15) % 30
    e = (2 * b + 4 * c + 6 * d + 6) % 7
    julian = date(year, 3, 22) + timedelta(days=d + e)
    # перевод Julian → Gregorian (+13 дней для XX–XXI вв.)
    return julian + timedelta(days=13)


def _radunitsa(year: int) -> date:
    return _orthodox_easter(year) + timedelta(days=9)


def _fallback_holidays(year: int) -> set[date]:
    result = set()
    for month, day in FIXED_HOLIDAYS:
        result.add(date(year, month, day))
    result.add(_radunitsa(year))
    return result


def _build_fallback(year: int) -> YearCalendar:
    cal = YearCalendar(year=year, source="fallback")
    holidays_set = _fallback_holidays(year)
    for month in range(1, 13):
        for day in range(1, 32):
            try:
                d = date(year, month, day)
            except ValueError:
                continue
            if d.weekday() >= 5 or d in holidays_set:
                cal.non_work.add(d)
    return cal


def _parse_calendar(data: dict) -> YearCalendar:
    year = int(data["year"])
    cal = YearCalendar(
        year=year,
        transitions=list(data.get("transitions") or []),
        source="xmlcalendar.ru",
    )
    for month_data in data.get("months", []):
        m = int(month_data["month"])
        for part in month_data.get("days", "").split(","):
            part = part.strip()
            if not part:
                continue
            day = int("".join(c for c in part if c.isdigit()))
            d = date(year, m, day)
            if part.endswith("+") or part.endswith("*"):
                cal.work_override.add(d)
            else:
                cal.non_work.add(d)
    return cal


def _cache_path(year: int) -> Path:
    return _cache_dir() / f"by_{year}.json"


def _bundle_path(year: int) -> Path:
    return _bundle_calendar_dir() / f"by_{year}.json"


def _load_cache(year: int) -> YearCalendar | None:
    for path in (_cache_path(year), _bundle_path(year)):
        if not path.exists():
            continue
        try:
            with open(path, encoding="utf-8") as f:
                return _parse_calendar(json.load(f))
        except (json.JSONDecodeError, KeyError, ValueError):
            continue
    return None


def _save_cache(data: dict) -> None:
    year = int(data["year"])
    with open(_cache_path(year), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def fetch_calendar(year: int, *, force: bool = False) -> YearCalendar:
    if not force:
        cached = _load_cache(year)
        if cached:
            return cached
    url = CALENDAR_URL.format(year=year)
    req = urllib.request.Request(url, headers={"User-Agent": "Calculator/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        _save_cache(data)
        return _parse_calendar(data)
    except (urllib.error.URLError, urllib.error.HTTPError, json.JSONDecodeError):
        cached = _load_cache(year)
        if cached:
            cached.source = "cache (offline)"
            return cached
        cal = _build_fallback(year)
        cal.source = f"fallback (нет данных за {year})"
        return cal


@lru_cache(maxsize=32)
def get_calendar(year: int) -> YearCalendar:
    return fetch_calendar(year)


def preload_years(years: set[int]) -> dict[int, str]:
    """Загрузить календари для набора лет. Возвращает {год: источник}."""
    get_calendar.cache_clear()
    sources: dict[int, str] = {}
    for year in sorted(years):
        cal = fetch_calendar(year)
        sources[year] = cal.source
        get_calendar.cache_clear()
        get_calendar(year)
    return sources


def _fallback_is_workday(d: date) -> bool:
    return _build_fallback(d.year).is_workday(d)


def is_workday(d: date) -> bool:
    return get_calendar(d.year).is_workday(d)


def next_workday(d: date) -> date:
    while not is_workday(d):
        d += timedelta(days=1)
    return d


def adjust_due_date(d: date) -> date:
    return next_workday(d)


def shift_info(d: date) -> str:
    return get_calendar(d.year).shift_info(d)


def calendar_status_message(sources: dict[int, str]) -> str:
    if not sources:
        return ""
    parts = [f"{y}: {s}" for y, s in sources.items()]
    return "Календарь РБ — " + ", ".join(parts)
