"""Курсы НБРБ."""

from __future__ import annotations

import json
import urllib.error
import urllib.request
from datetime import date
from functools import lru_cache

from by_calendar import adjust_due_date, is_workday, next_workday, shift_info

__all__ = [
    "adjust_due_date",
    "is_workday",
    "next_workday",
    "shift_info",
    "get_usd_rate",
    "get_usd_rate_safe",
]


@lru_cache(maxsize=512)
def get_usd_rate(on_date: date) -> float:
    """Официальный курс USD НБРБ (BYN за 1 USD)."""
    url = (
        f"https://www.nbrb.by/api/exrates/rates/USD"
        f"?ondate={on_date:%Y-%m-%d}&parammode=2"
    )
    req = urllib.request.Request(url, headers={"User-Agent": "Calculator/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return float(data["Cur_OfficialRate"])
    except (urllib.error.URLError, urllib.error.HTTPError, KeyError, ValueError) as exc:
        raise RuntimeError(
            f"Не удалось получить курс НБРБ на {on_date:%d.%m.%Y}: {exc}"
        ) from exc


def get_usd_rate_safe(on_date: date, manual_rates: dict[date, float]) -> float:
    if on_date in manual_rates:
        return manual_rates[on_date]
    return get_usd_rate(on_date)
