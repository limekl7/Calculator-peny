"""Расчёт основного долга и пени по валютному договору с BYN-фиксацией."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Optional

from nbrb import adjust_due_date, get_usd_rate_safe, shift_info
from by_calendar import preload_years

TWO = Decimal("0.01")
FOUR = Decimal("0.0001")


def _d(value: float | Decimal | str) -> Decimal:
    return Decimal(str(value))


def _money(value: Decimal) -> Decimal:
    return value.quantize(TWO, rounding=ROUND_HALF_UP)


def _rate(value: Decimal) -> Decimal:
    return value.quantize(FOUR, rounding=ROUND_HALF_UP)


@dataclass
class PlannedPayment:
    due_date: date
    usd: Decimal


@dataclass
class ActualPayment:
    pay_date: date
    byn: Decimal


@dataclass
class PlannedRow:
    due_date: date
    adjusted_due_date: date
    usd: Decimal
    rate: Decimal
    byn: Decimal
    shift_reason: str = ""


@dataclass
class PenaltyPeriod:
    start: date
    end: date
    days: int
    event: str
    debt_byn: Decimal
    penalty_byn: Decimal
    formula: str = ""


@dataclass
class ActualPaymentDetail:
    pay_date: date
    byn: Decimal
    rate: Decimal
    usd_equiv: Decimal


@dataclass
class DebtPeriodRow:
    n: int
    period_label: str
    due_label: str
    plan_usd: Decimal
    pay_date: Optional[date]
    pay_byn: Decimal
    pay_usd: Decimal
    pay_rate: Decimal
    remaining_usd: Decimal


@dataclass
class TimelineEvent:
    date: date
    event_type: str
    amount_byn: Decimal
    debt_after: Decimal  # итого к взысканию: остаток долга + накопленная пеня
    description: str
    principal_after: Decimal = Decimal("0")
    penalty_total: Decimal = Decimal("0")
    prepayment_after: Decimal = Decimal("0")


@dataclass
class CalcResult:
    planned_rows: list[PlannedRow] = field(default_factory=list)
    total_planned_usd: Decimal = Decimal("0")
    total_planned_byn: Decimal = Decimal("0")
    total_paid_byn: Decimal = Decimal("0")
    total_paid_usd: Decimal = Decimal("0")
    actual_details: list[ActualPaymentDetail] = field(default_factory=list)
    debt_byn: Decimal = Decimal("0")
    penalty_periods: list[PenaltyPeriod] = field(default_factory=list)
    total_penalty_byn: Decimal = Decimal("0")
    total_days: int = 0
    total_claim_byn: Decimal = Decimal("0")
    rate_on_calc_date: Optional[Decimal] = None
    debt_usd_equiv: Optional[Decimal] = None
    timeline: list[TimelineEvent] = field(default_factory=list)
    penalty_rate_pct: Decimal = Decimal("0")
    calendar_sources: dict[int, str] = field(default_factory=dict)
    prepayment_byn: Decimal = Decimal("0")
    prepayment_usd: Decimal = Decimal("0")
    debt_period_rows: list[DebtPeriodRow] = field(default_factory=list)


_MONTHS_RU = (
    "", "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
)


def _period_label(d: date) -> str:
    return f"{_MONTHS_RU[d.month]} {d.year}"


def _apply_prepayment_usd(
    planned_usd: Decimal, prepayment_usd: Decimal,
) -> tuple[Decimal, Decimal, Decimal]:
    """Зачёт аванса в USD. Возвращает (usd к начислению, остаток аванса, зачтено USD)."""
    if prepayment_usd <= 0 or planned_usd <= 0:
        return planned_usd, prepayment_usd, Decimal("0")
    applied = min(prepayment_usd, planned_usd)
    return planned_usd - applied, prepayment_usd - applied, applied


def _apply_prepayment(debt: Decimal, prepayment: Decimal) -> tuple[Decimal, Decimal, Decimal]:
    """Списать предоплату в счёт долга. Возвращает (debt, prepayment, applied)."""
    if prepayment <= 0 or debt <= 0:
        return debt, prepayment, Decimal("0")
    applied = min(prepayment, debt)
    return debt - applied, prepayment - applied, applied


def _build_debt_period_rows(
    planned_rows: list[PlannedRow],
    actual_details: list[ActualPaymentDetail],
) -> list[DebtPeriodRow]:
    """Таблица «Сумма основного долга» — последовательное сопоставление периодов и оплат."""
    pay_idx = 0
    prepay_usd = Decimal("0")
    rows: list[DebtPeriodRow] = []

    for i, pr in enumerate(planned_rows, 1):
        need_usd, prepay_usd, _ = _apply_prepayment_usd(pr.usd, prepay_usd)

        pay_date: Optional[date] = None
        pay_byn = Decimal("0")
        pay_usd = Decimal("0")
        pay_rate = Decimal("0")
        remaining = need_usd

        if pay_idx < len(actual_details):
            pd = actual_details[pay_idx]
            pay_idx += 1
            pay_date = pd.pay_date
            pay_byn = pd.byn
            pay_usd = pd.usd_equiv
            pay_rate = pd.rate
            applied = min(pd.usd_equiv, need_usd)
            remaining = need_usd - applied
            prepay_usd += pd.usd_equiv - applied
        else:
            # как в Расчеты.docx: без привязанной оплаты — полный план периода
            remaining = pr.usd

        rows.append(
            DebtPeriodRow(
                n=i,
                period_label=_period_label(pr.due_date),
                due_label=f"до {pr.due_date:%d.%m.%Y}",
                plan_usd=pr.usd,
                pay_date=pay_date,
                pay_byn=pay_byn,
                pay_usd=pay_usd,
                pay_rate=pay_rate,
                remaining_usd=_money(remaining),
            )
        )

    return rows


def _days_inclusive(start: date, end: date) -> int:
    if end < start:
        return 0
    return (end - start).days + 1


def calculate(
    planned: list[PlannedPayment],
    actual: list[ActualPayment],
    penalty_rate_pct: Decimal,
    calc_date: date,
    manual_rates: Optional[dict[date, float]] = None,
) -> CalcResult:
    manual_rates = manual_rates or {}
    result = CalcResult()

    years: set[int] = {calc_date.year}
    for pp in planned:
        years.add(pp.due_date.year)
    for ap in actual:
        years.add(ap.pay_date.year)
    result.calendar_sources = preload_years(years)

    planned_sorted = sorted(planned, key=lambda p: p.due_date)
    actual_sorted = sorted(actual, key=lambda p: p.pay_date)

    debt = Decimal("0")
    for pp in planned_sorted:
        adj = adjust_due_date(pp.due_date)
        reason = ""
        if adj != pp.due_date:
            reason = shift_info(pp.due_date) or "выходной/праздник"
        rate = _rate(_d(get_usd_rate_safe(adj, manual_rates)))
        byn = _money(pp.usd * rate)
        result.planned_rows.append(
            PlannedRow(
                due_date=pp.due_date,
                adjusted_due_date=adj,
                usd=pp.usd,
                rate=rate,
                byn=byn,
                shift_reason=reason,
            )
        )
        result.total_planned_usd += pp.usd
        result.total_planned_byn += byn

    for ap in actual_sorted:
        result.total_paid_byn += ap.byn
        try:
            pay_rate = _rate(_d(get_usd_rate_safe(ap.pay_date, manual_rates)))
            usd_eq = _money(ap.byn / pay_rate) if pay_rate else Decimal("0")
        except RuntimeError:
            pay_rate = Decimal("0")
            usd_eq = Decimal("0")
        result.total_paid_usd += usd_eq
        result.actual_details.append(
            ActualPaymentDetail(
                pay_date=ap.pay_date,
                byn=ap.byn,
                rate=pay_rate,
                usd_equiv=usd_eq,
            )
        )

    result.penalty_rate_pct = penalty_rate_pct

    # События: (дата, порядок, тип, сумма, описание)
    # accrual=0, payment=1 — в один день сначала начисление, потом оплата
    events: list[tuple[date, int, str, Decimal, str]] = []
    for i, row in enumerate(result.planned_rows, 1):
        events.append(
            (
                row.adjusted_due_date,
                0,
                "accrual",
                row.byn,
                f"Начисление по графику №{i} ({row.usd} USD × {row.rate})",
            )
        )
    for ap in actual_sorted:
        events.append(
            (
                ap.pay_date,
                1,
                "payment",
                ap.byn,
                f"Оплата {ap.byn} BYN",
            )
        )
    events.sort(key=lambda e: (e[0], e[1]))

    debt = Decimal("0")
    prepayment_usd = Decimal("0")
    cumulative_penalty = Decimal("0")
    penalty_started = False
    period_start: Optional[date] = None
    balance = Decimal("0")

    def _total_claim() -> Decimal:
        return _money(debt + cumulative_penalty)

    def _add_timeline(
        ev_date: date,
        event_type: str,
        amount: Decimal,
        description: str,
    ) -> None:
        result.timeline.append(
            TimelineEvent(
                date=ev_date,
                event_type=event_type,
                amount_byn=amount,
                debt_after=_total_claim(),
                description=description,
                principal_after=_money(debt),
                penalty_total=_money(cumulative_penalty),
                prepayment_after=_money(prepayment_usd),
            )
        )

    def close_period(end: date, event_desc: str) -> None:
        nonlocal balance, cumulative_penalty
        if not penalty_started or period_start is None or end < period_start:
            return
        if balance <= 0:
            return
        days = _days_inclusive(period_start, end)
        if days <= 0:
            return
        pen = _money(balance * penalty_rate_pct / Decimal("100") * days)
        rate_coef = penalty_rate_pct / Decimal("100")
        formula = f"{balance:.2f} × {rate_coef} × {days} = {pen:.2f}"
        result.penalty_periods.append(
            PenaltyPeriod(
                start=period_start,
                end=end,
                days=days,
                event=event_desc,
                debt_byn=balance,
                penalty_byn=pen,
                formula=formula,
            )
        )
        result.total_penalty_byn += pen
        result.total_days += days
        cumulative_penalty += pen
        _add_timeline(
            end,
            "Пеня",
            pen,
            f"{period_start:%d.%m.%Y}–{end:%d.%m.%Y}, {days} дн.: {formula}",
        )

    accrual_idx = 0
    for ev_date, _, ev_type, amount, desc in events:
        if ev_type == "accrual":
            if penalty_started and period_start is not None:
                close_period(ev_date - timedelta(days=1), desc)
            pr = result.planned_rows[accrual_idx]
            accrual_idx += 1
            net_usd, prepayment_usd, applied_usd = _apply_prepayment_usd(pr.usd, prepayment_usd)
            accrual_byn = _money(net_usd * pr.rate)
            debt += accrual_byn
            if applied_usd > 0:
                desc = f"{desc} (зачёт аванса {applied_usd:.2f} USD)"
            balance = debt
            _add_timeline(ev_date, "Начисление", accrual_byn, desc)
            if debt > 0:
                penalty_started = True
                period_start = ev_date + timedelta(days=1)
        else:
            if debt > 0:
                close_period(ev_date, desc)
            to_debt = min(amount, debt)
            debt -= to_debt
            excess_byn = amount - to_debt
            to_prepay_usd = Decimal("0")
            if excess_byn > 0:
                ap_detail = next(
                    (d for d in result.actual_details if d.pay_date == ev_date and d.byn == amount),
                    None,
                )
                if ap_detail and ap_detail.rate > 0:
                    to_prepay_usd = _money(excess_byn / ap_detail.rate)
                prepayment_usd += to_prepay_usd
            balance = debt
            if to_prepay_usd > 0 and to_debt == 0:
                ev_type_label = "Предоплата"
                desc = (
                    f"Предоплата {excess_byn} BYN ({to_prepay_usd:.2f} USD) "
                    f"(остаток аванса {prepayment_usd:.2f} USD)"
                )
            elif to_prepay_usd > 0:
                ev_type_label = "Оплата"
                desc = (
                    f"Оплата {amount} BYN "
                    f"(в долг {to_debt}, в аванс {to_prepay_usd:.2f} USD / {excess_byn} BYN)"
                )
            else:
                ev_type_label = "Оплата"
            _add_timeline(ev_date, ev_type_label, amount, desc)
            if debt > 0:
                period_start = ev_date + timedelta(days=1)
            elif penalty_started:
                period_start = ev_date + timedelta(days=1)

    if penalty_started and period_start is not None and calc_date >= period_start:
        close_period(calc_date, "Дата расчёта")

    result.debt_byn = _money(debt)
    result.prepayment_usd = _money(prepayment_usd)
    result.debt_period_rows = _build_debt_period_rows(result.planned_rows, result.actual_details)
    result.total_penalty_byn = _money(cumulative_penalty)
    result.total_claim_byn = _money(result.debt_byn + result.total_penalty_byn)
    try:
        result.rate_on_calc_date = _rate(_d(get_usd_rate_safe(calc_date, manual_rates)))
        if result.rate_on_calc_date > 0:
            result.debt_usd_equiv = _money(result.debt_byn / result.rate_on_calc_date)
            result.prepayment_byn = _money(prepayment_usd * result.rate_on_calc_date)
    except RuntimeError:
        result.prepayment_byn = Decimal("0")

    return result
