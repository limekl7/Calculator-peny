"""GUI калькулятора задолженности и пени."""

from __future__ import annotations

import threading
import tkinter as tk
from datetime import date
from decimal import Decimal, InvalidOperation
from tkinter import filedialog, messagebox, ttk

from by_calendar import calendar_status_message, fetch_calendar, get_calendar
from calc_engine import ActualPayment, CalcResult, PlannedPayment, calculate
from excel_export import export_to_excel
from word_export import export_to_word
from io_utils import (
    delete_named_data,
    import_excel_input,
    import_table_from_excel,
    list_saved_data,
    load_named_data,
    parse_date,
    parse_decimal,
    save_named_data,
)
from widgets import (
    DataTable,
    DateEntry,
    MetricCard,
    MoneyEntry,
    ResultTable,
    apply_theme,
)


class CalculatorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Калькулятор задолженности и пени")
        self.geometry("1180x780")
        self.minsize(960, 640)

        apply_theme(self)

        self.result: CalcResult | None = None
        self._last_actual: list[ActualPayment] = []
        self._calc_running = False

        self._build_toolbar()
        self._build_notebook()
        self._build_statusbar()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── layout ──────────────────────────────────────────────────────────

    def _build_toolbar(self) -> None:
        bar = ttk.Frame(self, padding=(10, 8, 10, 0))
        bar.pack(fill="x")

        ttk.Button(bar, text="▶  Рассчитать", style="Accent.TButton", command=self.do_calc).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(bar, text="Пример", command=self.load_sample).pack(side="left", padx=3)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="Импорт Excel", command=self.import_excel).pack(side="left", padx=3)
        ttk.Button(bar, text="Экспорт в Excel", command=self.do_export).pack(side="left", padx=3)
        ttk.Button(bar, text="Экспорт в Word", command=self.do_export_word).pack(side="left", padx=3)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="Сохранить данные", command=self.save_data).pack(side="left", padx=3)
        ttk.Button(bar, text="Загрузить данные", command=self.load_data).pack(side="left", padx=3)
        ttk.Button(bar, text="Удалить сохранение", command=self.delete_data).pack(side="left", padx=3)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="Обновить календарь РБ", command=self.refresh_calendars).pack(side="left", padx=3)

    def _build_notebook(self) -> None:
        self.nb = ttk.Notebook(self, padding=4)
        self.nb.pack(fill="both", expand=True, padx=10, pady=8)

        tabs = [
            ("input", "① Ввод данных", self._build_input_tab),
            ("planned", "② График и курсы", self._build_planned_tab),
            ("payments", "③ Оплаты", self._build_payments_tab),
            ("penalty", "④ Пени", self._build_penalty_tab),
            ("timeline", "⑤ Лента событий", self._build_timeline_tab),
            ("summary", "⑥ Итоги", self._build_summary_tab),
        ]
        for _id, title, builder in tabs:
            frame = ttk.Frame(self.nb)
            self.nb.add(frame, text=title)
            builder(frame)

    def _build_statusbar(self) -> None:
        self.status_var = tk.StringVar(value="Готов к работе")
        ttk.Label(self, textvariable=self.status_var, style="Status.TLabel").pack(
            fill="x", side="bottom"
        )

    # ── tabs ────────────────────────────────────────────────────────────

    def _build_input_tab(self, parent: ttk.Frame) -> None:
        top = ttk.LabelFrame(parent, text="Реквизиты договора", padding=10)
        top.pack(fill="x", padx=6, pady=6)
        top.columnconfigure(1, weight=1)
        top.columnconfigure(3, weight=1)
        top.columnconfigure(5, weight=1)

        self.vars: dict[str, tk.StringVar] = {}

        def add_field(row: int, col: int, key: str, label: str, widget_factory):
            ttk.Label(top, text=label, anchor="e").grid(
                row=row, column=col * 2, sticky="e", padx=(8, 4), pady=4
            )
            var = tk.StringVar()
            var.set({"calc_date": date.today().strftime("%d.%m.%Y"), "penalty_rate": "0.2"}.get(key, ""))
            self.vars[key] = var
            w = widget_factory(var)
            w.grid(row=row, column=col * 2 + 1, sticky="ew", padx=(0, 12), pady=4)

        add_field(0, 0, "contract_num", "Номер:", lambda v: ttk.Entry(top, textvariable=v))
        add_field(0, 1, "contract_name", "Название:", lambda v: ttk.Entry(top, textvariable=v))
        add_field(0, 2, "contract_date", "Дата заключения:", lambda v: DateEntry(top, textvariable=v))

        add_field(1, 0, "debtor", "Должник:", lambda v: ttk.Entry(top, textvariable=v))
        add_field(1, 1, "calc_date", "Дата расчёта:", lambda v: DateEntry(top, textvariable=v))
        add_field(1, 2, "penalty_rate", "Ставка пени (%/день):", lambda v: MoneyEntry(top, textvariable=v, decimals=4))

        paned = ttk.PanedWindow(parent, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        left = ttk.LabelFrame(paned, text="График плановых платежей", padding=6)
        right = ttk.LabelFrame(paned, text="Фактические платежи", padding=6)
        paned.add(left, weight=1)
        paned.add(right, weight=1)

        self.planned_table = DataTable(
            left,
            [
                ("due", "Срок оплаты", 110, "center"),
                ("usd", "USD", 90, "e"),
                ("note", "Примечание", 140, "w"),
            ],
            height=14,
            col_types={"due": "date", "usd": "money", "note": "text"},
        )
        self.planned_table.pack(fill="both", expand=True)

        self.actual_table = DataTable(
            right,
            [
                ("date", "Дата оплаты", 110, "center"),
                ("byn", "BYN", 100, "e"),
                ("note", "Примечание", 140, "w"),
            ],
            height=14,
            col_types={"date": "date", "byn": "money", "note": "text"},
        )
        self.actual_table.pack(fill="both", expand=True)

    def _build_planned_tab(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.pack(fill="x", padx=8, pady=(8, 4))
        ttk.Label(
            hdr,
            text="Фиксация обязательств: курс НБРБ на дату с учётом переноса (ст. 194 ГК РБ)",
            style="Muted.TLabel",
        ).pack(side="left")
        self.calendar_info_var = tk.StringVar(value="")
        ttk.Label(hdr, textvariable=self.calendar_info_var, style="Warning.TLabel").pack(side="right")

        self.planned_result = ResultTable(
            parent,
            [
                ("n", "№", 36, "center"),
                ("due", "Срок по договору", 100, "center"),
                ("adj", "С переносом", 100, "center"),
                ("shift", "Причина", 140, "w"),
                ("usd", "USD", 72, "e"),
                ("rate", "Курс НБРБ", 72, "e"),
                ("byn", "BYN", 82, "e"),
                ("cum", "Σ BYN", 82, "e"),
            ],
            height=18,
        )
        self.planned_result.pack(fill="both", expand=True, padx=6, pady=6)

    def _build_payments_tab(self, parent: ttk.Frame) -> None:
        ttk.Label(
            parent,
            text="Сверка оплат: эквивалент в USD по курсу НБРБ на дату каждого платежа",
            style="Muted.TLabel",
        ).pack(anchor="w", padx=8, pady=(8, 4))

        self.payments_result = ResultTable(
            parent,
            [
                ("n", "№", 40, "center"),
                ("date", "Дата", 100, "center"),
                ("byn", "Оплачено BYN", 100, "e"),
                ("rate", "Курс", 80, "e"),
                ("usd", "Экв. USD", 90, "e"),
                ("cum_byn", "Σ оплат BYN", 100, "e"),
                ("cum_usd", "Σ экв. USD", 100, "e"),
            ],
            height=14,
        )
        self.payments_result.pack(fill="both", expand=True, padx=6, pady=6)

        recon = ttk.LabelFrame(parent, text="Сверка USD (для сопоставления с таблицей долга)", padding=8)
        recon.pack(fill="x", padx=6, pady=(0, 8))
        self.recon_var = tk.StringVar(value="Выполните расчёт")
        ttk.Label(recon, textvariable=self.recon_var, wraplength=1050).pack(anchor="w")

    def _build_penalty_tab(self, parent: ttk.Frame) -> None:
        filter_frame = ttk.Frame(parent, padding=(8, 8, 8, 0))
        filter_frame.pack(fill="x")
        ttk.Label(filter_frame, text="Поиск:").pack(side="left")
        self.penalty_filter = tk.StringVar()
        self.penalty_filter.trace_add("write", lambda *_: self._filter_penalty())
        ttk.Entry(filter_frame, textvariable=self.penalty_filter, width=30).pack(side="left", padx=6)

        self.penalty_result = ResultTable(
            parent,
            [
                ("n", "№", 36, "center"),
                ("start", "Начало", 90, "center"),
                ("end", "Конец", 90, "center"),
                ("days", "Дней", 50, "center"),
                ("debt", "Долг BYN", 90, "e"),
                ("formula", "Формула", 260, "w"),
                ("penalty", "Пеня BYN", 90, "e"),
                ("event", "Событие", 200, "w"),
            ],
            height=16,
        )
        self.penalty_result.pack(fill="both", expand=True, padx=6, pady=6)
        self._penalty_rows_cache: list[tuple] = []

    def _build_timeline_tab(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.pack(fill="x", padx=8, pady=(8, 4))
        ttk.Label(
            hdr,
            text="Хронология · ИТОГО = долг + пеня на дату события",
            style="Title.TLabel",
        ).pack(side="left")
        legend = ttk.Frame(hdr)
        legend.pack(side="right")
        for label, color in (
            ("Начисление", "#dbeafe"),
            ("Оплата", "#d1fae5"),
            ("Аванс", "#fef3c7"),
            ("Пеня", "#fee2e2"),
        ):
            f = tk.Frame(legend, bg=color, width=14, height=14)
            f.pack(side="left", padx=(8, 2), pady=2)
            f.pack_propagate(False)
            ttk.Label(legend, text=label, style="Muted.TLabel").pack(side="left", padx=(0, 4))

        self.timeline_result = ResultTable(
            parent,
            [
                ("n", "№", 32, "center"),
                ("date", "Дата", 84, "center"),
                ("type", "Событие", 92, "center"),
                ("amount", "± Сумма", 88, "e"),
                ("total", "ИТОГО", 88, "e"),
                ("principal", "Долг", 76, "e"),
                ("penalty", "Пеня", 76, "e"),
                ("prepay", "Аванс USD", 76, "e"),
                ("desc", "Комментарий", 220, "w"),
            ],
            height=18,
            rowheight=32,
            tree_style="Timeline.Treeview",
        )
        tr = self.timeline_result
        tr.add_tag_style("acc", background="#dbeafe", foreground="#1e3a8a")
        tr.add_tag_style("pay", background="#d1fae5", foreground="#065f46")
        tr.add_tag_style("pre", background="#fef3c7", foreground="#92400e")
        tr.add_tag_style("pen", background="#fee2e2", foreground="#991b1b")
        tr.pack(fill="both", expand=True, padx=6, pady=6)

    def _build_summary_tab(self, parent: ttk.Frame) -> None:
        cards = ttk.Frame(parent, padding=10)
        cards.pack(fill="x")

        self.card_planned = MetricCard(cards, "Обязательства (BYN)")
        self.card_paid = MetricCard(cards, "Оплачено (BYN)")
        self.card_debt = MetricCard(cards, "Остаток долга")
        self.card_penalty = MetricCard(cards, "Пеня")
        self.card_total = MetricCard(cards, "ИТОГО к взысканию")

        for i, card in enumerate(
            [self.card_planned, self.card_paid, self.card_debt, self.card_penalty, self.card_total]
        ):
            card.grid(row=0, column=i, padx=6, sticky="nsew")
            cards.columnconfigure(i, weight=1)

        detail = ttk.LabelFrame(parent, text="Детализация для сверки", padding=10)
        detail.pack(fill="both", expand=True, padx=10, pady=10)
        self.summary_text = tk.Text(
            detail, height=16, wrap="word", font=("Consolas", 10),
            bg="#ffffff", relief="flat", padx=8, pady=8,
        )
        sb = ttk.Scrollbar(detail, command=self.summary_text.yview)
        self.summary_text.configure(yscrollcommand=sb.set)
        self.summary_text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.summary_text.insert("1.0", "Нажмите «Рассчитать» для получения итогов.")
        self.summary_text.configure(state="disabled")

    # ── data ops ───────────────────────────────────────────────────────

    def load_sample(self) -> None:
        self.vars["contract_num"].set("б/н")
        self.vars["contract_name"].set("Договор аренды оборудования")
        self.vars["contract_date"].set("01.11.2020")
        self.vars["debtor"].set("ООО «Пример»")
        self.vars["calc_date"].set("18.06.2026")
        self.vars["penalty_rate"].set("0.2")

        self.planned_table.clear_silent()
        for d in [
            "10.12.2020", "10.01.2021", "10.02.2021", "10.03.2021",
            "10.04.2021", "10.05.2021", "10.06.2021", "10.07.2021",
            "10.08.2021", "10.09.2021", "10.10.2021", "10.11.2021", "30.11.2021",
        ]:
            self.planned_table.add_row((d, "996.00", ""))

        self.actual_table.clear_silent()
        for d, amt in [
            ("15.03.2021", "3000.00"), ("20.06.2021", "5000.00"),
            ("10.09.2021", "4000.00"), ("15.12.2021", "3500.00"),
        ]:
            self.actual_table.add_row((d, amt, ""))

        self.status_var.set("Загружен пример — нажмите «Рассчитать»")

    def _collect_inputs(self):
        planned = []
        for row in self.planned_table.get_rows():
            if not row[0].strip():
                continue
            planned.append(PlannedPayment(due_date=parse_date(row[0]), usd=parse_decimal(row[1])))
        actual = []
        for row in self.actual_table.get_rows():
            if not row[0].strip():
                continue
            actual.append(ActualPayment(pay_date=parse_date(row[0]), byn=parse_decimal(row[1])))
        if not planned:
            raise ValueError("Добавьте хотя бы один плановый платёж")
        return (
            planned, actual,
            parse_date(self.vars["calc_date"].get()),
            parse_decimal(self.vars["penalty_rate"].get()),
        )

    def do_calc(self) -> None:
        if self._calc_running:
            return
        try:
            planned, actual, calc_date, penalty_rate = self._collect_inputs()
        except (ValueError, InvalidOperation) as exc:
            messagebox.showerror("Ошибка ввода", str(exc))
            return

        self._calc_running = True
        self.status_var.set("Расчёт… загрузка курсов НБРБ")
        self.nb.select(1)  # переключить на график

        def worker():
            err = None
            result = None
            try:
                result = calculate(planned, actual, penalty_rate, calc_date)
            except Exception as exc:
                err = exc
            self.after(0, lambda: self._on_calc_done(result, actual, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_calc_done(self, result: CalcResult | None, actual: list[ActualPayment], err: Exception | None) -> None:
        self._calc_running = False
        if err:
            self.status_var.set(f"Ошибка: {err}")
            messagebox.showerror("Ошибка расчёта", str(err))
            return

        self.result = result
        self._last_actual = actual
        self._fill_results(result)
        self.status_var.set(
            f"Расчёт выполнен · долг {result.debt_byn:.2f} BYN · "
            f"пеня {result.total_penalty_byn:.2f} BYN · итого {result.total_claim_byn:.2f} BYN"
        )

    def _fill_results(self, r: CalcResult) -> None:
        # ── planned tab ──
        cum = Decimal("0")
        planned_rows = []
        for i, pr in enumerate(r.planned_rows, 1):
            cum += pr.byn
            shift = pr.shift_reason if pr.adjusted_due_date != pr.due_date else ""
            planned_rows.append((
                i,
                pr.due_date.strftime("%d.%m.%Y"),
                pr.adjusted_due_date.strftime("%d.%m.%Y"),
                shift,
                f"{pr.usd:.2f}",
                f"{pr.rate:.4f}",
                f"{pr.byn:.2f}",
                f"{cum:.2f}",
            ))
        self.planned_result.add_rows(
            planned_rows,
            total_row=("", "", "", "ИТОГО", f"{r.total_planned_usd:.2f}", "",
                        f"{r.total_planned_byn:.2f}", ""),
        )

        # ── payments tab ──
        cum_byn = Decimal("0")
        cum_usd = Decimal("0")
        pay_rows = []
        for i, pd in enumerate(r.actual_details, 1):
            cum_byn += pd.byn
            cum_usd += pd.usd_equiv
            pay_rows.append((
                i,
                pd.pay_date.strftime("%d.%m.%Y"),
                f"{pd.byn:.2f}",
                f"{pd.rate:.4f}",
                f"{pd.usd_equiv:.2f}",
                f"{cum_byn:.2f}",
                f"{cum_usd:.2f}",
            ))
        self.payments_result.add_rows(
            pay_rows,
            total_row=("", "ИТОГО", f"{r.total_paid_byn:.2f}", "",
                        f"{r.total_paid_usd:.2f}", "", ""),
        )

        debt_usd_str = f"{r.debt_usd_equiv:.2f}" if r.debt_usd_equiv else "—"
        rate_str = f"{r.rate_on_calc_date:.4f}" if r.rate_on_calc_date else "—"
        recon = (
            f"План USD: {r.total_planned_usd:.2f}  |  "
            f"Оплачено экв. USD: {r.total_paid_usd:.2f}  |  "
            f"Остаток USD (на {self.vars['calc_date'].get()}, курс {rate_str}): {debt_usd_str}  |  "
            f"Остаток BYN: {r.debt_byn:.2f}  |  "
            f"Проверка BYN: {r.total_planned_byn:.2f} − {r.total_paid_byn:.2f} = "
            f"{r.total_planned_byn - r.total_paid_byn:.2f}"
        )
        if r.prepayment_usd > 0:
            recon += f"  |  Нераспределённый аванс: {r.prepayment_usd:.2f} USD ({r.prepayment_byn:.2f} BYN)"
        elif r.prepayment_byn > 0:
            recon += f"  |  Нераспределённый аванс: {r.prepayment_byn:.2f} BYN"
        self.recon_var.set(recon)

        # ── penalty tab ──
        self._penalty_rows_cache = []
        for i, pp in enumerate(r.penalty_periods, 1):
            self._penalty_rows_cache.append((
                i,
                pp.start.strftime("%d.%m.%Y"),
                pp.end.strftime("%d.%m.%Y"),
                pp.days,
                f"{pp.debt_byn:.2f}",
                pp.formula,
                f"{pp.penalty_byn:.2f}",
                pp.event,
            ))
        self.penalty_filter.set("")
        self._filter_penalty()

        # ── timeline ──
        _TL_TAG = {
            "Начисление": "acc",
            "Оплата": "pay",
            "Предоплата": "pre",
            "Пеня": "pen",
        }
        tl_rows: list[tuple] = []
        tl_tags: list[str] = []
        for i, ev in enumerate(r.timeline, 1):
            if ev.event_type in ("Оплата", "Предоплата"):
                sign = "−"
            else:
                sign = "+"
            tl_rows.append((
                i,
                ev.date.strftime("%d.%m.%Y"),
                ev.event_type,
                f"{sign}{ev.amount_byn:,.2f}".replace(",", " "),
                f"{ev.debt_after:,.2f}".replace(",", " "),
                f"{ev.principal_after:,.2f}".replace(",", " "),
                f"{ev.penalty_total:,.2f}".replace(",", " "),
                f"{ev.prepayment_after:,.2f}".replace(",", " ") if ev.prepayment_after else "—",
                ev.description,
            ))
            tl_tags.append(_TL_TAG.get(ev.event_type, ResultTable.TAG_EVEN))
        self.timeline_result.add_rows(
            tl_rows,
            row_tags=tl_tags,
            total_row=(
                "",
                "",
                "ИТОГО",
                "",
                f"{r.total_claim_byn:,.2f}".replace(",", " "),
                f"{r.debt_byn:,.2f}".replace(",", " "),
                f"{r.total_penalty_byn:,.2f}".replace(",", " "),
                f"{r.prepayment_usd:,.2f}".replace(",", " ") if r.prepayment_usd else "—",
                "долг + пеня на дату расчёта",
            ),
        )

        # ── summary cards ──
        self.card_planned.set(f"{r.total_planned_byn:,.2f}".replace(",", " "), f"{r.total_planned_usd:.2f} USD")
        self.card_paid.set(f"{r.total_paid_byn:,.2f}".replace(",", " "), f"экв. {r.total_paid_usd:.2f} USD")
        debt_sub = f"{r.debt_usd_equiv:.2f} USD" if r.debt_usd_equiv else ""
        self.card_debt.set(f"{r.debt_byn:,.2f} BYN".replace(",", " "), debt_sub)
        self.card_penalty.set(f"{r.total_penalty_byn:,.2f}".replace(",", " "), f"{r.total_days} дней просрочки")
        self.card_total.set(f"{r.total_claim_byn:,.2f} BYN".replace(",", " "), "долг + пеня")

        lines = [
            "═══ СВЕРКА РАСЧЁТА ═══",
            "",
            f"Договор: {self.vars['contract_name'].get()}  № {self.vars['contract_num'].get()}",
            f"Дата расчёта: {self.vars['calc_date'].get()}    Ставка пени: {r.penalty_rate_pct}%/день",
            "",
            "── Основной долг ──",
            f"  Зафиксировано (BYN):     {r.total_planned_byn:>12.2f}  ({r.total_planned_usd:.2f} USD)",
            f"  Оплачено (BYN):          {r.total_paid_byn:>12.2f}  (экв. {r.total_paid_usd:.2f} USD)",
            f"  Остаток (BYN):           {r.debt_byn:>12.2f}",
        ]
        if r.prepayment_usd > 0:
            lines.append(f"  Нераспред. аванс (USD):  {r.prepayment_usd:>12.2f}  ({r.prepayment_byn:.2f} BYN)")
        elif r.prepayment_byn > 0:
            lines.append(f"  Нераспред. аванс (BYN):  {r.prepayment_byn:>12.2f}")
        if r.debt_usd_equiv and r.rate_on_calc_date:
            lines += [
                f"  Курс на дату расчёта:    {r.rate_on_calc_date:.4f}",
                f"  Остаток (USD экв.):      {r.debt_usd_equiv:>12.2f}",
            ]
        lines += [
            f"  Проверка: {r.total_planned_byn:.2f} − {r.total_paid_byn:.2f} = {r.total_planned_byn - r.total_paid_byn:.2f}",
            "",
            "── Пеня ──",
            f"  Подпериодов:             {len(r.penalty_periods):>12}",
            f"  Всего дней просрочки:    {r.total_days:>12}",
            f"  Начислено пени (BYN):    {r.total_penalty_byn:>12.2f}",
            "",
            "── Итого ──",
            f"  Долг + пеня (BYN):       {r.total_claim_byn:>12.2f}",
            "",
            "── Топ-5 периодов по пене ──",
        ]
        top = sorted(r.penalty_periods, key=lambda p: p.penalty_byn, reverse=True)[:5]
        for pp in top:
            lines.append(
                f"  {pp.start:%d.%m.%Y}–{pp.end:%d.%m.%Y}  "
                f"{pp.days}д  {pp.penalty_byn:.2f} BYN  ({pp.formula})"
            )

        self.summary_text.configure(state="normal")
        self.summary_text.delete("1.0", "end")
        self.summary_text.insert("1.0", "\n".join(lines))
        self.summary_text.configure(state="disabled")

        cal_msg = calendar_status_message(r.calendar_sources)
        self.calendar_info_var.set(cal_msg)
        if any("fallback" in s for s in r.calendar_sources.values()):
            self.calendar_info_var.set(cal_msg + " ⚠ нет официальных переносов")

    def refresh_calendars(self) -> None:
        """Принудительно обновить календари с xmlcalendar.ru."""
        years = {date.today().year, date.today().year + 1}
        try:
            planned, actual, calc_date, _ = self._collect_inputs()
            for p in planned:
                years.add(p.due_date.year)
            for a in actual:
                years.add(a.pay_date.year)
            years.add(calc_date.year)
        except (ValueError, InvalidOperation):
            pass

        self.status_var.set("Обновление календарей РБ…")
        get_calendar.cache_clear()

        def worker():
            results = []
            for year in sorted(years):
                cal = fetch_calendar(year, force=True)
                get_calendar.cache_clear()
                get_calendar(year)
                results.append(f"{year}: {cal.source}")
            msg = "Календари обновлены — " + ", ".join(results)
            self.after(0, lambda: self.status_var.set(msg))

        threading.Thread(target=worker, daemon=True).start()

    def _filter_penalty(self) -> None:
        q = self.penalty_filter.get().strip().lower()
        rows = self._penalty_rows_cache
        if q:
            rows = [r for r in rows if any(q in str(c).lower() for c in r)]
        total_pen = sum(float(r[6]) for r in rows) if rows else 0
        total_days = sum(int(r[3]) for r in rows) if rows else 0
        self.penalty_result.add_rows(
            rows,
            total_row=("", "", "ИТОГО", total_days, "", "", f"{total_pen:.2f}", ""),
        )

    # ── import / export / project ──────────────────────────────────────

    def import_excel(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if not path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True, data_only=True)
            sheets = wb.sheetnames
            wb.close()

            if "Ввод данных" in sheets or "Плановые" in sheets or "Оплаты" in sheets:
                data = import_excel_input(path)
                for k, v in data.get("contract", {}).items():
                    if k in self.vars and v:
                        self.vars[k].set(v)
                if data.get("planned"):
                    self.planned_table.set_rows([
                        (r[0], r[1], r[2] if len(r) > 2 else "") for r in data["planned"]
                    ])
                if data.get("actual"):
                    self.actual_table.set_rows([
                        (r[0], r[1], r[2] if len(r) > 2 else "") for r in data["actual"]
                    ])
            else:
                dlg = _SheetPicker(self, sheets)
                self.wait_window(dlg)
                if not dlg.selected:
                    return
                rows = import_table_from_excel(path, dlg.selected)
                target = messagebox.askyesno(
                    "Куда импортировать?",
                    f"Лист «{dlg.selected}» → График плановых платежей?\n\n"
                    "Да = график, Нет = фактические оплаты",
                )
                table = self.planned_table if target else self.actual_table
                table.set_rows([(r[0], r[1], r[2] if len(r) > 2 else "") for r in rows])

            self.result = None
            self.nb.select(0)
            self.status_var.set(f"Импортировано из {path}")
        except Exception as exc:
            messagebox.showerror("Ошибка импорта", str(exc))

    def do_export(self) -> None:
        if not self.result:
            messagebox.showinfo("Экспорт", "Сначала выполните расчёт")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile="расчет_задолженности.xlsx",
        )
        if not path:
            return
        try:
            export_to_excel(
                path, self.result,
                contract_number=self.vars["contract_num"].get(),
                contract_name=self.vars["contract_name"].get(),
                contract_date=self.vars["contract_date"].get(),
                debtor=self.vars["debtor"].get(),
                calc_date=parse_date(self.vars["calc_date"].get()),
                penalty_rate=parse_decimal(self.vars["penalty_rate"].get()),
                planned_rows=[tuple(r) for r in self.planned_table.get_rows()],
                actual_rows=[tuple(r) for r in self.actual_table.get_rows()],
            )
            messagebox.showinfo("Экспорт", f"Сохранено:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc))

    def do_export_word(self) -> None:
        if not self.result:
            messagebox.showinfo("Экспорт", "Сначала выполните расчёт")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word", "*.docx")],
            initialfile="расчет_задолженности.docx",
        )
        if not path:
            return
        try:
            export_to_word(
                path,
                self.result,
                calc_date=parse_date(self.vars["calc_date"].get()),
                penalty_rate=parse_decimal(self.vars["penalty_rate"].get()),
            )
            messagebox.showinfo("Экспорт", f"Сохранено:\n{path}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc))

    def save_data(self) -> None:
        dlg = _SaveDataDialog(self)
        self.wait_window(dlg)
        if not dlg.confirmed or not dlg.name:
            return
        data = {
            "contract": {k: v.get() for k, v in self.vars.items()},
            "planned": [list(r) for r in self.planned_table.get_rows()],
            "actual": [list(r) for r in self.actual_table.get_rows()],
        }
        try:
            entry = save_named_data(dlg.name, data)
            self.status_var.set(f"Данные сохранены: {entry['name']} ({entry['saved_at']})")
            messagebox.showinfo("Сохранено", f"«{entry['name']}»\n{entry['saved_at']}")
        except Exception as exc:
            messagebox.showerror("Ошибка", str(exc))

    def load_data(self) -> None:
        dlg = _LoadDataDialog(self)
        self.wait_window(dlg)
        if not dlg.selected_id:
            return
        try:
            data = load_named_data(dlg.selected_id)
            for k, v in data.get("contract", {}).items():
                if k in self.vars:
                    self.vars[k].set(v)
            self.planned_table.set_rows([tuple(r) for r in data.get("planned", [])])
            self.actual_table.set_rows([tuple(r) for r in data.get("actual", [])])
            self.result = None
            self.nb.select(0)
            name = data.get("name", dlg.selected_id)
            self.status_var.set(f"Загружены данные: {name}")
        except Exception as exc:
            messagebox.showerror("Ошибка", str(exc))

    def delete_data(self) -> None:
        dlg = _DeleteDataDialog(self)
        self.wait_window(dlg)
        if dlg.deleted:
            self.status_var.set(f"Удалено сохранений: {dlg.deleted}")

    def _on_close(self) -> None:
        self.destroy()


class _SaveDataDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Сохранить данные")
        self.confirmed = False
        self.name = ""
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Название сохранения:").grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.var = tk.StringVar()
        entry = ttk.Entry(frm, textvariable=self.var, width=40)
        entry.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        entry.focus_set()

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Сохранить", style="Accent.TButton", command=self._ok).pack(side="right")

        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())

    def _ok(self) -> None:
        name = self.var.get().strip()
        if not name:
            messagebox.showwarning("Название", "Введите название сохранения", parent=self)
            return
        self.name = name
        self.confirmed = True
        self.destroy()


class _LoadDataDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Загрузить данные")
        self.selected_id: str | None = None
        self.geometry("520x340")
        self.minsize(420, 280)
        self.transient(parent)
        self.grab_set()

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Выберите сохранение:", style="Title.TLabel").pack(anchor="w", pady=(0, 8))

        tree_frame = ttk.Frame(frm)
        tree_frame.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(
            tree_frame,
            columns=("name", "saved_at"),
            show="headings",
            height=10,
            selectmode="browse",
        )
        self.tree.heading("name", text="Название")
        self.tree.heading("saved_at", text="Дата и время")
        self.tree.column("name", width=260, anchor="w")
        self.tree.column("saved_at", width=180, anchor="center")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._entries = list_saved_data()
        for e in self._entries:
            self.tree.insert("", "end", iid=e["id"], values=(e["name"], e["saved_at"]))

        if self._entries:
            self.tree.selection_set(self._entries[0]["id"])
            self.tree.focus(self._entries[0]["id"])

        self.tree.bind("<Double-1>", lambda e: self._load())
        self.tree.bind("<Return>", lambda e: self._load())

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Удалить", command=self._delete).pack(side="right", padx=6)
        ttk.Button(btns, text="Загрузить", style="Accent.TButton", command=self._load).pack(side="right")

    def _load(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Выбор", "Выберите сохранение", parent=self)
            return
        self.selected_id = sel[0]
        self.destroy()

    def _delete(self) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        save_id = sel[0]
        name = self.tree.item(save_id, "values")[0]
        if not messagebox.askyesno("Удалить", f"Удалить «{name}»?", parent=self):
            return
        delete_named_data(save_id)
        self.tree.delete(save_id)
        self._entries = [e for e in self._entries if e["id"] != save_id]


class _DeleteDataDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Удалить сохранение")
        self.deleted = 0
        self.geometry("520x340")
        self.minsize(420, 280)
        self.transient(parent)
        self.grab_set()

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Выберите сохранение для удаления:", style="Title.TLabel").pack(
            anchor="w", pady=(0, 8),
        )

        tree_frame = ttk.Frame(frm)
        tree_frame.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(
            tree_frame,
            columns=("name", "saved_at"),
            show="headings",
            height=10,
            selectmode="browse",
        )
        self.tree.heading("name", text="Название")
        self.tree.heading("saved_at", text="Дата и время")
        self.tree.column("name", width=260, anchor="w")
        self.tree.column("saved_at", width=180, anchor="center")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._entries = list_saved_data()
        for e in self._entries:
            self.tree.insert("", "end", iid=e["id"], values=(e["name"], e["saved_at"]))

        if self._entries:
            self.tree.selection_set(self._entries[0]["id"])
            self.tree.focus(self._entries[0]["id"])

        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Return>", lambda e: self._delete())

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=(10, 0))
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Удалить", style="Accent.TButton", command=self._delete).pack(side="right")

    def _on_double_click(self, event) -> None:
        row_id = self.tree.identify_row(event.y)
        if row_id:
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
        self._delete()

    def _delete(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Выбор", "Выберите сохранение", parent=self)
            return
        save_id = sel[0]
        name = self.tree.item(save_id, "values")[0]
        if not messagebox.askyesno("Удалить", f"Удалить «{name}»?", parent=self):
            return
        delete_named_data(save_id)
        self.tree.delete(save_id)
        self._entries = [e for e in self._entries if e["id"] != save_id]
        self.deleted += 1
        if not self._entries:
            messagebox.showinfo("Удалено", "Все сохранения удалены", parent=self)
            self.destroy()


class _SheetPicker(tk.Toplevel):
    def __init__(self, parent, sheets: list[str]):
        super().__init__(parent)
        self.title("Выберите лист")
        self.selected: str | None = None
        ttk.Label(self, text="Лист для импорта:").pack(padx=12, pady=(12, 4))
        self.var = tk.StringVar(value=sheets[0])
        cb = ttk.Combobox(self, textvariable=self.var, values=sheets, state="readonly", width=30)
        cb.pack(padx=12, pady=4)

        def ok():
            self.selected = self.var.get()
            self.destroy()

        ttk.Button(self, text="OK", command=ok).pack(pady=12)
        self.grab_set()


def run() -> None:
    app = CalculatorApp()
    app.mainloop()
