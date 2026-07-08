"""Переиспользуемые виджеты GUI."""

from __future__ import annotations

import re
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import messagebox, ttk
from typing import Callable, Literal, Optional

ColType = Literal["date", "money", "text"]

PH_DATE = "xx.xx.xxxx"
PH_MONEY = "0"
PH_TEXT = ""

_PLACEHOLDER_BY_TYPE = {
    "date": PH_DATE,
    "money": PH_MONEY,
    "text": PH_TEXT,
}

# ── Форматирование ввода ──────────────────────────────────────────────


def parse_flexible_date(value: str) -> str:
    """Распознать дату из Excel: серийный номер, ISO, ДД.ММ.ГГГГ и т.д."""
    value = str(value).strip()
    if not value:
        return ""
    if re.fullmatch(r"\d{5,}", value):
        serial = int(value)
        if serial > 10000:
            d = date(1899, 12, 30) + timedelta(days=serial)
            return d.strftime("%d.%m.%Y")
    token = value.split()[0]
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d.%m.%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(token, fmt).date().strftime("%d.%m.%Y")
        except ValueError:
            continue
    return format_date_digits(re.sub(r"\D", "", value))


def parse_clipboard_table(clip: str) -> list[list[str]]:
    """Разбор TSV/CSV из буфера (Excel, Calc)."""
    rows: list[list[str]] = []
    text = clip.replace("\r\n", "\n").replace("\r", "\n")
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue
        if "\t" in line:
            cols = [c.strip() for c in line.split("\t")]
        elif ";" in line:
            cols = [c.strip() for c in line.split(";")]
        else:
            cols = [line]
        rows.append(cols)
    return rows


def format_date_digits(digits: str) -> str:
    digits = re.sub(r"\D", "", digits)[:8]
    if len(digits) <= 2:
        return digits
    if len(digits) <= 4:
        return f"{digits[:2]}.{digits[2:]}"
    return f"{digits[:2]}.{digits[2:4]}.{digits[4:]}"


def normalize_money(value: str) -> str:
    value = value.strip().replace(",", ".")
    value = re.sub(r"[^\d.]", "", value)
    parts = value.split(".")
    if len(parts) > 2:
        value = parts[0] + "." + "".join(parts[1:])
    return value


def bind_date_entry(entry: tk.Entry, var: tk.StringVar | None = None) -> None:
    """Маска ДД.ММ.ГГГГ — только цифры, точки автоматически."""

    def on_change(event=None):
        if event and event.keysym in ("Left", "Right", "Up", "Down", "Tab", "Return", "Shift_L", "Shift_R"):
            return
        raw = entry.get()
        digits = re.sub(r"\D", "", raw)
        formatted = format_date_digits(digits)
        if raw != formatted:
            entry.delete(0, "end")
            entry.insert(0, formatted)
            entry.icursor("end")
        if var is not None:
            var.set(formatted)

    entry.bind("<KeyRelease>", on_change)

    def on_paste(event=None):
        try:
            clip = entry.clipboard_get()
        except tk.TclError:
            return "break"
        formatted = parse_flexible_date(clip)
        entry.delete(0, "end")
        entry.insert(0, formatted)
        if var is not None:
            var.set(formatted)
        return "break"

    entry.bind("<Control-v>", on_paste)
    entry.bind("<Control-V>", on_paste)
    _bind_entry_copy(entry)


def _bind_entry_copy(entry: tk.Entry) -> None:
    def on_copy(event=None):
        try:
            text = entry.selection_get() if entry.selection_present() else entry.get()
            entry.clipboard_clear()
            entry.clipboard_append(text)
        except tk.TclError:
            pass
        return "break"

    for seq in ("<Control-c>", "<Control-C>", "<Control-Key-c>"):
        entry.bind(seq, on_copy)


def bind_text_entry(entry: tk.Entry) -> None:
    """Примечание и прочий текст — Ctrl+C / Ctrl+V в ячейке."""
    _bind_entry_copy(entry)

    def on_paste(event=None):
        try:
            clip = entry.clipboard_get()
        except tk.TclError:
            return "break"
        if entry.selection_present():
            entry.delete("sel.first", "sel.last")
        entry.insert("insert", clip)
        return "break"

    for seq in ("<Control-v>", "<Control-V>", "<Control-Key-v>"):
        entry.bind(seq, on_paste)


def bind_money_entry(entry: tk.Entry, var: tk.StringVar | None = None, *, decimals: int = 2) -> None:
    """Только цифры и одна десятичная точка."""

    _ALLOWED_KEYS = {
        "BackSpace", "Delete", "Left", "Right", "Home", "End",
        "Tab", "Return", "Escape",
    }

    def on_change(event=None):
        if event and event.keysym in (
            "Left", "Right", "Up", "Down", "Tab", "Return",
            "Shift_L", "Shift_R", "Home", "End",
        ):
            return
        raw = entry.get()
        cleaned = normalize_money(raw)
        if "." in cleaned:
            whole, frac = cleaned.split(".", 1)
            cleaned = whole + "." + frac[:decimals]
        if raw != cleaned:
            pos = entry.index("insert")
            entry.delete(0, "end")
            entry.insert(0, cleaned)
            entry.icursor(min(pos, len(cleaned)))
        if var is not None:
            var.set(cleaned)

    entry.bind("<KeyRelease>", on_change)

    def block_char(event):
        if event.state & 0x4:  # Ctrl — paste/copy/cut/select all
            return
        if event.keysym in _ALLOWED_KEYS:
            return
        if event.char and not (event.char.isdigit() or event.char in ".,"):
            return "break"

    entry.bind("<KeyPress>", block_char)

    def on_paste(event=None):
        try:
            clip = entry.clipboard_get()
        except tk.TclError:
            return "break"
        cleaned = normalize_money(clip)
        if "." in cleaned:
            whole, frac = cleaned.split(".", 1)
            cleaned = whole + "." + frac[:decimals]
        entry.delete(0, "end")
        entry.insert(0, cleaned)
        if var is not None:
            var.set(cleaned)
        return "break"

    for seq in ("<Control-v>", "<Control-V>", "<Control-Key-v>"):
        entry.bind(seq, on_paste)
    _bind_entry_copy(entry)


class DateEntry(ttk.Frame):
    """Поле даты с маской ДД.ММ.ГГГГ."""

    def __init__(self, parent, textvariable: tk.StringVar | None = None, width: int = 14, **kw):
        super().__init__(parent, **kw)
        self.var = textvariable or tk.StringVar()
        self.entry = ttk.Entry(self, textvariable=self.var, width=width, justify="center")
        self.entry.pack(fill="x")
        bind_date_entry(self.entry, self.var)

    def get(self) -> str:
        return self.var.get()


class MoneyEntry(ttk.Frame):
    """Числовое поле — только цифры."""

    def __init__(
        self, parent, textvariable: tk.StringVar | None = None,
        width: int = 12, decimals: int = 2, **kw,
    ):
        super().__init__(parent, **kw)
        self.var = textvariable or tk.StringVar()
        self.entry = ttk.Entry(self, textvariable=self.var, width=width, justify="right")
        self.entry.pack(fill="x")
        bind_money_entry(self.entry, self.var, decimals=decimals)


class FormRow(ttk.Frame):
    """Строка формы: метка + поле, выровненные."""

    def __init__(self, parent, label: str, widget: tk.Widget, label_width: int = 18, **kw):
        super().__init__(parent, **kw)
        ttk.Label(self, text=label, width=label_width, anchor="e").pack(side="left", padx=(0, 6))
        widget.pack(side="left", fill="x", expand=True)


def apply_theme(root: tk.Misc) -> ttk.Style:
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    bg = "#f4f6f8"
    card = "#ffffff"
    accent = "#2563eb"
    accent_dark = "#1d4ed8"
    text = "#1e293b"
    muted = "#64748b"
    border = "#e2e8f0"
    success = "#059669"
    warning = "#d97706"

    root.configure(bg=bg)

    style.configure(".", background=bg, foreground=text, font=("Segoe UI", 10))
    style.configure("TFrame", background=bg)
    style.configure("Card.TFrame", background=card, relief="flat")
    style.configure("TLabel", background=bg, foreground=text)
    style.configure("Card.TLabel", background=card, foreground=text)
    style.configure("Muted.TLabel", background=bg, foreground=muted, font=("Segoe UI", 9))
    style.configure("CardMuted.TLabel", background=card, foreground=muted, font=("Segoe UI", 9))
    style.configure("Title.TLabel", font=("Segoe UI", 11, "bold"))
    style.configure("Heading.TLabel", font=("Segoe UI", 13, "bold"))
    style.configure("Metric.TLabel", font=("Segoe UI", 18, "bold"))
    style.configure("MetricSub.TLabel", font=("Segoe UI", 9), foreground=muted)

    style.configure("TButton", padding=(10, 6))
    style.configure("Accent.TButton", background=accent, foreground="white")
    style.map(
        "Accent.TButton",
        background=[("active", accent_dark), ("disabled", "#94a3b8")],
        foreground=[("disabled", "#e2e8f0")],
    )
    style.configure("TLabelframe", background=bg, bordercolor=border)
    style.configure("TLabelframe.Label", background=bg, font=("Segoe UI", 10, "bold"))
    style.configure("Treeview", rowheight=26, fieldbackground=card, background=card)
    style.configure(
        "Treeview.Heading",
        font=("Segoe UI", 9, "bold"),
        background="#eef2f7",
        relief="flat",
    )
    style.map("Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", text)])
    style.configure("TNotebook", background=bg, borderwidth=0)
    style.configure("TNotebook.Tab", padding=(12, 6), font=("Segoe UI", 10))
    style.configure("Status.TLabel", background="#1e293b", foreground="white", padding=(8, 4))
    style.configure("Success.TLabel", foreground=success, font=("Segoe UI", 10, "bold"))
    style.configure("Warning.TLabel", foreground=warning, font=("Segoe UI", 10, "bold"))
    style.configure("Date.TEntry", justify="center")
    style.configure("Money.TEntry", justify="right")

    return style


class MetricCard(ttk.Frame):
    def __init__(self, parent, title: str, **kw):
        super().__init__(parent, style="Card.TFrame", padding=12, **kw)
        self.configure(relief="solid", borderwidth=1)
        ttk.Label(self, text=title, style="CardMuted.TLabel").pack(anchor="w")
        self.value = ttk.Label(self, text="—", style="Card.TLabel", font=("Segoe UI", 18, "bold"))
        self.value.pack(anchor="w", pady=(4, 0))
        self.sub = ttk.Label(self, text="", style="CardMuted.TLabel")
        self.sub.pack(anchor="w")

    def set(self, value: str, sub: str = "") -> None:
        self.value.configure(text=value)
        self.sub.configure(text=sub)


class DataTable(ttk.Frame):
    """Таблица с inline-редактированием, вставкой из буфера и копированием."""

    def __init__(
        self,
        parent,
        columns: list[tuple[str, str, int, str]],
        *,
        height: int = 10,
        on_change: Optional[Callable[[], None]] = None,
        col_types: Optional[dict[str, ColType]] = None,
        **kw,
    ):
        """
        columns: (id, heading, width, anchor)
        col_types: {col_id: 'date'|'money'|'text'}
        """
        super().__init__(parent, **kw)
        self.columns = columns
        self.col_types = col_types or {}
        self.on_change = on_change
        self._edit_entry: Optional[tk.Entry] = None
        self._edit_item: Optional[str] = None
        self._edit_col: Optional[int] = None

        tree_frame = ttk.Frame(self)
        tree_frame.pack(fill="both", expand=True)
        col_ids = [c[0] for c in columns]
        self.tree = ttk.Treeview(
            tree_frame, columns=col_ids, show="headings", height=height, selectmode="extended"
        )
        for col_id, heading, width, anchor in columns:
            self.tree.heading(col_id, text=heading, command=lambda c=col_id: self._sort_by(c))
            self.tree.column(col_id, width=width, anchor=anchor, minwidth=40)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.tag_configure("hint", foreground="#94a3b8")
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._begin_edit)
        self.tree.bind("<Return>", self._begin_edit)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        self.tree.bind("<Button-1>", self._on_click, add="+")
        self.tree.bind("<Control-a>", self._select_all)
        self.tree.bind("<Control-c>", self._copy)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._update_footer())
        for seq in ("<Control-v>", "<Control-V>", "<Control-Key-v>", "<Control-Key-V>"):
            self.tree.bind(seq, self._paste_excel)
            self.bind(seq, self._paste_excel)

        hint = ttk.Label(
            self,
            text="Двойной клик — ячейка · Ctrl+V — вставить строки из Excel · Ctrl+C — копировать · Del — удалить",
            style="Muted.TLabel",
        )
        hint.pack(anchor="w", pady=(4, 0))

        btn = ttk.Frame(self)
        btn.pack(fill="x", pady=(6, 0))
        ttk.Button(btn, text="+ Строка", command=self.add_row).pack(side="left", padx=(0, 4))
        ttk.Button(btn, text="Удалить", command=self.delete_selected).pack(side="left", padx=4)
        ttk.Button(btn, text="Очистить", command=self.clear).pack(side="left", padx=4)

        self.footer = ttk.Label(self, text="", style="Muted.TLabel")
        self.footer.pack(anchor="w", pady=(4, 0))

        self._sort_reverse: dict[str, bool] = {}

    def _col_type(self, col_idx: int) -> ColType:
        col_id = self.columns[col_idx][0]
        return self.col_types.get(col_id, "text")

    def _placeholder(self, col_idx: int) -> str:
        return _PLACEHOLDER_BY_TYPE.get(self._col_type(col_idx), "")

    def _is_placeholder(self, col_idx: int, value: str) -> bool:
        return str(value).strip() == self._placeholder(col_idx)

    def _default_values(self) -> tuple[str, ...]:
        return tuple(self._placeholder(i) for i in range(len(self.columns)))

    def _has_user_data(self, values: tuple | list) -> bool:
        for i in range(len(self.columns)):
            if self._col_type(i) in ("date", "money"):
                v = values[i] if i < len(values) else ""
                if not self._is_placeholder(i, str(v)):
                    return True
        return False

    def _refresh_row_tags(self, item: str) -> None:
        values = self.tree.item(item, "values")
        if self._has_user_data(values):
            self.tree.item(item, tags=())
        else:
            self.tree.item(item, tags=("hint",))

    def _notify(self) -> None:
        self._update_footer()
        if self.on_change:
            self.on_change()

    def _update_footer(self) -> None:
        n = len(self.tree.get_children())
        sel = len(self.tree.selection())
        self.footer.configure(text=f"Строк: {n}" + (f" · выбрано: {sel}" if sel else ""))

    def add_row(self, values: tuple | list | None = None) -> None:
        if values is None:
            row = self._default_values()
        else:
            row = []
            for i in range(len(self.columns)):
                if i < len(values) and str(values[i]).strip():
                    row.append(str(values[i]))
                else:
                    row.append(self._placeholder(i))
            row = tuple(row)
        item = self.tree.insert("", "end", values=row)
        self._refresh_row_tags(item)
        self._notify()

    def delete_selected(self) -> None:
        for item in self.tree.selection():
            self.tree.delete(item)
        self._notify()

    def clear(self) -> None:
        if self.tree.get_children() and not messagebox.askyesno("Очистить", "Удалить все строки?"):
            return
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._notify()

    def get_rows(self) -> list[tuple[str, ...]]:
        rows = []
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            row: list[str] = []
            for i in range(len(self.columns)):
                v = values[i] if i < len(values) else ""
                row.append("" if self._is_placeholder(i, str(v)) else str(v))
            rows.append(tuple(row))
        return rows

    def set_rows(self, rows: list[tuple | list]) -> None:
        self.clear_silent()
        for row in rows:
            self.add_row(row)

    def clear_silent(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

    def _on_click(self, event=None) -> None:
        self.tree.focus_set()

    def _begin_edit(self, event=None) -> None:
        if self._edit_entry:
            self._commit_edit()
        item = self.tree.focus() or (self.tree.selection()[0] if self.tree.selection() else None)
        if not item:
            return
        col_id = self.tree.identify_column(event.x if event and hasattr(event, "x") else "#1")
        if not col_id or col_id == "#0":
            col_id = "#1"
        col_idx = int(col_id.replace("#", "")) - 1
        if col_idx < 0 or col_idx >= len(self.columns):
            return
        bbox = self.tree.bbox(item, col_id)
        if not bbox:
            return
        col_id = self.columns[col_idx][0]
        col_type = self.col_types.get(col_id, "text")
        values = self.tree.item(item, "values")
        self._edit_item = item
        self._edit_col = col_idx
        self._edit_entry = tk.Entry(
            self.tree, relief="flat",
            justify="center" if col_type == "date" else "right",
        )
        val = values[col_idx] if col_idx < len(values) else ""
        if self._is_placeholder(col_idx, str(val)):
            val = ""
        self._edit_entry.insert(0, val)
        self._edit_entry.select_range(0, "end")
        self._edit_entry.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
        self._edit_entry.focus_set()
        if col_type == "date":
            bind_date_entry(self._edit_entry)
        elif col_type == "money":
            bind_money_entry(self._edit_entry)
        else:
            bind_text_entry(self._edit_entry)
        self._edit_entry.bind("<Return>", lambda e: self._commit_edit())
        self._edit_entry.bind("<Escape>", lambda e: self._cancel_edit())
        self._edit_entry.bind("<FocusOut>", lambda e: self.after(50, self._commit_edit))
        self._edit_entry.bind("<Tab>", lambda e: self._commit_and_next())

    def _commit_and_next(self) -> None:
        self._commit_edit()
        return "break"

    def _format_cell(self, col_idx: int, value: str) -> str:
        col_id = self.columns[col_idx][0]
        col_type = self.col_types.get(col_id, "text")
        if col_type == "date":
            return parse_flexible_date(value)
        if col_type == "money":
            return normalize_money(value)
        return value.strip()

    def _commit_edit(self) -> None:
        if not self._edit_entry or self._edit_item is None or self._edit_col is None:
            return
        values = list(self.tree.item(self._edit_item, "values"))
        while len(values) < len(self.columns):
            values.append(self._placeholder(len(values) - 1))
        raw = self._edit_entry.get().strip()
        if not raw:
            values[self._edit_col] = self._placeholder(self._edit_col)
        else:
            values[self._edit_col] = self._format_cell(self._edit_col, raw)
        self.tree.item(self._edit_item, values=values)
        self._refresh_row_tags(self._edit_item)
        self._cancel_edit()
        self._notify()

    def _cancel_edit(self) -> None:
        if self._edit_entry:
            self._edit_entry.destroy()
        self._edit_entry = None
        self._edit_item = None
        self._edit_col = None

    def _row_from_clipboard_cols(self, cols: list[str]) -> tuple[str, ...]:
        row: list[str] = []
        for i in range(len(self.columns)):
            raw = cols[i] if i < len(cols) else ""
            if str(raw).strip():
                row.append(self._format_cell(i, str(raw)))
            else:
                row.append(self._placeholder(i))
        return tuple(row)

    def paste_from_clipboard(self) -> int:
        """Вставка TSV из Excel. Возвращает число вставленных строк."""
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return 0
        lines = parse_clipboard_table(clip)
        if not lines:
            return 0

        children = list(self.tree.get_children())
        sel = self.tree.selection()
        if sel and sel[0] in children:
            start = children.index(sel[0])
        elif children and not self._has_user_data(self.tree.item(children[-1], "values")):
            start = len(children) - 1
            while start > 0 and not self._has_user_data(self.tree.item(children[start - 1], "values")):
                start -= 1
        else:
            start = len(children)

        count = 0
        for offset, cols in enumerate(lines):
            row = self._row_from_clipboard_cols(cols)
            if not self._has_user_data(row):
                continue
            idx = start + offset
            if idx < len(children):
                item = children[idx]
                self.tree.item(item, values=row)
                self._refresh_row_tags(item)
            else:
                item = self.tree.insert("", "end", values=row)
                self._refresh_row_tags(item)
                children.append(item)
            count += 1
        if count:
            self._notify()
        return count

    def _paste_excel(self, event=None) -> str | None:
        if self._edit_entry:
            return None
        self.paste_from_clipboard()
        return "break"

    def _copy(self, event=None) -> None:
        """Копирование выделенных строк (если не редактируется ячейка)."""
        if self._edit_entry:
            return
        rows = []
        for item in self.tree.selection() or self.tree.get_children():
            vals = [str(v) for v in self.tree.item(item, "values")]
            rows.append("\t".join("" if self._is_placeholder(i, v) else v for i, v in enumerate(vals)))
        if rows:
            self.clipboard_clear()
            self.clipboard_append("\n".join(rows))
        return "break"

    def _select_all(self, event=None) -> None:
        for item in self.tree.get_children():
            self.tree.selection_add(item)
        return "break"

    def _sort_by(self, col_id: str) -> None:
        reverse = self._sort_reverse.get(col_id, False)
        col_idx = [c[0] for c in self.columns].index(col_id)

        def key(item):
            vals = self.tree.item(item, "values")
            return vals[col_idx] if col_idx < len(vals) else ""

        items = list(self.tree.get_children(""))
        items.sort(key=key, reverse=reverse)
        for i, item in enumerate(items):
            self.tree.move(item, "", i)
            self._refresh_row_tags(item)
        self._sort_reverse[col_id] = not reverse


class ResultTable(ttk.Frame):
    """Только для чтения — таблица результатов с zebra-строками."""

    TAG_EVEN = "even"
    TAG_ODD = "odd"
    TAG_TOTAL = "total"

    def __init__(
        self,
        parent,
        columns: list[tuple[str, str, int, str]],
        *,
        height: int = 16,
        rowheight: int = 26,
        tree_style: str = "Treeview",
        **kw,
    ):
        super().__init__(parent, **kw)
        col_ids = [c[0] for c in columns]
        style = ttk.Style(self)
        style.configure(tree_style, rowheight=rowheight)
        self.tree = ttk.Treeview(
            self, columns=col_ids, show="headings", height=height, style=tree_style
        )
        for col_id, heading, width, anchor in columns:
            self.tree.heading(col_id, text=heading)
            self.tree.column(col_id, width=width, anchor=anchor)
        self.tree.tag_configure(self.TAG_EVEN, background="#ffffff")
        self.tree.tag_configure(self.TAG_ODD, background="#f8fafc")
        self.tree.tag_configure(self.TAG_TOTAL, background="#1e293b", foreground="#ffffff",
                               font=("Segoe UI", 10, "bold"))

        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.tree.bind("<Control-c>", self._copy)

    def clear(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

    def add_tag_style(
        self, name: str, *, background: str, foreground: str = "#1e293b", font: tuple | None = None
    ) -> None:
        opts: dict = {"background": background, "foreground": foreground}
        if font:
            opts["font"] = font
        self.tree.tag_configure(name, **opts)

    def add_rows(
        self,
        rows: list[tuple],
        *,
        row_tags: list[str] | None = None,
        total_row: tuple | None = None,
    ) -> None:
        self.clear()
        for i, row in enumerate(rows):
            if row_tags and i < len(row_tags):
                tag = row_tags[i]
            else:
                tag = self.TAG_EVEN if i % 2 == 0 else self.TAG_ODD
            self.tree.insert("", "end", values=row, tags=(tag,))
        if total_row:
            self.tree.insert("", "end", values=total_row, tags=(self.TAG_TOTAL,))

    def _copy(self, event=None) -> None:
        rows = []
        for item in self.tree.selection() or self.tree.get_children():
            rows.append("\t".join(str(v) for v in self.tree.item(item, "values")))
        if rows:
            self.clipboard_clear()
            self.clipboard_append("\n".join(rows))
        return "break"
