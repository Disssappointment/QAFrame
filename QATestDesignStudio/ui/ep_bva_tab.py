"""
Interactive Equivalence Partitioning + Boundary Value Analysis (КЭ + Граничные значения) tab view.
Features:
- Direct inline editing in every table cell (click and type immediately)
- Arrow-key navigation (Up / Down / Left / Right / Enter) between cells
- Pencil icon (✎) to open full row modal dialog (centered on main window)
- Right-click context menu anywhere in the table
- Subtle '+' row bar underneath the table to quickly append a new empty row
- Zoom scaling support (Ctrl+Wheel / Ctrl +/-)
"""

from __future__ import annotations

import copy
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from models.ep_bva import EPBVARow, EPBVATable, calculate_bva, create_ep_bva_preset
from models.workspace_io import export_tabs_to_xlsx
from ui.theme import (
    CHROME,
    FlexWrapBar,
    center_window_on_parent,
    make_pill_button,
    make_subtle_add_bar,
    scaled_pt,
    scaled_px,
)


class EPBVARowDialog(tk.Toplevel):
    """Add/Edit a row in the EP+BVA table with automatic BVA calculation button."""

    def __init__(
        self,
        parent: tk.Misc,
        title: str,
        bva_mode: str = "3-point",
        row: EPBVARow | None = None,
    ) -> None:
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.bva_mode = bva_mode
        self.result: tuple[str, str, str, str, bool, str] | None = None

        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)

        ttk.Label(f, text="Название класса:").grid(row=0, column=0, sticky="w", pady=(0, 3))
        self.name_var = tk.StringVar(value=row.class_name if row else "")
        e1 = ttk.Entry(f, textvariable=self.name_var, width=52)
        e1.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        ttk.Label(f, text="Границы класса (например: 3, 20 или 21 или 0):").grid(row=2, column=0, sticky="w", pady=(0, 3))
        self.bounds_var = tk.StringVar(value=row.boundaries if row else "")
        ttk.Entry(f, textvariable=self.bounds_var, width=32).grid(row=3, column=0, sticky="ew", pady=(0, 10))
        ttk.Button(f, text="⚡ Рассчитать ГЗ", command=self._auto_calc).grid(row=3, column=1, padx=(8, 0), pady=(0, 10))

        ttk.Label(f, text="Тестовые данные внутри класса:").grid(row=4, column=0, sticky="w", pady=(0, 3))
        self.inside_var = tk.StringVar(value=row.inside_values if row else "")
        ttk.Entry(f, textvariable=self.inside_var, width=52).grid(row=5, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        ttk.Label(f, text="Тестовые значения на границах:").grid(row=6, column=0, sticky="w", pady=(0, 3))
        self.bva_var = tk.StringVar(value=row.boundary_values if row else "")
        ttk.Entry(f, textvariable=self.bva_var, width=52).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        self.valid_var = tk.BooleanVar(value=row.is_valid if row else True)
        ttk.Checkbutton(f, text="Валидный класс эквивалентности", variable=self.valid_var).grid(
            row=8, column=0, columnspan=2, sticky="w", pady=(0, 10)
        )

        ttk.Label(f, text="Ожидаемый результат (опционально):").grid(row=9, column=0, sticky="w", pady=(0, 3))
        self.exp_var = tk.StringVar(value=row.expected_result if row else "")
        ttk.Entry(f, textvariable=self.exp_var, width=52).grid(row=10, column=0, columnspan=2, sticky="ew", pady=(0, 14))

        btns = ttk.Frame(f)
        btns.grid(row=11, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Сохранить", command=self._ok).pack(side="right")

        center_window_on_parent(self, parent)
        e1.focus_set()
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _auto_calc(self) -> None:
        inside, bva = calculate_bva(self.bounds_var.get(), mode=self.bva_mode)
        if not inside and not bva:
            messagebox.showinfo("Авторасчёт", "Укажите числовые границы (например: 3, 20 или 21).", parent=self)
            return
        self.inside_var.set(inside)
        self.bva_var.set(bva)

    def _ok(self) -> None:
        self.result = (
            self.name_var.get().strip(),
            self.bounds_var.get().strip(),
            self.inside_var.get().strip(),
            self.bva_var.get().strip(),
            self.valid_var.get(),
            self.exp_var.get().strip(),
        )
        self.destroy()


class RangeGeneratorDialog(tk.Toplevel):
    """Generates all 4 classic EP+BVA classes from a numeric range [min, max]."""

    def __init__(self, parent: tk.Misc, bva_mode: str = "3-point") -> None:
        super().__init__(parent)
        self.title("Автогенерация КЭ + Граничных значений по диапазону")
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.result: tuple[str, float, float, float, bool, str] | None = None

        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)

        ttk.Label(f, text="Название поля / параметра:").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 3))
        self.field_var = tk.StringVar(value="")
        e1 = ttk.Entry(f, textvariable=self.field_var, width=40)
        e1.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        ttk.Label(f, text="Минимум (Min):").grid(row=2, column=0, sticky="w")
        ttk.Label(f, text="Максимум (Max):").grid(row=2, column=1, sticky="w", padx=(10, 0))
        self.min_var = tk.StringVar(value="")
        self.max_var = tk.StringVar(value="")
        ttk.Entry(f, textvariable=self.min_var, width=18).grid(row=3, column=0, sticky="ew", pady=(0, 10))
        ttk.Entry(f, textvariable=self.max_var, width=18).grid(row=3, column=1, sticky="ew", padx=(10, 0), pady=(0, 10))

        ttk.Label(f, text="Шаг (обычно 1, или 0.01 для денег):").grid(row=4, column=0, columnspan=2, sticky="w")
        self.step_var = tk.StringVar(value="1")
        ttk.Entry(f, textvariable=self.step_var, width=18).grid(row=5, column=0, sticky="w", pady=(0, 10))

        self.mode_var = tk.StringVar(value=bva_mode)
        ttk.Radiobutton(f, text="3-точечный ГЗ (b-1, b, b+1)", variable=self.mode_var, value="3-point").grid(
            row=6, column=0, columnspan=2, sticky="w"
        )
        ttk.Radiobutton(f, text="2-точечный ГЗ (min-1, min, max, max+1)", variable=self.mode_var, value="2-point").grid(
            row=7, column=0, columnspan=2, sticky="w", pady=(0, 8)
        )

        self.zero_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="Добавить класс «Пустое поле / 0»", variable=self.zero_var).grid(
            row=8, column=0, columnspan=2, sticky="w", pady=(0, 14)
        )

        btns = ttk.Frame(f)
        btns.grid(row=9, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Сгенерировать классы", command=self._ok).pack(side="right")

        center_window_on_parent(self, parent)
        e1.focus_set()
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _ok(self) -> None:
        try:
            lo = float(self.min_var.get().replace(",", "."))
            hi = float(self.max_var.get().replace(",", "."))
            step = float(self.step_var.get().replace(",", "."))
            if step <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Ошибка", "Введите корректные числа для Min, Max и Шага (> 0).", parent=self)
            return
        self.result = (self.field_var.get().strip() or "Поле", lo, hi, step, self.zero_var.get(), self.mode_var.get())
        self.destroy()


class EPBVATabView(tk.Frame):
    """Chrome-styled EP + BVA table editor tab with direct inline editing & arrow navigation."""

    EDITABLE_FIELDS = [
        (0, "class_name", 38, "left"),
        (1, "boundaries", 16, "center"),
        (2, "inside_values", 20, "center"),
        (3, "boundary_values", 26, "center"),
        (5, "expected_result", 26, "left"),
    ]

    def __init__(
        self,
        parent: tk.Misc,
        model: EPBVATable,
        on_title_changed: Callable[[str], None] | None = None,
        zoom: float = 1.0,
    ) -> None:
        super().__init__(parent, bg=CHROME["bg"])
        self.model = model
        self.on_title_changed = on_title_changed
        self.zoom = zoom
        self._cell_entries: dict[tuple[int, int], tk.Entry] = {}
        self._undo_stack: list[dict] = []
        self._redo_stack: list[dict] = []
        self._focus_snapshot: dict | None = None

        self._build_toolbar()
        self._build_header()
        self._build_table()
        self._build_statusbar()
        self.render()

    def set_zoom(self, zoom: float) -> None:
        self.zoom = zoom
        self.render()

    BVA_MODE_TO_LABEL = {"3-point": "3 точки (ISTQB)", "2-point": "2 точки"}
    BVA_LABEL_TO_MODE = {"3 точки (ISTQB)": "3-point", "2 точки": "2-point"}

    def _build_toolbar(self) -> None:
        tb = FlexWrapBar(self, bg=CHROME["toolbar"], padx=10, pady=6, gap_x=6, gap_y=6)
        tb.pack(fill="x")
        tk.Frame(self, bg=CHROME["border"], height=1).pack(fill="x")

        tb.add(make_pill_button(tb, "+ Добавить класс", self.add_row_modal))
        tb.add(make_pill_button(tb, "⚡ Генератор [Min..Max]", self.open_range_generator, primary=True))
        tb.add(
            make_pill_button(
                tb,
                "🔄 Пересчитать ГЗ",
                self.recalc_all,
                accent_bg=CHROME["green_soft"],
                accent_fg=CHROME["green"],
            )
        )
        tb.add_separator()

        mode_box = tk.Frame(tb, bg=CHROME["toolbar"])
        tk.Label(mode_box, text="Метод ГЗ:", bg=CHROME["toolbar"], fg=CHROME["text_secondary"], font=("Segoe UI", 9)).pack(
            side="left", padx=(0, 5)
        )
        self.mode_var = tk.StringVar(value=self.BVA_MODE_TO_LABEL.get(self.model.bva_mode, "3 точки (ISTQB)"))
        cb = ttk.Combobox(
            mode_box,
            textvariable=self.mode_var,
            values=list(self.BVA_LABEL_TO_MODE.keys()),
            width=15,
            state="readonly",
        )
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda _e: self._on_mode_change())
        tb.add(mode_box)

        tb.add_separator()
        tb.add(make_pill_button(tb, "Шаблоны ▾", self._presets_menu))

    def _build_header(self) -> None:
        self._hdr_compact = False
        self.hdr = tk.Frame(self, bg=CHROME["surface"], padx=14, pady=8)
        self.hdr.pack(fill="x")
        tk.Frame(self, bg=CHROME["border"], height=1).pack(fill="x")

        self.hdr_left = tk.Frame(self.hdr, bg=CHROME["surface"])
        self.hdr_left.pack(side="left", fill="x", expand=True)

        self.title_var = tk.StringVar(value=self.model.title)
        self.title_var.trace_add("write", self._on_meta)
        tk.Entry(
            self.hdr_left, textvariable=self.title_var, font=("Segoe UI", 12, "bold"), fg=CHROME["text"], bg=CHROME["surface"], relief="flat"
        ).pack(fill="x")

        self.desc_var = tk.StringVar(value=self.model.description)
        self.desc_var.trace_add("write", self._on_meta)
        tk.Entry(
            self.hdr_left, textvariable=self.desc_var, font=("Segoe UI", 9), fg=CHROME["text_secondary"], bg=CHROME["surface"], relief="flat"
        ).pack(fill="x")

        self.stats_lbl = tk.Label(
            self.hdr,
            text="",
            bg=CHROME["green_soft"],
            fg=CHROME["green"],
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
            justify="left",
        )
        self.stats_lbl.pack(side="right", padx=(10, 0))
        self.hdr.bind("<Configure>", self._on_hdr_resize)

    def _on_hdr_resize(self, event: tk.Event) -> None:
        w = int(getattr(event, "width", 0))
        if w <= 100:
            return
        compact = w < 900
        if compact:
            self.stats_lbl.configure(wraplength=max(240, w - 40))
        else:
            self.stats_lbl.configure(wraplength=0)
        if compact == self._hdr_compact:
            return
        self._hdr_compact = compact
        self.hdr_left.pack_forget()
        self.stats_lbl.pack_forget()
        if compact:
            self.hdr_left.pack(side="top", fill="x", expand=True)
            self.stats_lbl.pack(side="top", anchor="w", pady=(6, 0))
        else:
            self.hdr_left.pack(side="left", fill="x", expand=True)
            self.stats_lbl.pack(side="right", padx=(10, 0))

    def _build_table(self) -> None:
        wrap = tk.Frame(self, bg=CHROME["bg"])
        wrap.pack(fill="both", expand=True, padx=12, pady=10)

        self.canvas = tk.Canvas(wrap, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.canvas.yview)
        hsb = ttk.Scrollbar(wrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.grid_frame = tk.Frame(self.canvas, bg=CHROME["surface"])
        self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.grid_frame.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))

        self.canvas.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))
        self.grid_frame.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

    def _build_statusbar(self) -> None:
        bar = tk.Frame(self, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        bar.pack(fill="x", side="bottom")
        self.status_lbl = tk.Label(
            bar, text="", bg=CHROME["surface"], fg=CHROME["text_secondary"], font=("Segoe UI", 9), anchor="w", padx=12, pady=5
        )
        self.status_lbl.pack(side="left", fill="x", expand=True)

    def _on_meta(self, *_args: object) -> None:
        self.model.title = self.title_var.get()
        self.model.description = self.desc_var.get()
        if self.on_title_changed:
            self.on_title_changed(self.model.title or "КЭ + Границы")

    def _on_mode_change(self) -> None:
        self.model.bva_mode = self.BVA_LABEL_TO_MODE.get(self.mode_var.get(), "3-point")

    def _refresh_stats(self) -> None:
        valid_cnt = sum(1 for r in self.model.rows if r.is_valid)
        invalid_cnt = len(self.model.rows) - valid_cnt
        uniq_bva = self.model.unique_boundary_values()
        self.stats_lbl.configure(
            text=f"Классов: {len(self.model.rows)} (Вал: {valid_cnt} / Невал: {invalid_cnt}) | Уникальных ГЗ: {len(uniq_bva)}"
        )
        self.status_lbl.configure(
            text=f"Уникальные ГЗ: {', '.join(uniq_bva) or '—'}   |   Клик по ячейке = ввод   |   Стрелки = переход   |   ПКМ = меню"
        )

    def render(self, focus_cell: tuple[int, int] | None = None) -> None:
        for w in self.grid_frame.winfo_children():
            w.destroy()
        self._cell_entries.clear()

        z = self.zoom
        font_hdr = ("Segoe UI", scaled_pt(9, z), "bold")
        font_cell = ("Segoe UI", scaled_pt(9, z))
        font_bold = ("Segoe UI", scaled_pt(9, z), "bold")
        pad_y = scaled_px(7, z)

        headers = [
            ("Название класса", 38),
            ("Границы класса", 16),
            ("Тестовые данные\nвнутри класса", 20),
            ("Тестовые значения\nна границах", 26),
            ("Тип класса", 13),
            ("Ожидаемый результат", 26),
            ("Действия", 12),
        ]
        for ci, (text, width) in enumerate(headers):
            lbl = tk.Label(
                self.grid_frame,
                text=text,
                bg=CHROME["table_hdr_bg"],
                fg=CHROME["table_hdr_fg"],
                font=font_hdr,
                width=max(8, int(round(width * z))),
                pady=pad_y,
                padx=8,
                relief="solid",
                bd=1,
            )
            lbl.grid(row=0, column=ci, sticky="nsew")
            lbl.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

        editable_col_order = [0, 1, 2, 3, 5]

        for ri, row in enumerate(self.model.rows):
            grid_r = ri + 1
            row_bg = "#ffffff" if ri % 2 == 0 else CHROME["bg"]

            for ci, attr, width, justify in self.EDITABLE_FIELDS:
                cell_bg = CHROME["amber_soft"] if ci == 3 else row_bg
                cell_fg = CHROME["blue"] if ci == 2 else CHROME["text"]
                cell_font = font_bold if ci in (1, 2, 3) else font_cell

                cell_box = tk.Frame(
                    self.grid_frame,
                    bg=cell_bg,
                    highlightthickness=1,
                    highlightbackground=CHROME["border"],
                )
                cell_box.grid(row=grid_r, column=ci, sticky="nsew")

                var = tk.StringVar(value=getattr(row, attr, ""))

                def _on_write(*_a: object, r_obj: EPBVARow = row, field: str = attr, v: tk.StringVar = var) -> None:
                    setattr(r_obj, field, v.get())
                    self._refresh_stats()

                var.trace_add("write", _on_write)

                ent = tk.Entry(
                    cell_box,
                    textvariable=var,
                    bg=cell_bg,
                    fg=cell_fg,
                    font=cell_font,
                    justify=justify,
                    relief="flat",
                    bd=0,
                    width=max(8, int(round(width * z))),
                    insertbackground=CHROME["blue"],
                )
                ent.pack(fill="both", expand=True, padx=6, pady=pad_y)
                ent.bind("<FocusIn>", lambda _e, b=cell_box: self._on_cell_focus_in(b))
                ent.bind("<FocusOut>", lambda _e, b=cell_box: self._on_cell_focus_out(b))
                ent.bind("<Button-3>", lambda e, idx=ri: self._open_context_menu(e, row_idx=idx))

                # Arrow key navigation
                ent.bind("<Up>", lambda _e, r_i=ri, c_i=ci: self._move_focus(r_i - 1, c_i))
                ent.bind("<Down>", lambda _e, r_i=ri, c_i=ci: self._move_focus(r_i + 1, c_i))
                ent.bind("<Return>", lambda _e, r_i=ri, c_i=ci: self._move_focus(r_i + 1, c_i))
                ent.bind("<Left>", lambda e, r_i=ri, c_i=ci: self._on_left_right(e, r_i, c_i, -1, editable_col_order))
                ent.bind("<Right>", lambda e, r_i=ri, c_i=ci: self._on_left_right(e, r_i, c_i, 1, editable_col_order))

                self._cell_entries[(ri, ci)] = ent

            # Column 4: Valid / Invalid toggle button
            type_bg = CHROME["green_soft"] if row.is_valid else CHROME["red_soft"]
            type_fg = CHROME["green"] if row.is_valid else CHROME["red"]
            type_btn = tk.Button(
                self.grid_frame,
                text="Валидный" if row.is_valid else "Невалидный",
                command=lambda idx=ri: self._toggle_valid(idx),
                bg=type_bg,
                fg=type_fg,
                activebackground=type_bg,
                activeforeground=type_fg,
                font=font_bold,
                relief="solid",
                bd=1,
                cursor="hand2",
            )
            type_btn.grid(row=grid_r, column=4, sticky="nsew")
            type_btn.bind("<Button-3>", lambda e, idx=ri: self._open_context_menu(e, row_idx=idx))

            # Column 6: Actions (pencil modal, up, down, delete)
            act_fr = tk.Frame(self.grid_frame, bg=row_bg, relief="solid", bd=1)
            act_fr.grid(row=grid_r, column=6, sticky="nsew")
            for sym, fn in (
                ("✎", lambda idx=ri: self.edit_row_modal(idx)),
                ("↑", lambda idx=ri: self.move_row(idx, -1)),
                ("↓", lambda idx=ri: self.move_row(idx, 1)),
                ("✕", lambda idx=ri: self.delete_row(idx)),
            ):
                tk.Button(
                    act_fr,
                    text=sym,
                    command=fn,
                    bg=row_bg,
                    fg=CHROME["red"] if sym == "✕" else CHROME["text_secondary"],
                    relief="flat",
                    bd=0,
                    font=("Segoe UI", scaled_pt(9, z)),
                    padx=4,
                    cursor="hand2",
                ).pack(side="left", expand=True)

        # Subtle '+' row bar underneath the main table
        add_bar = make_subtle_add_bar(
            self.grid_frame,
            "＋  Добавить строку",
            self.add_empty_row_inline,
            zoom=z,
        )
        add_bar.grid(row=len(self.model.rows) + 1, column=0, columnspan=7, sticky="ew", pady=(2, 0))

        self._refresh_stats()

        if focus_cell and focus_cell in self._cell_entries:
            w = self._cell_entries[focus_cell]
            w.focus_set()
            w.icursor(tk.END)

    def _move_focus(self, row_idx: int, col_idx: int) -> str:
        if (row_idx, col_idx) in self._cell_entries:
            w = self._cell_entries[(row_idx, col_idx)]
            w.focus_set()
            w.icursor(tk.END)
        return "break"

    def _on_left_right(self, event: tk.Event, row_idx: int, col_idx: int, delta: int, col_order: list[int]) -> str | None:
        ent = event.widget
        if not isinstance(ent, tk.Entry):
            return None
        pos = ent.index(tk.INSERT)
        length = len(ent.get())
        if (delta < 0 and pos == 0) or (delta > 0 and pos == length):
            idx = col_order.index(col_idx)
            new_idx = idx + delta
            if 0 <= new_idx < len(col_order):
                return self._move_focus(row_idx, col_order[new_idx])
        return None

    def _open_context_menu(self, event: tk.Event, row_idx: int | None) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="＋ Добавить пустую строку", command=self.add_empty_row_inline)
        m.add_command(label="＋ Добавить класс (в окне)...", command=self.add_row_modal)
        m.add_command(label="⚡ Генератор по диапазону [Min..Max]...", command=self.open_range_generator)
        m.add_command(label="🔄 Пересчитать граничные значения", command=self.recalc_all)
        if row_idx is not None and 0 <= row_idx < len(self.model.rows):
            m.add_separator()
            m.add_command(label="✎ Редактировать строку в окне...", command=lambda: self.edit_row_modal(row_idx))
            m.add_command(label="⚡ Рассчитать ГЗ для этой строки", command=lambda: self._recalc_single_row(row_idx))
            m.add_command(label="Переключить Валидный / Невалидный", command=lambda: self._toggle_valid(row_idx))
            m.add_command(label="Дублировать строку", command=lambda: self._duplicate_row(row_idx))
            m.add_separator()
            m.add_command(label="Удалить строку", command=lambda: self.delete_row(row_idx))
        m.tk_popup(event.x_root, event.y_root)

    def _push_undo(self, snapshot: dict | None = None) -> None:
        snap = snapshot if snapshot is not None else copy.deepcopy(self.model.to_dict())
        if not self._undo_stack or self._undo_stack[-1] != snap:
            self._undo_stack.append(snap)
            if len(self._undo_stack) > 60:
                self._undo_stack.pop(0)
            self._redo_stack.clear()

    def _on_cell_focus_in(self, box: tk.Frame) -> None:
        box.configure(highlightbackground=CHROME["blue"], highlightthickness=2)
        self._focus_snapshot = copy.deepcopy(self.model.to_dict())

    def _on_cell_focus_out(self, box: tk.Frame) -> None:
        box.configure(highlightbackground=CHROME["border"], highlightthickness=1)
        if self._focus_snapshot is not None and self._focus_snapshot != self.model.to_dict():
            self._push_undo(self._focus_snapshot)
        self._focus_snapshot = None

    def undo(self) -> None:
        if self._focus_snapshot is not None and self._focus_snapshot != self.model.to_dict():
            self._push_undo(self._focus_snapshot)
            self._focus_snapshot = None
        if not self._undo_stack:
            return
        self._redo_stack.append(copy.deepcopy(self.model.to_dict()))
        prev = self._undo_stack.pop()
        self.model = EPBVATable.from_dict(prev)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.mode_var.set(self.BVA_MODE_TO_LABEL.get(self.model.bva_mode, "3 точки (ISTQB)"))
        self.render()

    def redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(copy.deepcopy(self.model.to_dict()))
        nxt = self._redo_stack.pop()
        self.model = EPBVATable.from_dict(nxt)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.mode_var.set(self.BVA_MODE_TO_LABEL.get(self.model.bva_mode, "3 точки (ISTQB)"))
        self.render()

    def _recalc_single_row(self, idx: int) -> None:
        self._push_undo()
        row = self.model.rows[idx]
        inside, bva = calculate_bva(row.boundaries, mode=self.model.bva_mode)
        if bva:
            if not row.inside_values:
                row.inside_values = inside
            row.boundary_values = bva
            self.render(focus_cell=(idx, 3))

    def _toggle_valid(self, idx: int) -> None:
        self._push_undo()
        self.model.rows[idx].is_valid = not self.model.rows[idx].is_valid
        self.render()

    def _duplicate_row(self, idx: int) -> None:
        self._push_undo()
        r = self.model.rows[idx]
        self.model.add_row(r.class_name, r.boundaries, r.inside_values, r.boundary_values, r.is_valid, r.expected_result)
        self.render(focus_cell=(len(self.model.rows) - 1, 0))

    def add_empty_row_inline(self) -> None:
        self._push_undo()
        self.model.add_row("", "", "", "", True, "")
        self.render(focus_cell=(len(self.model.rows) - 1, 0))

    def add_row_modal(self) -> None:
        dlg = EPBVARowDialog(self, "Добавить класс эквивалентности", self.model.bva_mode)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.add_row(*dlg.result)
            self.render()

    def edit_row_modal(self, idx: int) -> None:
        if not (0 <= idx < len(self.model.rows)):
            return
        dlg = EPBVARowDialog(self, "Редактировать класс", self.model.bva_mode, self.model.rows[idx])
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            r = self.model.rows[idx]
            r.class_name, r.boundaries, r.inside_values, r.boundary_values, r.is_valid, r.expected_result = dlg.result
            self.render()

    def delete_row(self, idx: int) -> None:
        self._push_undo()
        self.model.remove_row(idx)
        self.render()

    def move_row(self, idx: int, delta: int) -> None:
        self._push_undo()
        if self.model.move_row(idx, delta):
            self.render()

    def open_range_generator(self) -> None:
        dlg = RangeGeneratorDialog(self, self.model.bva_mode)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.generate_from_range(*dlg.result)
            self.mode_var.set(self.BVA_MODE_TO_LABEL.get(self.model.bva_mode, "3 точки (ISTQB)"))
            self.render()

    def recalc_all(self) -> None:
        self._push_undo()
        updated = 0
        for row in self.model.rows:
            inside, bva = calculate_bva(row.boundaries, mode=self.model.bva_mode)
            if bva:
                if not row.inside_values:
                    row.inside_values = inside
                row.boundary_values = bva
                updated += 1
        self.render()
        messagebox.showinfo("Пересчёт ГЗ", f"Обновлено строк: {updated} (режим {self.model.bva_mode}).", parent=self)

    def _presets_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Длина поля 3–20 символов (как в КЭ ДЗ.xlsx)", command=lambda: self._load_preset("chars_3_20"))
        m.add_command(label="Возраст пользователя 18–65 лет", command=lambda: self._load_preset("age_18_65"))
        m.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def _load_preset(self, key: str) -> None:
        self.model = create_ep_bva_preset(key)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.mode_var.set(self.BVA_MODE_TO_LABEL.get(self.model.bva_mode, "3 точки (ISTQB)"))
        self.render()

    def export_xlsx(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Экспорт КЭ + ГЗ в Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            export_tabs_to_xlsx([self.model], path)
            messagebox.showinfo("Экспорт", f"Сохранено в Excel:\n{path}", parent=self)
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc), parent=self)
