"""
Interactive Decision Table (Таблица принятия решений) tab view in Chrome style.
Features:
- Direct inline editing for condition/action names, extended values, and comments
- Single-click toggle for limited cells (Да/Нет/- and ✓/—) + Space/Enter toggle
- Arrow-key navigation across grid cells
- Pencil (✎) button to open centered modal dialogs
- Right-click context menu anywhere in the table
- Subtle '+' bars underneath Conditions & Actions to quickly add rows
- Zoom scaling support
"""

from __future__ import annotations

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from models.decision_table import (
    ACTION_NO,
    ACTION_YES,
    DONT_CARE,
    Action,
    Condition,
    DecisionTable,
    ValidationReport,
    create_preset,
)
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


class ConditionDialog(tk.Toplevel):
    def __init__(self, parent: tk.Misc, title: str, condition: Condition | None = None) -> None:
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.result: tuple[str, str, list[str]] | None = None

        frame = ttk.Frame(self, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Название условия:").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.name_var = tk.StringVar(value=condition.name if condition else "")
        self.name_entry = ttk.Entry(frame, textvariable=self.name_var, width=44)
        self.name_entry.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 12))

        ttk.Label(frame, text="Тип входа (ISTQB):").grid(row=2, column=0, sticky="w", pady=(0, 4))
        self.type_var = tk.StringVar(value=condition.entry_type if condition else "limited")
        ttk.Radiobutton(
            frame,
            text="Ограниченный вход (Да / Нет / -)",
            variable=self.type_var,
            value="limited",
            command=self._toggle,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Radiobutton(
            frame,
            text="Расширенный вход (классы эквивалентности / свои значения)",
            variable=self.type_var,
            value="extended",
            command=self._toggle,
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 10))

        ttk.Label(frame, text="Значения (через запятую):").grid(row=5, column=0, sticky="w", pady=(0, 4))
        init_vals = ", ".join(condition.possible_values) if condition else ""
        self.vals_var = tk.StringVar(value=init_vals)
        self.vals_entry = ttk.Entry(frame, textvariable=self.vals_var, width=44)
        self.vals_entry.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(0, 14))

        btns = ttk.Frame(frame)
        btns.grid(row=7, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Сохранить", command=self._ok).pack(side="right")

        self._toggle()
        center_window_on_parent(self, parent)
        self.name_entry.focus_set()
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _toggle(self) -> None:
        self.vals_entry.configure(state="normal" if self.type_var.get() == "extended" else "disabled")

    def _ok(self) -> None:
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("Проверка", "Введите название условия.", parent=self)
            return
        et = self.type_var.get()
        if et == "limited":
            vals = ["Да", "Нет"]
        else:
            vals = [v.strip() for v in self.vals_var.get().split(",") if v.strip()]
            if len(vals) < 2:
                messagebox.showwarning("Проверка", "Укажите минимум 2 значения через запятую.", parent=self)
                return
        self.result = (name, et, vals)
        self.destroy()


class ActionDialog(tk.Toplevel):
    def __init__(self, parent: tk.Misc, title: str, action: Action | None = None) -> None:
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.result: tuple[str, str] | None = None

        frame = ttk.Frame(self, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Название результата / действия:").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.name_var = tk.StringVar(value=action.name if action else "")
        self.name_entry = ttk.Entry(frame, textvariable=self.name_var, width=44)
        self.name_entry.grid(row=1, column=0, sticky="ew", pady=(0, 12))

        self.type_var = tk.StringVar(value=action.entry_type if action else "limited")
        ttk.Radiobutton(
            frame, text="Ограниченный (✓ / —)", variable=self.type_var, value="limited"
        ).grid(row=2, column=0, sticky="w", pady=2)
        ttk.Radiobutton(
            frame, text="Расширенный (текст в ячейке)", variable=self.type_var, value="extended"
        ).grid(row=3, column=0, sticky="w", pady=(2, 14))

        btns = ttk.Frame(frame)
        btns.grid(row=4, column=0, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Сохранить", command=self._ok).pack(side="right")

        center_window_on_parent(self, parent)
        self.name_entry.focus_set()
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _ok(self) -> None:
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("Проверка", "Введите название результата.", parent=self)
            return
        self.result = (name, self.type_var.get())
        self.destroy()


class DecisionTableTabView(tk.Frame):
    """Chrome-styled Decision Table workspace tab with inline editing, arrow keys, and zoom."""

    def __init__(
        self,
        parent: tk.Misc,
        model: DecisionTable,
        on_title_changed: Callable[[str], None] | None = None,
        zoom: float = 1.0,
    ) -> None:
        super().__init__(parent, bg=CHROME["bg"])
        self.model = model
        self.on_title_changed = on_title_changed
        self.zoom = zoom
        self.undo_stack: list[dict] = []
        self.redo_stack: list[dict] = []
        self._nav_cells: dict[tuple[int, int], tk.Widget] = {}

        self._build_toolbar()
        self._build_header()
        self._build_grid()
        self._build_statusbar()
        self.render()

    def set_zoom(self, zoom: float) -> None:
        self.zoom = zoom
        self.render()

    def _build_toolbar(self) -> None:
        tb = FlexWrapBar(self, bg=CHROME["toolbar"], padx=10, pady=6, gap_x=6, gap_y=6)
        tb.pack(fill="x")
        tk.Frame(self, bg=CHROME["border"], height=1).pack(fill="x")

        tb.add(make_pill_button(tb, "+ Условие", self.add_condition))
        tb.add(make_pill_button(tb, "+ Результат", self.add_action))
        tb.add(make_pill_button(tb, "+ Правило", self.add_rule))
        tb.add_separator()
        tb.add(make_pill_button(tb, "⚡ Все комбинации (2ⁿ)", self.generate_full, primary=True))
        tb.add(
            make_pill_button(
                tb, "📉 Свернуть (-)", self.collapse_table, accent_bg=CHROME["green_soft"], accent_fg=CHROME["green"]
            )
        )
        tb.add(make_pill_button(tb, "✅ Проверить", self.show_validation))
        tb.add(make_pill_button(tb, "📋 Тест-кейсы", self.show_test_cases))
        tb.add_separator()
        tb.add(make_pill_button(tb, "↶", self.undo, padx=8))
        tb.add(make_pill_button(tb, "↷", self.redo, padx=8))
        tb.add_separator()
        tb.add(make_pill_button(tb, "Шаблоны ▾", self._show_presets_menu))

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
            self.hdr_left,
            textvariable=self.title_var,
            font=("Segoe UI", 12, "bold"),
            fg=CHROME["text"],
            bg=CHROME["surface"],
            relief="flat",
        ).pack(fill="x")

        self.desc_var = tk.StringVar(value=self.model.description)
        self.desc_var.trace_add("write", self._on_meta)
        tk.Entry(
            self.hdr_left,
            textvariable=self.desc_var,
            font=("Segoe UI", 9),
            fg=CHROME["text_secondary"],
            bg=CHROME["surface"],
            relief="flat",
        ).pack(fill="x")

        self.pills_frame = FlexWrapBar(self.hdr, bg=CHROME["surface"], padx=0, pady=0, gap_x=6, gap_y=4)
        self.pills_frame.pack(side="right", padx=(10, 0))
        self.pills: dict[str, tk.Label] = {}
        pill_widgets = []
        for k in ("counts", "theory", "cov"):
            lbl = tk.Label(
                self.pills_frame,
                text="",
                bg=CHROME["pill_bg"],
                fg=CHROME["text"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=4,
            )
            self.pills[k] = lbl
            pill_widgets.append(lbl)
        self.pills_frame.add_items(pill_widgets)

        self.hdr.bind("<Configure>", self._on_hdr_resize)

    def _on_hdr_resize(self, event: tk.Event) -> None:
        w = int(getattr(event, "width", 0))
        if w <= 100:
            return
        compact = w < 920
        if compact == self._hdr_compact:
            return
        self._hdr_compact = compact
        self.hdr_left.pack_forget()
        self.pills_frame.pack_forget()
        if compact:
            self.hdr_left.pack(side="top", fill="x", expand=True)
            self.pills_frame.pack(side="top", fill="x", pady=(6, 0))
        else:
            self.hdr_left.pack(side="left", fill="x", expand=True)
            self.pills_frame.pack(side="right", padx=(10, 0))

    def _build_grid(self) -> None:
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

        self.canvas.bind("<Button-3>", self._open_table_context_menu)
        self.grid_frame.bind("<Button-3>", self._open_table_context_menu)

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
            self.on_title_changed(self.model.title or "Таблица решений")

    def _push_undo(self) -> None:
        self.undo_stack.append(self.model.to_dict())
        if len(self.undo_stack) > 40:
            self.undo_stack.pop(0)
        self.redo_stack.clear()

    def undo(self) -> None:
        if not self.undo_stack:
            return
        self.redo_stack.append(self.model.to_dict())
        self.model = DecisionTable.from_dict(self.undo_stack.pop())
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def redo(self) -> None:
        if not self.redo_stack:
            return
        self.undo_stack.append(self.model.to_dict())
        self.model = DecisionTable.from_dict(self.redo_stack.pop())
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def _register_nav(self, widget: tk.Widget, nav_r: int, nav_c: int) -> None:
        self._nav_cells[(nav_r, nav_c)] = widget
        widget.bind("<Up>", lambda _e, r=nav_r, c=nav_c: self._move_nav(r - 1, c))
        widget.bind("<Down>", lambda _e, r=nav_r, c=nav_c: self._move_nav(r + 1, c))
        if isinstance(widget, tk.Entry):
            widget.bind("<Left>", lambda e, r=nav_r, c=nav_c: self._entry_lr(e, r, c, -1))
            widget.bind("<Right>", lambda e, r=nav_r, c=nav_c: self._entry_lr(e, r, c, 1))
            widget.bind("<Return>", lambda _e, r=nav_r, c=nav_c: self._move_nav(r + 1, c))
        else:
            widget.bind("<Left>", lambda _e, r=nav_r, c=nav_c: self._move_nav(r, c - 1))
            widget.bind("<Right>", lambda _e, r=nav_r, c=nav_c: self._move_nav(r, c + 1))

    def _move_nav(self, r: int, c: int) -> str:
        if (r, c) in self._nav_cells:
            w = self._nav_cells[(r, c)]
            w.focus_set()
            if isinstance(w, tk.Entry):
                w.icursor(tk.END)
        return "break"

    def _entry_lr(self, event: tk.Event, r: int, c: int, delta: int) -> str | None:
        ent = event.widget
        if isinstance(ent, tk.Entry):
            pos = ent.index(tk.INSERT)
            if (delta < 0 and pos == 0) or (delta > 0 and pos == len(ent.get())):
                return self._move_nav(r, c + delta)
        return None

    def render(self, focus_nav: tuple[int, int] | None = None) -> None:
        for w in self.grid_frame.winfo_children():
            w.destroy()
        self._nav_cells.clear()

        z = self.zoom
        font_hdr = ("Segoe UI", scaled_pt(9, z), "bold")
        font_cell = ("Segoe UI", scaled_pt(9, z))
        font_bold = ("Segoe UI", scaled_pt(9, z), "bold")
        pad_y = scaled_px(7, z)
        col_w = max(8, int(round(11 * z)))
        lbl_w = max(24, int(round(36 * z)))

        report = self.model.validate()
        conflicts = {r1 for r1, _, _ in report.contradictions} | {r2 for _, r2, _ in report.contradictions}
        redundants = {r1 for r1, _, _ in report.redundancies} | {r2 for _, r2, _ in report.redundancies}
        n_rules = len(self.model.rules)
        r_ptr = 0
        nav_row = 0

        # Header row
        corner = tk.Label(
            self.grid_frame,
            text="Условия и результаты",
            bg=CHROME["table_hdr_bg"],
            fg=CHROME["table_hdr_fg"],
            font=font_hdr,
            anchor="w",
            padx=12,
            pady=pad_y,
            width=lbl_w,
            relief="solid",
            bd=1,
        )
        corner.grid(row=r_ptr, column=0, sticky="nsew")
        corner.bind("<Button-3>", self._open_table_context_menu)

        for i, rule in enumerate(self.model.rules):
            bg = CHROME["table_hdr_bg"]
            txt = rule.id
            if rule.impossible:
                bg, txt = "#80868b", f"{rule.id}\n(N/A)"
            elif rule.id in conflicts:
                bg, txt = CHROME["red"], f"{rule.id} ⚠"
            elif rule.id in redundants:
                bg, txt = CHROME["amber"], f"{rule.id} ♻"

            b = tk.Button(
                self.grid_frame,
                text=txt,
                bg=bg,
                fg="#ffffff",
                activebackground="#3c4043",
                activeforeground="#ffffff",
                font=font_hdr,
                width=col_w,
                pady=scaled_px(5, z),
                relief="solid",
                bd=1,
                cursor="hand2",
            )
            b.grid(row=r_ptr, column=i + 1, sticky="nsew")
            b.bind("<Button-1>", lambda e, idx=i: self._rule_menu(e, idx))
            b.bind("<Button-3>", lambda e, idx=i: self._rule_menu(e, idx))

        tk.Button(
            self.grid_frame,
            text="+ R",
            command=self.add_rule,
            bg="#3c4043",
            fg="#ffffff",
            font=font_hdr,
            width=5,
            relief="solid",
            bd=1,
            cursor="hand2",
        ).grid(row=r_ptr, column=n_rules + 1, sticky="nsew")
        r_ptr += 1

        # Conditions section
        self._section_row(r_ptr, "УСЛОВИЯ (Conditions)", n_rules + 2, z)
        r_ptr += 1

        for cond in self.model.conditions:
            ent_name = self._inline_row_header(
                r_ptr,
                cond,
                "Да/Нет" if cond.entry_type == "limited" else "Расш.",
                lambda cid=cond.id: self._edit_cond(cid),
                lambda cid=cond.id: self._move_cond(cid, -1),
                lambda cid=cond.id: self._move_cond(cid, 1),
                lambda cid=cond.id: self._del_cond(cid),
                z,
            )
            self._register_nav(ent_name, nav_row, 0)

            for i, rule in enumerate(self.model.rules):
                val = rule.conditions.get(cond.id, "")
                if rule.impossible:
                    bg, fg = CHROME["na_bg"], CHROME["na_fg"]
                elif val == "Да":
                    bg, fg = CHROME["green_soft"], CHROME["green"]
                elif val == "Нет":
                    bg, fg = CHROME["red_soft"], CHROME["red"]
                elif val == DONT_CARE:
                    bg, fg = CHROME["pill_bg"], CHROME["text_muted"]
                else:
                    bg, fg = CHROME["amber_soft"], CHROME["amber"]

                if cond.entry_type == "extended" and not rule.impossible:
                    box = tk.Frame(self.grid_frame, bg=bg, highlightthickness=1, highlightbackground=CHROME["border"])
                    box.grid(row=r_ptr, column=i + 1, sticky="nsew")
                    v = tk.StringVar(value=val)
                    v.trace_add("write", lambda *_a, r=rule, cid=cond.id, sv=v: self._set_cond_direct(r, cid, sv.get()))
                    ent = tk.Entry(
                        box, textvariable=v, bg=bg, fg=fg, font=font_cell, justify="center", relief="flat", bd=0, width=col_w
                    )
                    ent.pack(fill="both", expand=True, padx=4, pady=pad_y)
                    ent.bind("<Button-3>", lambda e, ri=i, cid=cond.id: self._cond_cell_menu(e, ri, cid))
                    self._register_nav(ent, nav_row, i + 1)
                else:
                    cell = tk.Button(
                        self.grid_frame,
                        text=val,
                        bg=bg,
                        fg=fg,
                        activebackground=bg,
                        activeforeground=fg,
                        font=font_bold if val in ("Да", "Нет") else font_cell,
                        width=col_w,
                        pady=pad_y,
                        relief="solid",
                        bd=1,
                        cursor="hand2",
                        command=lambda ri=i, cid=cond.id, nr=nav_row: self._cycle_cond(ri, cid, (nr, ri + 1)),
                    )
                    cell.grid(row=r_ptr, column=i + 1, sticky="nsew")
                    cell.bind("<Button-3>", lambda e, ri=i, cid=cond.id: self._cond_cell_menu(e, ri, cid))
                    self._register_nav(cell, nav_row, i + 1)
            r_ptr += 1
            nav_row += 1

        # Subtle '+' bar for Conditions
        add_cond_bar = make_subtle_add_bar(self.grid_frame, "＋  Добавить условие", self.add_condition_inline, zoom=z)
        add_cond_bar.grid(row=r_ptr, column=0, columnspan=n_rules + 2, sticky="ew")
        r_ptr += 1

        # Actions section
        self._section_row(r_ptr, "РЕЗУЛЬТАТЫ / ДЕЙСТВИЯ (Actions)", n_rules + 2, z)
        r_ptr += 1

        for act in self.model.actions:
            ent_name = self._inline_row_header(
                r_ptr,
                act,
                "✓/—" if act.entry_type == "limited" else "Текст",
                lambda aid=act.id: self._edit_act(aid),
                lambda aid=act.id: self._move_act(aid, -1),
                lambda aid=act.id: self._move_act(aid, 1),
                lambda aid=act.id: self._del_act(aid),
                z,
            )
            self._register_nav(ent_name, nav_row, 0)

            for i, rule in enumerate(self.model.rules):
                if rule.impossible:
                    lbl = tk.Label(
                        self.grid_frame,
                        text="N/A",
                        bg=CHROME["na_bg"],
                        fg=CHROME["na_fg"],
                        font=font_cell,
                        width=col_w,
                        pady=pad_y,
                        relief="solid",
                        bd=1,
                    )
                    lbl.grid(row=r_ptr, column=i + 1, sticky="nsew")
                elif act.entry_type == "extended":
                    raw_val = rule.actions.get(act.id, "")
                    if raw_val == ACTION_NO:
                        raw_val = ""
                    box = tk.Frame(self.grid_frame, bg="#ffffff", highlightthickness=1, highlightbackground=CHROME["border"])
                    box.grid(row=r_ptr, column=i + 1, sticky="nsew")
                    v = tk.StringVar(value=raw_val)
                    v.trace_add("write", lambda *_a, r=rule, aid=act.id, sv=v: self._set_act_direct(r, aid, sv.get()))
                    ent = tk.Entry(
                        box, textvariable=v, bg="#ffffff", fg=CHROME["text"], font=font_cell, justify="center", relief="flat", bd=0, width=col_w
                    )
                    ent.pack(fill="both", expand=True, padx=4, pady=pad_y)
                    ent.bind("<Button-3>", self._open_table_context_menu)
                    self._register_nav(ent, nav_row, i + 1)
                else:
                    val = rule.actions.get(act.id, "") or ACTION_NO
                    bg = CHROME["blue_soft"] if val == ACTION_YES else "#ffffff"
                    fg = CHROME["blue"] if val == ACTION_YES else CHROME["text_muted"]
                    cell = tk.Button(
                        self.grid_frame,
                        text=val,
                        bg=bg,
                        fg=fg,
                        activebackground=bg,
                        activeforeground=fg,
                        font=("Segoe UI", scaled_pt(10 if val == ACTION_YES else 9, z), "bold" if val == ACTION_YES else "normal"),
                        width=col_w,
                        pady=pad_y,
                        relief="solid",
                        bd=1,
                        cursor="hand2",
                        command=lambda ri=i, aid=act.id, nr=nav_row: self._toggle_act(ri, aid, (nr, ri + 1)),
                    )
                    cell.grid(row=r_ptr, column=i + 1, sticky="nsew")
                    cell.bind("<Button-3>", self._open_table_context_menu)
                    self._register_nav(cell, nav_row, i + 1)
            r_ptr += 1
            nav_row += 1

        # Subtle '+' bar for Actions
        add_act_bar = make_subtle_add_bar(self.grid_frame, "＋  Добавить результат", self.add_action_inline, zoom=z)
        add_act_bar.grid(row=r_ptr, column=0, columnspan=n_rules + 2, sticky="ew")
        r_ptr += 1

        # Comments row (inline editable!)
        if self.model.rules:
            self._section_row(r_ptr, "КОММЕНТАРИИ", n_rules + 2, z)
            r_ptr += 1
            tk.Label(
                self.grid_frame,
                text="Примечание к правилу",
                bg=CHROME["bg"],
                fg=CHROME["text_muted"],
                font=("Segoe UI", scaled_pt(8, z), "italic"),
                anchor="w",
                padx=12,
                pady=scaled_px(5, z),
                relief="solid",
                bd=1,
            ).grid(row=r_ptr, column=0, sticky="nsew")
            for i, rule in enumerate(self.model.rules):
                box = tk.Frame(self.grid_frame, bg="#ffffff", highlightthickness=1, highlightbackground=CHROME["border"])
                box.grid(row=r_ptr, column=i + 1, sticky="nsew")
                v = tk.StringVar(value=rule.comment)
                v.trace_add("write", lambda *_a, r=rule, sv=v: setattr(r, "comment", sv.get()))
                ent = tk.Entry(
                    box, textvariable=v, bg="#ffffff", fg=CHROME["text"], font=("Segoe UI", scaled_pt(8, z)), relief="flat", bd=0, width=col_w
                )
                ent.pack(fill="both", expand=True, padx=4, pady=scaled_px(4, z))
                self._register_nav(ent, nav_row, i + 1)

        self._update_status(report)

        if focus_nav and focus_nav in self._nav_cells:
            w = self._nav_cells[focus_nav]
            w.focus_set()
            if isinstance(w, tk.Entry):
                w.icursor(tk.END)

    def _section_row(self, row: int, text: str, colspan: int, z: float) -> None:
        lbl = tk.Label(
            self.grid_frame,
            text=text,
            bg=CHROME["section_bg"],
            fg=CHROME["section_fg"],
            font=("Segoe UI", scaled_pt(8, z), "bold"),
            anchor="w",
            padx=12,
            pady=scaled_px(4, z),
            relief="solid",
            bd=1,
        )
        lbl.grid(row=row, column=0, columnspan=colspan, sticky="nsew")
        lbl.bind("<Button-3>", self._open_table_context_menu)

    def _inline_row_header(
        self,
        row: int,
        item: Condition | Action,
        badge: str,
        on_edit: Callable[[], None],
        on_up: Callable[[], None],
        on_down: Callable[[], None],
        on_del: Callable[[], None],
        z: float,
    ) -> tk.Entry:
        fr = tk.Frame(self.grid_frame, bg="#ffffff", relief="solid", bd=1)
        fr.grid(row=row, column=0, sticky="nsew")

        v = tk.StringVar(value=item.name)
        v.trace_add("write", lambda *_a, obj=item, sv=v: setattr(obj, "name", sv.get()))
        ent = tk.Entry(
            fr,
            textvariable=v,
            bg="#ffffff",
            fg=CHROME["text"],
            font=("Segoe UI", scaled_pt(9, z)),
            relief="flat",
            bd=0,
            insertbackground=CHROME["blue"],
        )
        ent.pack(side="left", fill="both", expand=True, padx=8, pady=scaled_px(6, z))
        ent.bind("<Button-3>", self._open_table_context_menu)

        ctrl = tk.Frame(fr, bg="#ffffff")
        ctrl.pack(side="right", padx=4)
        tk.Label(ctrl, text=badge, bg=CHROME["pill_bg"], fg=CHROME["text_secondary"], font=("Segoe UI", 7, "bold"), padx=4).pack(
            side="left", padx=(0, 3)
        )
        for sym, fn in (("✎", on_edit), ("↑", on_up), ("↓", on_down), ("✕", on_del)):
            tk.Button(
                ctrl,
                text=sym,
                command=fn,
                bg="#ffffff",
                fg=CHROME["red"] if sym == "✕" else CHROME["text_secondary"],
                relief="flat",
                bd=0,
                font=("Segoe UI", scaled_pt(8, z)),
                padx=2,
                cursor="hand2",
            ).pack(side="left")
        return ent

    def _set_cond_direct(self, rule: object, cid: str, val: str) -> None:
        rule.conditions[cid] = val  # type: ignore[attr-defined]
        self._update_status(self.model.validate())

    def _set_act_direct(self, rule: object, aid: str, val: str) -> None:
        rule.actions[aid] = val or ACTION_NO  # type: ignore[attr-defined]
        self._update_status(self.model.validate())

    def _update_status(self, rep: ValidationReport) -> None:
        self.pills["counts"].configure(
            text=f"Условий: {len(self.model.conditions)} | Правил: {len(self.model.rules)}"
        )
        self.pills["theory"].configure(text=f"2ⁿ = {rep.total_combinations}")
        cov = self.pills["cov"]
        cov.configure(text=f"Покрытие: {rep.coverage_percent}%")
        if rep.contradictions:
            cov.configure(bg=CHROME["red_soft"], fg=CHROME["red"])
        elif rep.is_valid and rep.total_combinations > 0:
            cov.configure(bg=CHROME["green_soft"], fg=CHROME["green"])
        else:
            cov.configure(bg=CHROME["amber_soft"], fg=CHROME["amber"])

        if rep.total_combinations == 0:
            self.status_lbl.configure(text="Таблица пуста — добавьте условия, результаты и правила (кнопки сверху, «＋» внизу или ПКМ).")
        elif rep.is_valid:
            self.status_lbl.configure(text="✅ Таблица корректна: 100% покрытие, противоречий и дубликатов нет.")
        else:
            msgs = []
            if rep.contradictions:
                msgs.append(f"❌ Противоречий: {len(rep.contradictions)}")
            if rep.redundancies:
                msgs.append(f"⚠ Дубликатов: {len(rep.redundancies)}")
            if rep.total_combinations and rep.covered_combinations < rep.total_combinations:
                msgs.append(f"⚠ Пропущено комбинаций: {rep.total_combinations - rep.covered_combinations}")
            if rep.empty_action_rules:
                msgs.append(f"⚠ Без результата: {', '.join(rep.empty_action_rules)}")
            self.status_lbl.configure(text="   |   ".join(msgs))

    # --- Context Menus & Actions ---

    def _open_table_context_menu(self, event: tk.Event) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="＋ Добавить условие (быстро)", command=self.add_condition_inline)
        m.add_command(label="＋ Добавить условие (в окне)...", command=self.add_condition)
        m.add_command(label="＋ Добавить результат (быстро)", command=self.add_action_inline)
        m.add_command(label="＋ Добавить результат (в окне)...", command=self.add_action)
        m.add_command(label="＋ Добавить правило", command=self.add_rule)
        m.add_separator()
        m.add_command(label="⚡ Сгенерировать все комбинации (2ⁿ)", command=self.generate_full)
        m.add_command(label="📉 Свернуть таблицу (-)", command=self.collapse_table)
        m.tk_popup(event.x_root, event.y_root)

    def _cond_cell_menu(self, event: tk.Event, ri: int, cid: str) -> None:
        cond = next((c for c in self.model.conditions if c.id == cid), None)
        if not cond:
            return
        m = tk.Menu(self, tearoff=0)
        for opt in list(cond.possible_values) + [DONT_CARE]:
            m.add_command(
                label=f"{opt} (не важно)" if opt == DONT_CARE else opt,
                command=lambda v=opt: self._set_cond_val(ri, cid, v),
            )
        m.add_separator()
        m.add_command(label="＋ Добавить условие", command=self.add_condition_inline)
        m.add_command(label="＋ Добавить правило", command=self.add_rule)
        m.tk_popup(event.x_root, event.y_root)

    def _set_cond_val(self, ri: int, cid: str, val: str) -> None:
        self._push_undo()
        self.model.rules[ri].conditions[cid] = val
        self.render()

    def _cycle_cond(self, ri: int, cid: str, focus_nav: tuple[int, int]) -> None:
        cond = next((c for c in self.model.conditions if c.id == cid), None)
        if not cond:
            return
        opts = list(cond.possible_values) + [DONT_CARE]
        curr = self.model.rules[ri].conditions.get(cid, "")
        nxt = opts[(opts.index(curr) + 1) % len(opts)] if curr in opts else opts[0]
        self._push_undo()
        self.model.rules[ri].conditions[cid] = nxt
        self.render(focus_nav=focus_nav)

    def _toggle_act(self, ri: int, aid: str, focus_nav: tuple[int, int]) -> None:
        curr = self.model.rules[ri].actions.get(aid, ACTION_NO)
        self._push_undo()
        self.model.rules[ri].actions[aid] = ACTION_NO if curr == ACTION_YES else ACTION_YES
        self.render(focus_nav=focus_nav)

    def _rule_menu(self, e: tk.Event, ri: int) -> None:
        r = self.model.rules[ri]
        m = tk.Menu(self, tearoff=0)
        m.add_command(label=f"Дублировать {r.id}", command=lambda: self._dup_rule(ri))
        m.add_command(label="Влево ←", command=lambda: self._move_rule(ri, -1))
        m.add_command(label="Вправо →", command=lambda: self._move_rule(ri, 1))
        m.add_separator()
        m.add_command(
            label="Снять N/A" if r.impossible else "Пометить как невозможное (N/A)",
            command=lambda: self._toggle_na(ri),
        )
        m.add_separator()
        m.add_command(label=f"Удалить {r.id}", command=lambda: self._del_rule(ri))
        m.tk_popup(e.x_root, e.y_root)

    def _dup_rule(self, ri: int) -> None:
        self._push_undo()
        self.model.duplicate_rule(ri)
        self.render()

    def _move_rule(self, ri: int, d: int) -> None:
        self._push_undo()
        if self.model.move_rule(ri, d):
            self.render()

    def _del_rule(self, ri: int) -> None:
        self._push_undo()
        self.model.remove_rule(ri)
        self.render()

    def _toggle_na(self, ri: int) -> None:
        self._push_undo()
        self.model.rules[ri].impossible = not self.model.rules[ri].impossible
        self.render()

    def add_condition_inline(self) -> None:
        self._push_undo()
        self.model.add_condition("", "limited")
        self.model.conditions[-1].name = ""
        self.render(focus_nav=(len(self.model.conditions) - 1, 0))

    def add_condition(self) -> None:
        dlg = ConditionDialog(self, "Добавить условие")
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.add_condition(*dlg.result)
            self.render()

    def _edit_cond(self, cid: str) -> None:
        c = next((x for x in self.model.conditions if x.id == cid), None)
        if not c:
            return
        dlg = ConditionDialog(self, "Редактировать условие", c)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.update_condition(cid, *dlg.result)
            self.render()

    def _del_cond(self, cid: str) -> None:
        self._push_undo()
        self.model.remove_condition(cid)
        self.render()

    def _move_cond(self, cid: str, d: int) -> None:
        self._push_undo()
        if self.model.move_condition(cid, d):
            self.render()

    def add_action_inline(self) -> None:
        self._push_undo()
        self.model.add_action("", "limited")
        self.model.actions[-1].name = ""
        self.render(focus_nav=(len(self.model.conditions) + len(self.model.actions) - 1, 0))

    def add_action(self) -> None:
        dlg = ActionDialog(self, "Добавить результат")
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.add_action(*dlg.result)
            self.render()

    def _edit_act(self, aid: str) -> None:
        a = next((x for x in self.model.actions if x.id == aid), None)
        if not a:
            return
        dlg = ActionDialog(self, "Редактировать результат", a)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.update_action(aid, *dlg.result)
            self.render()

    def _del_act(self, aid: str) -> None:
        self._push_undo()
        self.model.remove_action(aid)
        self.render()

    def _move_act(self, aid: str, d: int) -> None:
        self._push_undo()
        if self.model.move_action(aid, d):
            self.render()

    def add_rule(self) -> None:
        self._push_undo()
        self.model.add_rule()
        self.render()

    def generate_full(self) -> None:
        self._push_undo()
        ok, msg = self.model.generate_full_table()
        self.render()
        messagebox.showinfo("Генерация", msg, parent=self) if ok else messagebox.showwarning("Ограничение", msg, parent=self)

    def collapse_table(self) -> None:
        self._push_undo()
        removed = self.model.collapse_table()
        self.render()
        messagebox.showinfo(
            "Свёртка таблицы",
            f"Сокращено правил: {removed}." if removed else "Нет правил, которые можно свернуть через '-'.",
            parent=self,
        )

    def show_validation(self) -> None:
        rep = self.model.validate()
        win = tk.Toplevel(self)
        win.title("Проверка таблицы принятия решений")
        win.geometry("620x420")
        win.transient(self.winfo_toplevel())
        txt = tk.Text(win, wrap="word", font=("Segoe UI", 10), padx=14, pady=12)
        txt.pack(fill="both", expand=True)
        lines = [
            f"Статус: {'✅ Корректна' if rep.is_valid else '⚠ Есть замечания'}\n",
            f"Покрытие: {rep.covered_combinations}/{rep.total_combinations} ({rep.coverage_percent}%)\n\n",
        ]
        if rep.contradictions:
            lines.append("❌ Противоречия:\n")
            for r1, r2, combo in rep.contradictions:
                lines.append(f"  • {r1} ↔ {r2}: {combo}\n")
        if rep.redundancies:
            lines.append("\n⚠ Дубликаты:\n")
            for r1, r2, combo in rep.redundancies:
                lines.append(f"  • {r1} ↔ {r2}: {combo}\n")
        if rep.missing_combinations:
            lines.append(f"\n⚠ Непокрытые комбинации ({len(rep.missing_combinations)} показаны):\n")
            for c in rep.missing_combinations:
                lines.append(f"  • {c}\n")
        if rep.empty_action_rules:
            lines.append(f"\n⚠ Правила без результата: {', '.join(rep.empty_action_rules)}\n")
        txt.insert("1.0", "".join(lines))
        txt.configure(state="disabled")
        center_window_on_parent(win, self)

    def show_test_cases(self) -> None:
        cases = self.model.generate_test_cases()
        win = tk.Toplevel(self)
        win.title(f"Тест-кейсы ({len(cases)})")
        win.geometry("860x460")
        win.transient(self.winfo_toplevel())
        cols = ("tc_id", "rule_id", "preconditions", "expected_result", "comment")
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for c, h, w in (
            ("tc_id", "ID", 70),
            ("rule_id", "Правило", 70),
            ("preconditions", "Условия", 320),
            ("expected_result", "Ожидаемый результат", 250),
            ("comment", "Комментарий", 140),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w)
        for tc in cases:
            tree.insert("", "end", values=(tc["tc_id"], tc["rule_id"], tc["preconditions"], tc["expected_result"], tc["comment"]))
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        center_window_on_parent(win, self)

    def _show_presets_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Скидка в интернет-магазине (2³)", command=lambda: self._load_preset("discount"))
        m.add_command(label="Авторизация пользователя (свёртка)", command=lambda: self._load_preset("auth"))
        m.add_command(label="Расчёт доставки (расширенный вход)", command=lambda: self._load_preset("delivery"))
        m.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def _load_preset(self, key: str) -> None:
        self._push_undo()
        self.model = create_preset(key)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def export_xlsx(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Экспорт таблицы решений в Excel",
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
