"""
Interactive Pairwise / All-Pairs Testing (Попарное тестирование) tab view for QAFrame.
Inspired by pairwise.teremok.games:
- Left workspace (split vertically):
  1. Direct spreadsheet-style Parameter & Value input table:
     - Editable column headers (parameter names), '+' button to add columns right in the table
     - Directly editable value cells with Up/Down/Left/Right/Enter navigation
     - Subtle '+' bar underneath to append a value row (Enter on last row also appends a row)
  2. Generated combinations table (Pairwise OR Full Cartesian Enumeration):
     - Optional 'Ожидаемый результат' and 'Комментарий' columns OFF by default, toggled via toolbar buttons
     - Inline editing, arrow navigation, right-click menu, subtle '+' test row bar
- Right sidebar:
  - Live-synced 'Параметры и значения' overview (with ✎ modal & ✕ delete)
  - Teremok-style 'Условия / Ограничения' supporting both 'не может быть с' and 'может быть только с'
"""

from __future__ import annotations

import copy
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable

from models.pairwise import (
    PairwiseParameter,
    PairwiseTable,
    PairwiseTestCase,
    create_pairwise_preset,
    format_parameter_values,
    parse_parameter_values,
)
from models.workspace_io import export_tabs_to_xlsx, get_user_setting, set_user_setting
from ui.theme import (
    CHROME,
    FlexWrapBar,
    center_window_on_parent,
    make_pill_button,
    make_subtle_add_bar,
    scaled_pt,
    scaled_px,
)


class ParameterDialog(tk.Toplevel):
    """Centered modal for editing a parameter with switchable 'column (lines)' or 'comma' input mode.
    The user's manually chosen mode is automatically saved as the default preference.
    """

    SETTING_KEY = "pairwise_value_input_mode"

    def __init__(self, parent: tk.Misc, title: str, param: PairwiseParameter | None = None) -> None:
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.result: tuple[str, list[str]] | None = None

        saved_mode = get_user_setting(self.SETTING_KEY, "lines")
        if saved_mode not in ("lines", "comma"):
            saved_mode = "lines"
        self._current_mode: str = saved_mode

        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)

        ttk.Label(f, text="Название параметра (например: Браузер, ОС, Роль):").grid(
            row=0, column=0, sticky="w", pady=(0, 3)
        )
        self.name_var = tk.StringVar(value=param.name if param else "")
        self.name_entry = ttk.Entry(f, textvariable=self.name_var, width=48)
        self.name_entry.grid(row=1, column=0, sticky="ew", pady=(0, 10))

        # Mode selector row (saved automatically as default on manual change)
        mode_bar = ttk.Frame(f)
        mode_bar.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(mode_bar, text="Ввод значений:").pack(side="left", padx=(0, 8))
        self.mode_var = tk.StringVar(value=self._current_mode)
        ttk.Radiobutton(
            mode_bar,
            text="Столбиком",
            value="lines",
            variable=self.mode_var,
            command=self._on_mode_changed,
        ).pack(side="left", padx=(0, 10))
        ttk.Radiobutton(
            mode_bar,
            text="Через запятую",
            value="comma",
            variable=self.mode_var,
            command=self._on_mode_changed,
        ).pack(side="left")

        self.vals_lbl = ttk.Label(f, text="")
        self.vals_lbl.grid(row=3, column=0, sticky="w", pady=(0, 3))

        # Container that swaps between multi-line Text (column) and single-line Entry (comma)
        self.input_container = ttk.Frame(f)
        self.input_container.grid(row=4, column=0, sticky="ew", pady=(0, 6))

        clean_vals = param.clean_values() if param else []

        # Single-line Entry for comma mode
        self.vals_var = tk.StringVar(value=format_parameter_values(clean_vals, "comma"))
        self.comma_entry = ttk.Entry(self.input_container, textvariable=self.vals_var, width=48)

        # Multi-line Text + scrollbar for column mode
        self.lines_frame = tk.Frame(
            self.input_container,
            bg="#ffffff",
            highlightthickness=1,
            highlightbackground=CHROME["border_strong"],
        )
        self.lines_text = tk.Text(
            self.lines_frame,
            width=44,
            height=7,
            font=("Segoe UI", 9),
            bg="#ffffff",
            fg=CHROME["text"],
            relief="flat",
            bd=4,
            wrap="word",
        )
        lines_sb = ttk.Scrollbar(self.lines_frame, orient="vertical", command=self.lines_text.yview)
        self.lines_text.configure(yscrollcommand=lines_sb.set)
        self.lines_text.pack(side="left", fill="both", expand=True)
        lines_sb.pack(side="right", fill="y")
        self.lines_text.insert("1.0", format_parameter_values(clean_vals, "lines"))

        self.hint_lbl = ttk.Label(f, text="", foreground=CHROME["text_muted"])
        self.hint_lbl.grid(row=5, column=0, sticky="w", pady=(0, 12))

        btns = ttk.Frame(f)
        btns.grid(row=6, column=0, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Сохранить", command=self._ok).pack(side="right")

        self._apply_mode_ui(self._current_mode)
        center_window_on_parent(self, parent)
        self.name_entry.focus_set()

        self.name_entry.bind("<Return>", lambda _e: self._ok())
        self.comma_entry.bind("<Return>", lambda _e: self._ok())
        self.bind("<Control-Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _read_current_values(self, mode: str) -> list[str]:
        if mode == "comma":
            return parse_parameter_values(self.vals_var.get(), "comma")
        return parse_parameter_values(self.lines_text.get("1.0", "end-1c"), "lines")

    def _apply_mode_ui(self, mode: str) -> None:
        self.comma_entry.pack_forget()
        self.lines_frame.pack_forget()
        if mode == "comma":
            self.vals_lbl.configure(text="Значения (через запятую):")
            self.hint_lbl.configure(text="Выбранный способ ввода сохраняется по умолчанию • Enter — сохранить")
            self.comma_entry.pack(fill="x", expand=True)
        else:
            self.vals_lbl.configure(text="Значения (столбиком — каждое с новой строки):")
            self.hint_lbl.configure(text="Выбранный способ ввода сохраняется по умолчанию • Enter — новая строка • Ctrl+Enter — сохранить")
            self.lines_frame.pack(fill="both", expand=True)

    def _on_mode_changed(self) -> None:
        new_mode = self.mode_var.get()
        if new_mode == self._current_mode:
            return
        vals = self._read_current_values(self._current_mode)
        self._current_mode = new_mode
        if new_mode == "comma":
            self.vals_var.set(format_parameter_values(vals, "comma"))
        else:
            self.lines_text.delete("1.0", "end")
            self.lines_text.insert("1.0", format_parameter_values(vals, "lines"))
        self._apply_mode_ui(new_mode)
        set_user_setting(self.SETTING_KEY, new_mode)
        self.update_idletasks()
        if new_mode == "comma":
            self.comma_entry.focus_set()
        else:
            self.lines_text.focus_set()

    def _ok(self) -> None:
        name = self.name_var.get().strip()
        vals = self._read_current_values(self._current_mode)
        if not name or not vals:
            messagebox.showwarning("Проверка", "Укажите название параметра и хотя бы 1 значение.", parent=self)
            return
        set_user_setting(self.SETTING_KEY, self._current_mode)
        self.result = (name, vals)
        self.destroy()


class ConstraintDialog(tk.Toplevel):
    """Teremok-style constraint dialog: 'не может быть с' or 'может быть только с'."""

    RULE_LABELS = [
        ("cannot_with", "не может быть с  (✕ запрещённая пара)"),
        ("only_with", "может быть только с  (⇔ обязательная связь)"),
    ]

    def __init__(self, parent: tk.Misc, params: list[PairwiseParameter]) -> None:
        super().__init__(parent)
        self.title("Добавить условие / ограничение")
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.params = [p for p in params if p.clean_values()]
        self.result: tuple[str, str, str, str, str] | None = None

        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)

        names = [p.name or f"Параметр {i + 1}" for i, p in enumerate(self.params)]
        ttk.Label(f, text="Параметр 1:").grid(row=0, column=0, sticky="w")
        ttk.Label(f, text="Значение 1:").grid(row=0, column=1, sticky="w", padx=(10, 0))
        self.p1_cb = ttk.Combobox(f, values=names, state="readonly", width=24)
        self.p1_cb.current(0)
        self.p1_cb.grid(row=1, column=0, pady=(2, 10))
        self.v1_cb = ttk.Combobox(f, state="readonly", width=24)
        self.v1_cb.grid(row=1, column=1, padx=(10, 0), pady=(2, 10))

        ttk.Label(f, text="Тип условия:").grid(row=2, column=0, columnspan=2, sticky="w")
        self.rule_cb = ttk.Combobox(
            f,
            values=[lbl for _, lbl in self.RULE_LABELS],
            state="readonly",
            width=48,
        )
        self.rule_cb.current(0)
        self.rule_cb.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(2, 10))

        ttk.Label(f, text="Параметр 2:").grid(row=4, column=0, sticky="w")
        ttk.Label(f, text="Значение 2:").grid(row=4, column=1, sticky="w", padx=(10, 0))
        self.p2_cb = ttk.Combobox(f, values=names, state="readonly", width=24)
        self.p2_cb.current(min(1, len(names) - 1))
        self.p2_cb.grid(row=5, column=0, pady=(2, 14))
        self.v2_cb = ttk.Combobox(f, state="readonly", width=24)
        self.v2_cb.grid(row=5, column=1, padx=(10, 0), pady=(2, 14))

        self.p1_cb.bind("<<ComboboxSelected>>", lambda _e: self._sync_vals())
        self.p2_cb.bind("<<ComboboxSelected>>", lambda _e: self._sync_vals())
        self._sync_vals()

        btns = ttk.Frame(f)
        btns.grid(row=6, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btns, text="Добавить", command=self._ok).pack(side="right")

        center_window_on_parent(self, parent)
        self.bind("<Escape>", lambda _e: self.destroy())

    def _sync_vals(self) -> None:
        p1 = self.params[self.p1_cb.current()]
        p2 = self.params[self.p2_cb.current()]
        v1 = p1.clean_values()
        v2 = p2.clean_values()
        self.v1_cb["values"] = v1
        if v1:
            self.v1_cb.current(0)
        self.v2_cb["values"] = v2
        if v2:
            self.v2_cb.current(0)

    def _ok(self) -> None:
        i1, i2 = self.p1_cb.current(), self.p2_cb.current()
        if i1 == i2:
            messagebox.showwarning("Проверка", "Выберите два разных параметра.", parent=self)
            return
        p1, p2 = self.params[i1], self.params[i2]
        rule_type = self.RULE_LABELS[max(0, self.rule_cb.current())][0]
        self.result = (p1.id, self.v1_cb.get(), p2.id, self.v2_cb.get(), rule_type)
        self.destroy()


class PairwiseTabView(tk.Frame):
    """Teremok-style Pairwise workspace with direct table editing, full enumeration, and right sidebar."""

    def __init__(
        self,
        parent: tk.Misc,
        model: PairwiseTable,
        on_title_changed: Callable[[str], None] | None = None,
        zoom: float = 1.0,
    ) -> None:
        super().__init__(parent, bg=CHROME["bg"])
        self.model = model
        self.on_title_changed = on_title_changed
        self.zoom = zoom
        self._input_entries: dict[tuple[int, int], tk.Entry] = {}  # (row_idx [0=hdr, 1..=val], col_idx)
        self._matrix_entries: dict[tuple[int, int], tk.Entry] = {}
        self._min_input_rows = 2
        self._undo_stack: list[dict] = []
        self._redo_stack: list[dict] = []
        self._focus_snapshot: dict | None = None

        self._build_toolbar()
        self._build_header()
        self._build_body()
        self._build_statusbar()
        self.render()

    def set_zoom(self, zoom: float) -> None:
        self.zoom = zoom
        self.render()

    def _build_toolbar(self) -> None:
        self.toolbar = FlexWrapBar(self, bg=CHROME["toolbar"], padx=10, pady=6, gap_x=6, gap_y=6)
        self.toolbar.pack(fill="x")
        tk.Frame(self, bg=CHROME["border"], height=1).pack(fill="x")

        self.toolbar.add(make_pill_button(self.toolbar, "⚡ Сгенерировать пары", self.generate_pairs, primary=True))
        self.toolbar.add(
            make_pill_button(
                self.toolbar,
                "⊞ Полный перебор",
                self.generate_all,
                accent_bg=CHROME["purple_soft"],
                accent_fg=CHROME["purple"],
            )
        )
        self.toolbar.add_separator()
        self.toolbar.add(make_pill_button(self.toolbar, "＋ Условие", self.add_constraint))
        self.toolbar.add_separator()

        self.exp_toggle_btn = make_pill_button(self.toolbar, "＋ Ожидаемый результат", self.toggle_expected_col)
        self.toolbar.add(self.exp_toggle_btn)

        self.com_toggle_btn = make_pill_button(self.toolbar, "＋ Комментарий", self.toggle_comment_col)
        self.toolbar.add(self.com_toggle_btn)

        self.toolbar.add_separator()
        self.presets_btn = make_pill_button(self.toolbar, "Шаблоны ▾", self._presets_menu)
        self.toolbar.add(self.presets_btn)

    def _sync_toggle_buttons(self) -> None:
        if self.model.show_expected_result:
            self.exp_toggle_btn.configure(
                text="✓ Ожидаемый результат", bg=CHROME["blue_soft"], fg=CHROME["blue"]
            )
            self.exp_toggle_btn.bind("<Enter>", lambda _e: self.exp_toggle_btn.configure(bg=CHROME["pill_hover"]))
            self.exp_toggle_btn.bind("<Leave>", lambda _e: self.exp_toggle_btn.configure(bg=CHROME["blue_soft"]))
        else:
            self.exp_toggle_btn.configure(
                text="＋ Ожидаемый результат", bg=CHROME["pill_bg"], fg=CHROME["text"]
            )
            self.exp_toggle_btn.bind("<Enter>", lambda _e: self.exp_toggle_btn.configure(bg=CHROME["pill_hover"]))
            self.exp_toggle_btn.bind("<Leave>", lambda _e: self.exp_toggle_btn.configure(bg=CHROME["pill_bg"]))

        if self.model.show_comment:
            self.com_toggle_btn.configure(
                text="✓ Комментарий", bg=CHROME["blue_soft"], fg=CHROME["blue"]
            )
            self.com_toggle_btn.bind("<Enter>", lambda _e: self.com_toggle_btn.configure(bg=CHROME["pill_hover"]))
            self.com_toggle_btn.bind("<Leave>", lambda _e: self.com_toggle_btn.configure(bg=CHROME["blue_soft"]))
        else:
            self.com_toggle_btn.configure(
                text="＋ Комментарий", bg=CHROME["pill_bg"], fg=CHROME["text"]
            )
            self.com_toggle_btn.bind("<Enter>", lambda _e: self.com_toggle_btn.configure(bg=CHROME["pill_hover"]))
            self.com_toggle_btn.bind("<Leave>", lambda _e: self.com_toggle_btn.configure(bg=CHROME["pill_bg"]))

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

        self.stats_pill = tk.Label(
            self.hdr,
            text="",
            bg=CHROME["purple_soft"],
            fg=CHROME["purple"],
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=5,
            justify="left",
        )
        self.stats_pill.pack(side="right", padx=(10, 0))
        self.hdr.bind("<Configure>", self._on_hdr_resize)

    def _on_hdr_resize(self, event: tk.Event) -> None:
        w = int(getattr(event, "width", 0))
        if w <= 100:
            return
        compact = w < 980
        if compact:
            self.stats_pill.configure(wraplength=max(240, w - 40))
        else:
            self.stats_pill.configure(wraplength=0)
        if compact == self._hdr_compact:
            return
        self._hdr_compact = compact
        self.hdr_left.pack_forget()
        self.stats_pill.pack_forget()
        if compact:
            self.hdr_left.pack(side="top", fill="x", expand=True)
            self.stats_pill.pack(side="top", anchor="w", pady=(6, 0))
        else:
            self.hdr_left.pack(side="left", fill="x", expand=True)
            self.stats_pill.pack(side="right", padx=(10, 0))

    def _build_body(self) -> None:
        # Responsive split: horizontal (sidebar on right) when wide >= 860px, vertical when narrow
        self._layout_mode = "wide"
        self.h_paned = tk.PanedWindow(self, orient="horizontal", bg=CHROME["bg"], sashwidth=6, sashrelief="flat")
        self.h_paned.pack(fill="both", expand=True, padx=12, pady=10)
        h_paned = self.h_paned

        # LEFT MAIN WORKSPACE (vertical split: top = input table, bottom = generated combinations)
        self.left_wrap = tk.Frame(h_paned, bg=CHROME["bg"])
        left_wrap = self.left_wrap
        h_paned.add(left_wrap, minsize=340, stretch="always")

        v_paned = tk.PanedWindow(left_wrap, orient="vertical", bg=CHROME["bg"], sashwidth=6, sashrelief="flat")
        v_paned.pack(fill="both", expand=True)

        # --- Top section: Teremok-style Parameter & Value Table ---
        top_card = tk.Frame(v_paned, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        v_paned.add(top_card, height=230, minsize=145, stretch="first")

        top_hdr = tk.Frame(top_card, bg=CHROME["section_bg"], padx=10, pady=5)
        top_hdr.pack(fill="x")
        self.top_hdr_lbl = tk.Label(
            top_hdr,
            text="1. ТАБЛИЦА ПАРАМЕТРОВ И ЗНАЧЕНИЙ (вводите прямо в ячейках, «＋» — добавить столбец/строку)",
            bg=CHROME["section_bg"],
            fg=CHROME["section_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
        )
        self.top_hdr_lbl.pack(side="left", fill="x", expand=True)
        top_hdr.bind(
            "<Configure>",
            lambda e: self.top_hdr_lbl.configure(wraplength=max(200, e.width - 24)),
        )

        in_wrap = tk.Frame(top_card, bg=CHROME["surface"])
        in_wrap.pack(fill="both", expand=True)
        self.input_canvas = tk.Canvas(in_wrap, bg=CHROME["surface"], highlightthickness=0)
        in_vsb = ttk.Scrollbar(in_wrap, orient="vertical", command=self.input_canvas.yview)
        in_hsb = ttk.Scrollbar(in_wrap, orient="horizontal", command=self.input_canvas.xview)
        self.input_canvas.configure(yscrollcommand=in_vsb.set, xscrollcommand=in_hsb.set)
        in_vsb.pack(side="right", fill="y")
        in_hsb.pack(side="bottom", fill="x")
        self.input_canvas.pack(side="left", fill="both", expand=True)

        self.input_frame = tk.Frame(self.input_canvas, bg=CHROME["surface"])
        self.input_canvas.create_window((0, 0), window=self.input_frame, anchor="nw")
        self.input_frame.bind("<Configure>", lambda _e: self.input_canvas.configure(scrollregion=self.input_canvas.bbox("all")))
        self.input_canvas.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))
        self.input_frame.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

        # --- Bottom section: Generated Combinations Table ---
        bot_card = tk.Frame(v_paned, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        v_paned.add(bot_card, minsize=180, stretch="always")

        bot_hdr = tk.Frame(bot_card, bg=CHROME["section_bg"], padx=10, pady=5)
        bot_hdr.pack(fill="x")
        self.results_hdr_lbl = tk.Label(
            bot_hdr,
            text="2. РЕЗУЛЬТАТ ГЕНЕРАЦИИ",
            bg=CHROME["section_bg"],
            fg=CHROME["section_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            justify="left",
        )
        self.results_hdr_lbl.pack(side="left", fill="x", expand=True)
        bot_hdr.bind(
            "<Configure>",
            lambda e: self.results_hdr_lbl.configure(wraplength=max(200, e.width - 24)),
        )

        m_wrap = tk.Frame(bot_card, bg=CHROME["surface"])
        m_wrap.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(m_wrap, bg=CHROME["surface"], highlightthickness=0)
        vsb = ttk.Scrollbar(m_wrap, orient="vertical", command=self.canvas.yview)
        hsb = ttk.Scrollbar(m_wrap, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.matrix_frame = tk.Frame(self.canvas, bg=CHROME["surface"])
        self.canvas.create_window((0, 0), window=self.matrix_frame, anchor="nw")
        self.matrix_frame.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))
        self.matrix_frame.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

        # RIGHT SIDEBAR: Parameters summary + Teremok Constraints
        self.right_card = tk.Frame(h_paned, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        right_card = self.right_card
        h_paned.add(right_card, width=290, minsize=220, stretch="never")
        self.bind("<Configure>", self._on_responsive_resize)

        sb_wrap = tk.Frame(right_card, bg=CHROME["surface"])
        sb_wrap.pack(fill="both", expand=True)
        self.sidebar_canvas = tk.Canvas(sb_wrap, bg=CHROME["surface"], highlightthickness=0)
        sb_vsb = ttk.Scrollbar(sb_wrap, orient="vertical", command=self.sidebar_canvas.yview)
        self.sidebar_canvas.configure(yscrollcommand=sb_vsb.set)
        sb_vsb.pack(side="right", fill="y")
        self.sidebar_canvas.pack(side="left", fill="both", expand=True)

        self.sidebar_inner = tk.Frame(self.sidebar_canvas, bg=CHROME["surface"])
        self._sidebar_win_id = self.sidebar_canvas.create_window((0, 0), window=self.sidebar_inner, anchor="nw")
        self.sidebar_inner.bind("<Configure>", lambda _e: self.sidebar_canvas.configure(scrollregion=self.sidebar_canvas.bbox("all")))
        self.sidebar_canvas.bind(
            "<Configure>", lambda e: self.sidebar_canvas.itemconfigure(self._sidebar_win_id, width=e.width)
        )

        tk.Label(
            self.sidebar_inner,
            text="ПАРАМЕТРЫ И ЗНАЧЕНИЯ",
            bg=CHROME["section_bg"],
            fg=CHROME["section_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            padx=10,
            pady=6,
        ).pack(fill="x")

        self.params_box = tk.Frame(self.sidebar_inner, bg=CHROME["surface"], padx=8, pady=6)
        self.params_box.pack(fill="x")
        self.params_box.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

        tk.Label(
            self.sidebar_inner,
            text="УСЛОВИЯ / ОГРАНИЧЕНИЯ",
            bg=CHROME["section_bg"],
            fg=CHROME["section_fg"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
            padx=10,
            pady=6,
        ).pack(fill="x", pady=(6, 0))

        self.constraints_box = tk.Frame(self.sidebar_inner, bg=CHROME["surface"], padx=8, pady=6)
        self.constraints_box.pack(fill="x", pady=(0, 8))

    def _on_responsive_resize(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        w = int(getattr(event, "width", 0))
        if w <= 100:
            return
        target = "narrow" if w < 860 else "wide"
        if target == self._layout_mode:
            return
        self._layout_mode = target
        try:
            self.h_paned.forget(self.left_wrap)
            self.h_paned.forget(self.right_card)
            if target == "narrow":
                self.h_paned.configure(orient="vertical")
                self.h_paned.add(self.left_wrap, minsize=260, stretch="always")
                self.h_paned.add(self.right_card, height=190, minsize=130, stretch="never")
            else:
                self.h_paned.configure(orient="horizontal")
                self.h_paned.add(self.left_wrap, minsize=340, stretch="always")
                self.h_paned.add(self.right_card, width=290, minsize=220, stretch="never")
        except Exception:
            pass

    def _build_statusbar(self) -> None:
        bar = tk.Frame(self, bg=CHROME["surface"], highlightthickness=1, highlightbackground=CHROME["border"])
        bar.pack(fill="x", side="bottom")
        self.status_lbl = tk.Label(
            bar,
            text="",
            bg=CHROME["surface"],
            fg=CHROME["text_secondary"],
            font=("Segoe UI", 9),
            anchor="w",
            padx=12,
            pady=5,
        )
        self.status_lbl.pack(side="left", fill="x", expand=True)

    def _on_meta(self, *_args: object) -> None:
        self.model.title = self.title_var.get()
        self.model.description = self.desc_var.get()
        if self.on_title_changed:
            self.on_title_changed(self.model.title or "Pairwise")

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

    def _on_cell_focus_out(self, box: tk.Frame, border_color: str) -> None:
        box.configure(highlightbackground=border_color, highlightthickness=1)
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
        self.model = PairwiseTable.from_dict(prev)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(copy.deepcopy(self.model.to_dict()))
        nxt = self._redo_stack.pop()
        self.model = PairwiseTable.from_dict(nxt)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def toggle_expected_col(self) -> None:
        self._push_undo()
        self.model.show_expected_result = not self.model.show_expected_result
        self._sync_toggle_buttons()
        self.toolbar.reflow()
        self._render_results_matrix()

    def toggle_comment_col(self) -> None:
        self._push_undo()
        self.model.show_comment = not self.model.show_comment
        self._sync_toggle_buttons()
        self.toolbar.reflow()
        self._render_results_matrix()

    # ------------------------------------------------------------------
    # Rendering
    # ------------------------------------------------------------------

    def render(
        self,
        focus_input: tuple[int, int] | None = None,
        focus_matrix: tuple[int, int] | None = None,
    ) -> None:
        self._sync_toggle_buttons()
        self._render_input_table(focus_input=focus_input)
        self._render_sidebar()
        self._render_results_matrix(focus_cell=focus_matrix)
        self._refresh_stats()

    def _render_input_table(self, focus_input: tuple[int, int] | None = None) -> None:
        z = self.zoom
        font_hdr = ("Segoe UI", scaled_pt(9, z), "bold")
        font_cell = ("Segoe UI", scaled_pt(9, z))
        pad_y = scaled_px(5, z)

        for w in self.input_frame.winfo_children():
            w.destroy()
        self._input_entries.clear()

        params = self.model.parameters
        if not params:
            # Completely empty state — zero demo data, one-click '+' start
            empty_wrap = tk.Frame(self.input_frame, bg=CHROME["surface"], padx=14, pady=18)
            empty_wrap.pack(fill="both", expand=True)
            tk.Label(
                empty_wrap,
                text="Параметры пока не добавлены. Нажмите «＋ Добавить параметр», чтобы начать ввод прямо в таблице.",
                bg=CHROME["surface"],
                fg=CHROME["text_muted"],
                font=("Segoe UI", scaled_pt(9, z)),
            ).pack(anchor="w", pady=(0, 8))
            make_subtle_add_bar(
                empty_wrap, "＋  Добавить первый параметр", self.add_inline_parameter, zoom=z
            ).pack(fill="x")
            return

        # Compute visible value rows
        max_vals = max((len(p.values) for p in params), default=0)
        num_val_rows = max(self._min_input_rows, max_vals)
        for p in params:
            while len(p.values) < num_val_rows:
                p.values.append("")

        # Row 0: Header row (# | editable param headers | '+' add param column)
        tk.Label(
            self.input_frame,
            text="#",
            bg=CHROME["table_hdr_bg"],
            fg=CHROME["table_hdr_fg"],
            font=font_hdr,
            width=4,
            pady=pad_y,
            relief="solid",
            bd=1,
        ).grid(row=0, column=0, sticky="nsew")

        col_w = max(12, int(round(18 * z)))
        for pi, p in enumerate(params):
            col_i = pi + 1
            hdr_box = tk.Frame(
                self.input_frame,
                bg=CHROME["table_hdr_bg"],
                highlightthickness=1,
                highlightbackground=CHROME["border_strong"],
            )
            hdr_box.grid(row=0, column=col_i, sticky="nsew")

            nv = tk.StringVar(value=p.name)
            nv.trace_add("write", lambda *_a, param=p, sv=nv: self._on_param_name_edit(param, sv.get()))
            ent_h = tk.Entry(
                hdr_box,
                textvariable=nv,
                bg=CHROME["table_hdr_bg"],
                fg="#ffffff",
                insertbackground="#ffffff",
                font=font_hdr,
                relief="flat",
                bd=0,
                width=col_w,
            )
            ent_h.pack(side="left", fill="both", expand=True, padx=(7, 2), pady=pad_y)
            self._bind_input_entry(ent_h, hdr_box, 0, pi, len(params), num_val_rows, is_header=True)

            tk.Button(
                hdr_box,
                text="✎",
                command=lambda pid=p.id: self._edit_param(pid),
                bg=CHROME["table_hdr_bg"],
                fg="#cbd5e1",
                activebackground=CHROME["table_hdr_bg"],
                activeforeground="#ffffff",
                relief="flat",
                bd=0,
                font=("Segoe UI", scaled_pt(8, z)),
                cursor="hand2",
                padx=2,
            ).pack(side="left")

            tk.Button(
                hdr_box,
                text="✕",
                command=lambda pid=p.id: self._del_param(pid),
                bg=CHROME["table_hdr_bg"],
                fg="#fca5a5",
                activebackground=CHROME["table_hdr_bg"],
                activeforeground="#ffffff",
                relief="flat",
                bd=0,
                font=("Segoe UI", scaled_pt(8, z)),
                cursor="hand2",
                padx=4,
            ).pack(side="left")

        # '+' Add parameter column button right in the header (Teremok-style!)
        add_col_btn = tk.Button(
            self.input_frame,
            text="＋ Параметр",
            command=self.add_inline_parameter,
            bg=CHROME["blue_soft"],
            fg=CHROME["blue"],
            activebackground=CHROME["pill_hover"],
            activeforeground=CHROME["blue"],
            font=("Segoe UI", scaled_pt(8, z), "bold"),
            relief="solid",
            bd=1,
            padx=10,
            pady=pad_y,
            cursor="hand2",
        )
        add_col_btn.grid(row=0, column=len(params) + 1, sticky="nsew")

        # Value rows 1..num_val_rows
        for ri in range(num_val_rows):
            grid_r = ri + 1
            row_bg = "#ffffff" if ri % 2 == 0 else CHROME["bg"]

            r_lbl = tk.Label(
                self.input_frame,
                text=str(ri + 1),
                bg=row_bg,
                fg=CHROME["text_muted"],
                font=("Segoe UI", scaled_pt(8, z)),
                width=4,
                pady=pad_y,
                relief="solid",
                bd=1,
            )
            r_lbl.grid(row=grid_r, column=0, sticky="nsew")
            r_lbl.bind("<Button-3>", lambda e, v_idx=ri: self._open_input_context_menu(e, val_row_idx=v_idx))

            for pi, p in enumerate(params):
                col_i = pi + 1
                box = tk.Frame(
                    self.input_frame,
                    bg=row_bg,
                    highlightthickness=1,
                    highlightbackground=CHROME["border"],
                )
                box.grid(row=grid_r, column=col_i, sticky="nsew")
                vv = tk.StringVar(value=p.values[ri])
                vv.trace_add(
                    "write",
                    lambda *_a, param=p, r_i=ri, sv=vv: self._on_param_val_edit(param, r_i, sv.get()),
                )
                ent = tk.Entry(
                    box,
                    textvariable=vv,
                    bg=row_bg,
                    fg=CHROME["text"],
                    font=font_cell,
                    relief="flat",
                    bd=0,
                    width=col_w,
                )
                ent.pack(fill="both", expand=True, padx=7, pady=pad_y)
                self._bind_input_entry(ent, box, grid_r, pi, len(params), num_val_rows, is_header=False)

            # Row delete button on the right column
            tk.Button(
                self.input_frame,
                text="✕",
                command=lambda r_i=ri: self._del_value_row(r_i),
                bg=row_bg,
                fg=CHROME["subtle_add_fg"],
                activebackground=CHROME["red_soft"],
                activeforeground=CHROME["red"],
                relief="solid",
                bd=1,
                font=("Segoe UI", scaled_pt(8, z)),
                cursor="hand2",
            ).grid(row=grid_r, column=len(params) + 1, sticky="nsew")

        # Subtle '+' bar underneath input table
        add_val_bar = make_subtle_add_bar(
            self.input_frame, "＋  Добавить строку значений", self.add_value_row, zoom=z
        )
        add_val_bar.grid(
            row=num_val_rows + 1, column=0, columnspan=len(params) + 2, sticky="ew", pady=(2, 0)
        )

        if focus_input and focus_input in self._input_entries:
            w = self._input_entries[focus_input]
            w.focus_set()
            w.icursor(tk.END)

    def _bind_input_entry(
        self,
        ent: tk.Entry,
        box: tk.Frame,
        grid_r: int,
        pi: int,
        n_params: int,
        num_val_rows: int,
        is_header: bool,
    ) -> None:
        default_border = CHROME["border_strong"] if is_header else CHROME["border"]
        ent.bind("<FocusIn>", lambda _e, b=box: self._on_cell_focus_in(b))
        ent.bind("<FocusOut>", lambda _e, b=box, c=default_border: self._on_cell_focus_out(b, c))
        ent.bind("<Button-3>", lambda e, vr=(None if is_header else grid_r - 1): self._open_input_context_menu(e, val_row_idx=vr))
        ent.bind("<Up>", lambda _e, r=grid_r, c=pi: self._move_input(r - 1, c))
        ent.bind("<Down>", lambda _e, r=grid_r, c=pi: self._move_input(r + 1, c))
        ent.bind("<Return>", lambda _e, r=grid_r, c=pi, m=num_val_rows: self._on_input_enter(r, c, m))
        ent.bind("<Left>", lambda e, r=grid_r, c=pi, n=n_params: self._lr_input(e, r, c, -1, n))
        ent.bind("<Right>", lambda e, r=grid_r, c=pi, n=n_params: self._lr_input(e, r, c, 1, n))
        self._input_entries[(grid_r, pi)] = ent

    def _move_input(self, r: int, c: int) -> str:
        if (r, c) in self._input_entries:
            w = self._input_entries[(r, c)]
            w.focus_set()
            w.icursor(tk.END)
        return "break"

    def _on_input_enter(self, r: int, c: int, num_val_rows: int) -> str:
        if (r + 1, c) in self._input_entries:
            return self._move_input(r + 1, c)
        # On last row, Enter smoothly appends a new value row and focuses it!
        self._min_input_rows = max(self._min_input_rows, num_val_rows + 1)
        for p in self.model.parameters:
            while len(p.values) < self._min_input_rows:
                p.values.append("")
        self._render_input_table(focus_input=(num_val_rows + 1, c))
        return "break"

    def _lr_input(self, event: tk.Event, r: int, c: int, delta: int, n_params: int) -> str | None:
        ent = event.widget
        if isinstance(ent, tk.Entry):
            pos = ent.index(tk.INSERT)
            if (delta < 0 and pos == 0) or (delta > 0 and pos == len(ent.get())):
                nc = c + delta
                if 0 <= nc < n_params:
                    return self._move_input(r, nc)
        return None

    def _on_param_name_edit(self, param: PairwiseParameter, val: str) -> None:
        param.name = val
        self._render_sidebar()
        self._refresh_stats()

    def _on_param_val_edit(self, param: PairwiseParameter, row_idx: int, val: str) -> None:
        while len(param.values) <= row_idx:
            param.values.append("")
        param.values[row_idx] = val
        self._render_sidebar()
        self._refresh_stats()

    def _render_sidebar(self) -> None:
        z = self.zoom
        for w in self.params_box.winfo_children():
            w.destroy()

        if not self.model.parameters:
            tk.Label(
                self.params_box,
                text="Нет параметров",
                bg=CHROME["surface"],
                fg=CHROME["text_muted"],
                font=("Segoe UI", 8, "italic"),
            ).pack(anchor="w", pady=(0, 4))

        for i, p in enumerate(self.model.parameters):
            card = tk.Frame(
                self.params_box,
                bg=CHROME["bg"],
                padx=8,
                pady=6,
                highlightthickness=1,
                highlightbackground=CHROME["border"],
            )
            card.pack(fill="x", pady=3)
            top = tk.Frame(card, bg=CHROME["bg"])
            top.pack(fill="x")
            display_name = p.name.strip() or f"Параметр {i + 1}"
            tk.Label(
                top,
                text=display_name,
                bg=CHROME["bg"],
                fg=CHROME["text"],
                font=("Segoe UI", scaled_pt(9, z), "bold"),
            ).pack(side="left")
            tk.Button(
                top,
                text="✕",
                command=lambda pid=p.id: self._del_param(pid),
                bg=CHROME["bg"],
                fg=CHROME["red"],
                relief="flat",
                bd=0,
                cursor="hand2",
            ).pack(side="right")
            tk.Button(
                top,
                text="✎",
                command=lambda pid=p.id: self._edit_param(pid),
                bg=CHROME["bg"],
                fg=CHROME["text_secondary"],
                relief="flat",
                bd=0,
                cursor="hand2",
            ).pack(side="right", padx=4)
            clean_v = p.clean_values()
            tk.Label(
                card,
                text=", ".join(clean_v) if clean_v else "— нет значений —",
                bg=CHROME["bg"],
                fg=CHROME["text_secondary"] if clean_v else CHROME["text_muted"],
                font=("Segoe UI", scaled_pt(8, z), "normal" if clean_v else "italic"),
                anchor="w",
                wraplength=255,
                justify="left",
            ).pack(fill="x", pady=(2, 0))

        make_subtle_add_bar(self.params_box, "＋  Добавить параметр", self.add_inline_parameter, zoom=z).pack(
            fill="x", pady=(4, 0)
        )

        # Render Teremok-style constraints
        for w in self.constraints_box.winfo_children():
            w.destroy()
        p_map = {p.id: (p.name.strip() or f"Параметр {i + 1}") for i, p in enumerate(self.model.parameters)}
        if not self.model.constraints:
            tk.Label(
                self.constraints_box,
                text="Ограничений нет",
                bg=CHROME["surface"],
                fg=CHROME["text_muted"],
                font=("Segoe UI", 8, "italic"),
            ).pack(anchor="w", pady=(0, 4))
        for cn in self.model.constraints:
            is_only = cn.rule_type == "only_with"
            bg_c = CHROME["amber_soft"] if is_only else CHROME["red_soft"]
            fg_c = CHROME["amber"] if is_only else CHROME["red"]
            sym = "⇔ только с" if is_only else "✕ не с"
            row = tk.Frame(self.constraints_box, bg=bg_c, padx=6, pady=4)
            row.pack(fill="x", pady=2)
            txt = f"{p_map.get(cn.param1_id, '?')}={cn.val1}  {sym}  {p_map.get(cn.param2_id, '?')}={cn.val2}"
            tk.Label(
                row,
                text=txt,
                bg=bg_c,
                fg=fg_c,
                font=("Segoe UI", 8, "bold"),
                wraplength=230,
                justify="left",
                anchor="w",
            ).pack(side="left", fill="x", expand=True)
            tk.Button(
                row,
                text="×",
                command=lambda cid=cn.id: self._del_constraint(cid),
                bg=bg_c,
                fg=fg_c,
                relief="flat",
                bd=0,
                cursor="hand2",
            ).pack(side="right")

        make_subtle_add_bar(self.constraints_box, "＋  Добавить условие", self.add_constraint, zoom=z).pack(
            fill="x", pady=(4, 0)
        )

    def _render_results_matrix(self, focus_cell: tuple[int, int] | None = None) -> None:
        z = self.zoom
        font_hdr = ("Segoe UI", scaled_pt(9, z), "bold")
        font_cell = ("Segoe UI", scaled_pt(9, z))
        pad_y = scaled_px(6, z)

        mode_txt = "ПОЛНЫЙ ПЕРЕБОР" if self.model.last_mode == "all" else "ПОПАРНЫЕ КОМБИНАЦИИ (ALL-PAIRS)"
        self.results_hdr_lbl.configure(
            text=f"2. РЕЗУЛЬТАТ: {mode_txt} ({len(self.model.test_cases)} строк)"
        )

        for w in self.matrix_frame.winfo_children():
            w.destroy()
        self._matrix_entries.clear()

        if not self.model.test_cases:
            empty_res = tk.Frame(self.matrix_frame, bg=CHROME["surface"], padx=14, pady=22)
            empty_res.pack(fill="both", expand=True)
            tk.Label(
                empty_res,
                text="Заполните таблицу параметров выше и нажмите «⚡ Сгенерировать пары» или «⊞ Полный перебор».",
                bg=CHROME["surface"],
                fg=CHROME["text_muted"],
                font=("Segoe UI", scaled_pt(9, z)),
            ).pack(anchor="w", pady=(0, 8))
            if self.model.parameters:
                make_subtle_add_bar(
                    empty_res, "＋  Добавить строку результата вручную", self.add_empty_tc_row, zoom=z
                ).pack(fill="x")
            return

        show_exp = self.model.show_expected_result
        show_com = self.model.show_comment

        headers: list[tuple[str, int]] = [("ID", 8)] + [
            (p.name.strip() or f"Параметр {i + 1}", 16) for i, p in enumerate(self.model.parameters)
        ]
        if show_exp:
            headers.append(("Ожидаемый результат", 24))
        if show_com:
            headers.append(("Комментарий", 18))
        headers.append(("", 4))

        for ci, (text, width) in enumerate(headers):
            lbl = tk.Label(
                self.matrix_frame,
                text=text,
                bg=CHROME["table_hdr_bg"],
                fg=CHROME["table_hdr_fg"],
                font=font_hdr,
                width=max(4, int(round(width * z))),
                pady=pad_y,
                padx=6,
                relief="solid",
                bd=1,
            )
            lbl.grid(row=0, column=ci, sticky="nsew")
            lbl.bind("<Button-3>", lambda e: self._open_context_menu(e, row_idx=None))

        n_params = len(self.model.parameters)
        total_editable_cols = n_params + (1 if show_exp else 0) + (1 if show_com else 0)

        for ri, tc in enumerate(self.model.test_cases):
            grid_r = ri + 1
            row_bg = "#ffffff" if ri % 2 == 0 else CHROME["bg"]

            id_lbl = tk.Label(
                self.matrix_frame,
                text=tc.id,
                bg=row_bg,
                fg=CHROME["text_secondary"],
                font=("Segoe UI", scaled_pt(9, z), "bold"),
                pady=pad_y,
                relief="solid",
                bd=1,
            )
            id_lbl.grid(row=grid_r, column=0, sticky="nsew")
            id_lbl.bind("<Button-3>", lambda e, idx=ri: self._open_context_menu(e, row_idx=idx))

            for pi, p in enumerate(self.model.parameters):
                col_i = pi + 1
                box = tk.Frame(self.matrix_frame, bg=row_bg, highlightthickness=1, highlightbackground=CHROME["border"])
                box.grid(row=grid_r, column=col_i, sticky="nsew")
                v = tk.StringVar(value=tc.values.get(p.id, ""))
                v.trace_add("write", lambda *_a, t=tc, pid=p.id, sv=v: self._set_pw_val(t, pid, sv.get()))
                ent = tk.Entry(
                    box,
                    textvariable=v,
                    bg=row_bg,
                    fg=CHROME["text"],
                    font=font_cell,
                    justify="center",
                    relief="flat",
                    bd=0,
                    width=max(10, int(round(16 * z))),
                )
                ent.pack(fill="both", expand=True, padx=5, pady=pad_y)
                self._bind_matrix_entry(ent, box, ri, col_i, total_editable_cols)

            next_col = n_params + 1
            if show_exp:
                box_e = tk.Frame(self.matrix_frame, bg=row_bg, highlightthickness=1, highlightbackground=CHROME["border"])
                box_e.grid(row=grid_r, column=next_col, sticky="nsew")
                ve = tk.StringVar(value=tc.expected_result)
                ve.trace_add("write", lambda *_a, t=tc, sv=ve: setattr(t, "expected_result", sv.get()))
                ent_e = tk.Entry(
                    box_e,
                    textvariable=ve,
                    bg=row_bg,
                    fg=CHROME["text"],
                    font=font_cell,
                    relief="flat",
                    bd=0,
                    width=max(14, int(round(24 * z))),
                )
                ent_e.pack(fill="both", expand=True, padx=5, pady=pad_y)
                self._bind_matrix_entry(ent_e, box_e, ri, next_col, total_editable_cols)
                next_col += 1

            if show_com:
                box_c = tk.Frame(self.matrix_frame, bg=row_bg, highlightthickness=1, highlightbackground=CHROME["border"])
                box_c.grid(row=grid_r, column=next_col, sticky="nsew")
                vc = tk.StringVar(value=tc.comment)
                vc.trace_add("write", lambda *_a, t=tc, sv=vc: setattr(t, "comment", sv.get()))
                ent_c = tk.Entry(
                    box_c,
                    textvariable=vc,
                    bg=row_bg,
                    fg=CHROME["text_secondary"],
                    font=font_cell,
                    relief="flat",
                    bd=0,
                    width=max(10, int(round(18 * z))),
                )
                ent_c.pack(fill="both", expand=True, padx=5, pady=pad_y)
                self._bind_matrix_entry(ent_c, box_c, ri, next_col, total_editable_cols)
                next_col += 1

            tk.Button(
                self.matrix_frame,
                text="✕",
                command=lambda idx=ri: self._del_tc_row(idx),
                bg=row_bg,
                fg=CHROME["red"],
                relief="solid",
                bd=1,
                font=("Segoe UI", scaled_pt(8, z)),
                cursor="hand2",
            ).grid(row=grid_r, column=next_col, sticky="nsew")

        add_row_bar = make_subtle_add_bar(self.matrix_frame, "＋  Добавить строку теста", self.add_empty_tc_row, zoom=z)
        add_row_bar.grid(row=len(self.model.test_cases) + 1, column=0, columnspan=len(headers), sticky="ew", pady=(2, 0))

        if focus_cell and focus_cell in self._matrix_entries:
            w = self._matrix_entries[focus_cell]
            w.focus_set()
            w.icursor(tk.END)

    def _bind_matrix_entry(self, ent: tk.Entry, box: tk.Frame, ri: int, ci: int, max_col: int) -> None:
        ent.bind("<FocusIn>", lambda _e, b=box: self._on_cell_focus_in(b))
        ent.bind("<FocusOut>", lambda _e, b=box: self._on_cell_focus_out(b, CHROME["border"]))
        ent.bind("<Button-3>", lambda e, idx=ri: self._open_context_menu(e, row_idx=idx))
        ent.bind("<Up>", lambda _e, r=ri, c=ci: self._move_matrix(r - 1, c))
        ent.bind("<Down>", lambda _e, r=ri, c=ci: self._move_matrix(r + 1, c))
        ent.bind("<Return>", lambda _e, r=ri, c=ci: self._move_matrix(r + 1, c))
        ent.bind("<Left>", lambda e, r=ri, c=ci: self._lr_matrix(e, r, c, -1, max_col))
        ent.bind("<Right>", lambda e, r=ri, c=ci: self._lr_matrix(e, r, c, 1, max_col))
        self._matrix_entries[(ri, ci)] = ent

    def _move_matrix(self, r: int, c: int) -> str:
        if (r, c) in self._matrix_entries:
            w = self._matrix_entries[(r, c)]
            w.focus_set()
            w.icursor(tk.END)
        return "break"

    def _lr_matrix(self, event: tk.Event, r: int, c: int, delta: int, max_col: int) -> str | None:
        ent = event.widget
        if isinstance(ent, tk.Entry):
            pos = ent.index(tk.INSERT)
            if (delta < 0 and pos == 0) or (delta > 0 and pos == len(ent.get())):
                nc = c + delta
                if 1 <= nc <= max_col:
                    return self._move_matrix(r, nc)
        return None

    def _set_pw_val(self, tc: PairwiseTestCase, pid: str, val: str) -> None:
        tc.values[pid] = val
        self._refresh_stats()

    def _refresh_stats(self) -> None:
        stats = self.model.get_stats()
        if self.model.last_mode == "all" and stats.generated_cases > 0:
            self.stats_pill.configure(
                text=f"Полный перебор: {stats.generated_cases} из {stats.full_combinations} комбинаций"
            )
        else:
            self.stats_pill.configure(
                text=f"Полный перебор: {stats.full_combinations} → Попарно: {stats.generated_cases}  (Экономия {stats.savings_percent}%)"
            )
        self.status_lbl.configure(
            text=f"Параметров: {len(self.model.parameters)}  |  Условий: {len(self.model.constraints)}  |  "
            f"Покрытие валидных пар: {stats.covered_pairs}/{stats.total_valid_pairs} ({stats.pair_coverage_percent}%)"
        )

    # ------------------------------------------------------------------
    # Context Menus & Actions
    # ------------------------------------------------------------------

    def _open_input_context_menu(self, event: tk.Event, val_row_idx: int | None) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="＋ Добавить параметр (столбец)", command=self.add_inline_parameter)
        m.add_command(label="＋ Добавить строку значений", command=self.add_value_row)
        if val_row_idx is not None:
            m.add_command(label="Удалить строку значений", command=lambda: self._del_value_row(val_row_idx))
        m.add_separator()
        m.add_command(label="＋ Добавить условие...", command=self.add_constraint)
        m.add_command(label="⚡ Сгенерировать пары (Pairwise)", command=self.generate_pairs)
        m.add_command(label="⊞ Полный перебор", command=self.generate_all)
        m.tk_popup(event.x_root, event.y_root)

    def _open_context_menu(self, event: tk.Event, row_idx: int | None) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="＋ Добавить параметр (столбец)", command=self.add_inline_parameter)
        m.add_command(label="＋ Добавить условие...", command=self.add_constraint)
        m.add_separator()
        m.add_command(label="⚡ Сгенерировать пары (Pairwise)", command=self.generate_pairs)
        m.add_command(label="⊞ Полный перебор", command=self.generate_all)
        m.add_separator()
        m.add_command(
            label=("✓ Скрыть «Ожидаемый результат»" if self.model.show_expected_result else "＋ Показать «Ожидаемый результат»"),
            command=self.toggle_expected_col,
        )
        m.add_command(
            label=("✓ Скрыть «Комментарий»" if self.model.show_comment else "＋ Показать «Комментарий»"),
            command=self.toggle_comment_col,
        )
        m.add_separator()
        m.add_command(label="＋ Добавить пустую строку теста", command=self.add_empty_tc_row)
        if row_idx is not None and 0 <= row_idx < len(self.model.test_cases):
            m.add_command(label="Удалить строку теста", command=lambda: self._del_tc_row(row_idx))
        m.tk_popup(event.x_root, event.y_root)

    def add_inline_parameter(self) -> None:
        self._push_undo()
        """Adds an empty parameter column right inside the Teremok input table and focuses its header."""
        n_rows = max(self._min_input_rows, max((len(p.values) for p in self.model.parameters), default=0))
        self.model.add_parameter("", [""] * n_rows)
        new_col_idx = len(self.model.parameters) - 1
        self.render(focus_input=(0, new_col_idx))

    def add_value_row(self) -> None:
        self._push_undo()
        if not self.model.parameters:
            self.add_inline_parameter()
            return
        cur_rows = max(self._min_input_rows, max((len(p.values) for p in self.model.parameters), default=0))
        self._min_input_rows = cur_rows + 1
        for p in self.model.parameters:
            while len(p.values) < self._min_input_rows:
                p.values.append("")
        self._render_input_table(focus_input=(self._min_input_rows, 0))

    def _del_value_row(self, row_idx: int) -> None:
        self._push_undo()
        for p in self.model.parameters:
            if 0 <= row_idx < len(p.values):
                p.values.pop(row_idx)
        cur_max = max((len(p.values) for p in self.model.parameters), default=0)
        self._min_input_rows = max(1, cur_max)
        self.render()

    def add_empty_tc_row(self) -> None:
        self._push_undo()
        idx = len(self.model.test_cases) + 1
        prefix = "TC" if self.model.last_mode == "all" else "PW"
        self.model.test_cases.append(
            PairwiseTestCase(id=f"{prefix}-{idx:02d}", values={p.id: "" for p in self.model.parameters})
        )
        self._render_results_matrix(focus_cell=(len(self.model.test_cases) - 1, 1))
        self._refresh_stats()

    def _del_tc_row(self, idx: int) -> None:
        self._push_undo()
        if 0 <= idx < len(self.model.test_cases):
            self.model.test_cases.pop(idx)
            prefix = "TC" if self.model.last_mode == "all" else "PW"
            for i, tc in enumerate(self.model.test_cases, start=1):
                tc.id = f"{prefix}-{i:02d}"
            self._render_results_matrix()
            self._refresh_stats()

    def add_parameter(self) -> None:
        dlg = ParameterDialog(self, "Добавить параметр")
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.add_parameter(*dlg.result)
            self.render()

    def _edit_param(self, pid: str) -> None:
        p = next((x for x in self.model.parameters if x.id == pid), None)
        if not p:
            return
        dlg = ParameterDialog(self, "Редактировать параметр", p)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.update_parameter(pid, *dlg.result)
            self.render()

    def _del_param(self, pid: str) -> None:
        self._push_undo()
        self.model.remove_parameter(pid)
        self.render()

    def add_constraint(self) -> None:
        valid = [p for p in self.model.parameters if p.clean_values()]
        if len(valid) < 2:
            messagebox.showinfo(
                "Условие", "Заполните минимум 2 параметра со значениями, чтобы задать условие.", parent=self
            )
            return
        dlg = ConstraintDialog(self, valid)
        self.wait_window(dlg)
        if dlg.result:
            self._push_undo()
            self.model.add_constraint(*dlg.result)
            self.render()

    def _del_constraint(self, cid: str) -> None:
        self._push_undo()
        self.model.remove_constraint(cid)
        self.render()

    def generate_pairs(self) -> None:
        self._push_undo()
        ok, msg = self.model.generate_pairwise()
        self.render()
        if not ok:
            messagebox.showwarning("Внимание", msg, parent=self)
        else:
            self.status_lbl.configure(text=msg)

    def generate_all(self) -> None:
        self._push_undo()
        ok, msg = self.model.generate_all_combinations()
        self.render()
        if not ok:
            messagebox.showwarning("Полный перебор", msg, parent=self)
        else:
            self.status_lbl.configure(text=msg)

    def _presets_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(
            label="Кроссбраузерная матрица (ОС × Браузер × Роль × Тема)",
            command=lambda: self._load_preset("crossbrowser"),
        )
        m.add_command(
            label="Оформление заказа (Оплата × Доставка × Промокод × Валюта)",
            command=lambda: self._load_preset("checkout"),
        )
        x = self.presets_btn.winfo_rootx()
        y = self.presets_btn.winfo_rooty() + self.presets_btn.winfo_height()
        m.tk_popup(x, y)

    def _load_preset(self, key: str) -> None:
        self.model = create_pairwise_preset(key)
        self.title_var.set(self.model.title)
        self.desc_var.set(self.model.description)
        self.render()

    def export_xlsx(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Экспорт Pairwise в Excel",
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
