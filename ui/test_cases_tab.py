"""
Integrated Test Cases workspace tab (Написание тест-кейсов) for QAFrame v3.0.
Brings the full QA Test Case Studio v2.0 feature set seamlessly into QAFrame:
- Left panel: Test Case Suite list, Run Progress bar (Passed/Failed/Blocked/%),
  search, 4 dynamic filters (Priority, Status, Tag, Testing Type), 5 sort modes +
  clickable column headers, color-coded rows, right-click quick-status menu.
- Right panel: Responsive FlexWrapBar toolbar (Templates with custom user templates,
  Duplicate, Reset, Save Case), smooth scrollable 5-section editor:
  1. Core info (ID, Title, Project, Module, Requirement/Jira ID)
  2. Attributes & Classification (Priority, Severity, 38 Testing Types popup grouped
     into 10 classifications, Status, Environment, Automation, Author, Assignee,
     interactive file-scoped Tag checkboxes)
  3. Preconditions & Test Data (AutoGrowText)
  4. Test Steps (dynamic cards with '+ ниже', '↑', '↓', '✕', step-count spinbox)
  5. Toggleable Final Results, Postconditions & Comments (FlexWrapBar toggles)
- Full QAFrame integration: responsive horizontal/vertical split (< 940px),
  universal Undo/Redo (↶/↷ / Ctrl+Z/Ctrl+Y), Zoom, direct Ctrl+S + Эталон protection,
  and 100% Excel (.xlsx) compatibility with QA Test Case Studio v2.0 files.
"""

from __future__ import annotations

import copy
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, simpledialog, ttk
from typing import Any, Callable

from models.test_cases import (
    AUTOMATION_OPTIONS,
    DEFAULT_TEMPLATES,
    PRIORITIES,
    PRIORITY_ORDER,
    SEVERITIES,
    SORT_OPTIONS,
    STATUSES,
    TEST_TYPE_GROUPS_LEFT,
    TEST_TYPE_GROUPS_RIGHT,
    TEST_TYPE_OPTIONS,
    TestCaseSuite,
    compute_run_stats,
    export_cases_to_xlsx,
    increment_case_id,
    now_formatted,
    parse_csv_items,
)
from models.workspace_io import get_user_setting, set_user_setting
from ui.theme import CHROME, FlexWrapBar, center_window_on_parent, make_pill_button, scaled_pt

TC_PALETTE = {
    "bg": CHROME["bg"],
    "card": CHROME["surface"],
    "surface": "#f1f5f9",
    "border": CHROME["border"],
    "sep": CHROME["border_light"],
    "text": CHROME["text"],
    "text_sec": CHROME["text_secondary"],
    "text_muted": CHROME["text_muted"],
    "accent": "#4f46e5",
    "accent_hover": "#4338ca",
    "accent_soft": "#eef2ff",
    "accent_fg": "#3730a3",
    "input_bg": "#ffffff",
    "input_fg": CHROME["text"],
    "input_border": "#cbd5e1",
    "danger_bg": "#fef2f2",
    "danger_fg": "#dc2626",
    "step_hdr_bg": "#f8fafc",
    "step_hdr_fg": "#334155",
    "row_passed_bg": "#ecfdf5",
    "row_passed_fg": "#065f46",
    "row_failed_bg": "#fef2f2",
    "row_failed_fg": "#991b1b",
    "row_blocked_bg": "#fffbeb",
    "row_blocked_fg": "#92400e",
    "row_skipped_bg": "#f1f5f9",
    "row_skipped_fg": "#64748b",
    "bar_passed": "#10b981",
    "bar_failed": "#ef4444",
    "bar_blocked": "#f59e0b",
    "bar_skipped": "#94a3b8",
}


class AutoGrowText(tk.Text):
    """Multi-line Text widget that automatically grows vertically with its content."""

    def __init__(self, master: tk.Misc, min_height: int = 3, max_height: int = 24, on_modify: Callable[[], None] | None = None, **kwargs: Any) -> None:
        self._min_height = min_height
        self._max_height = max_height
        self._on_modify = on_modify
        kwargs.setdefault("height", min_height)
        kwargs.setdefault("wrap", "word")
        super().__init__(master, **kwargs)
        self.bind("<KeyRelease>", self._on_key_release, add="+")
        self.bind("<<Paste>>", self._on_edit_event, add="+")
        self.bind("<<Cut>>", self._on_edit_event, add="+")
        self.bind("<Configure>", lambda _e: self.after_idle(self.adjust_height), add="+")

    def _on_key_release(self, event: tk.Event) -> None:
        self.adjust_height()
        if self._on_modify and event.keysym not in (
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
            "Left", "Right", "Up", "Down", "Home", "End", "Prior", "Next",
            "Tab", "ISO_Left_Tab", "Escape", "Caps_Lock", "Num_Lock",
        ):
            self._on_modify()

    def _on_edit_event(self, _event: tk.Event | None = None) -> None:
        self.after_idle(self.adjust_height)
        if self._on_modify:
            self.after_idle(self._on_modify)

    def adjust_height(self) -> None:
        if getattr(self, "_adjusting", False):
            return
        self._adjusting = True
        try:
            try:
                res = self.count("1.0", "end-1c", "displaylines")
                lines = int(res[0]) if res else 1
            except Exception:
                lines = self.get("1.0", "end-1c").count("\n") + 1
            lines = max(self._min_height, min(self._max_height, lines + 1))
            if int(self.cget("height")) != lines:
                self.configure(height=lines)
        finally:
            self._adjusting = False

    def set_text(self, value: str) -> None:
        self.delete("1.0", "end")
        if value:
            self.insert("1.0", value)
        self.after_idle(self.adjust_height)


class SmoothScrollableFrame(tk.Frame):
    """Smooth mousewheel-scrollable container with scroll-position preservation."""

    def __init__(self, master: tk.Misc, bg: str = TC_PALETTE["bg"]) -> None:
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, borderwidth=0)
        self.v_scroll = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.v_scroll.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.v_scroll.pack(side="right", fill="y")

        self._suspend_update = False
        self._scroll_vel = 0.0
        self._scroll_after_id: str | None = None

        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind("<Enter>", lambda _e: self._bind_wheel())
        self.canvas.bind("<Leave>", lambda _e: self._unbind_wheel())

    def _on_inner_configure(self, _event: tk.Event | None = None) -> None:
        if self._suspend_update:
            return
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self._window_id, width=event.width)

    def get_scroll_y_px(self) -> float:
        try:
            bbox = self.canvas.bbox("all")
            if not bbox:
                return 0.0
            total_h = max(1, bbox[3] - bbox[1])
            return self.canvas.yview()[0] * total_h
        except Exception:
            return 0.0

    def restore_scroll_y_px(self, y_px: float) -> None:
        try:
            self.update_idletasks()
            bbox = self.canvas.bbox("all")
            self.canvas.configure(scrollregion=bbox)
            if not bbox:
                return
            total_h = max(1, bbox[3] - bbox[1])
            frac = max(0.0, min(1.0, y_px / total_h))
            self.canvas.yview_moveto(frac)
        except Exception:
            pass

    def _bind_wheel(self) -> None:
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel, add="+")

    def _unbind_wheel(self) -> None:
        # Leave global wheel handling intact
        pass

    def _on_mousewheel(self, event: tk.Event) -> None:
        if event.state & 0x0004:  # Ctrl+Wheel is Zoom
            return
        w = event.widget
        # Only scroll when pointer is inside this scroll area
        cur = w
        inside = False
        while cur is not None:
            if cur is self or cur is self.canvas:
                inside = True
                break
            cur = getattr(cur, "master", None)
        if not inside:
            return
        delta = -1 * (event.delta / 120.0)
        if delta:
            self.canvas.yview_scroll(int(round(delta * 3)), "units")


class TestCasesTabView(tk.Frame):
    """Full-featured Test Case Suite editor tab for QAFrame v3.0."""

    CUSTOM_TEMPLATES_KEY = "qaframe_tc_custom_templates"

    def __init__(
        self,
        parent: tk.Misc,
        model: TestCaseSuite,
        on_title_changed: Callable[[str], None] | None = None,
        zoom: float = 1.0,
    ) -> None:
        super().__init__(parent, bg=TC_PALETTE["bg"])
        self.model = model
        self.on_title_changed = on_title_changed
        self.zoom = zoom

        self._undo_stack: list[dict[str, Any]] = []
        self._redo_stack: list[dict[str, Any]] = []
        self._loading_form = False
        self._syncing_tree = False
        self._layout_mode = ""
        self._editor_tier = ""
        self._sec2_cols = 0
        self._sec1_cols = 0
        self._sec4_stacked: bool | None = None
        self._tag_cols = 4
        self._editor_width = 760
        self._mode_full_text = "Новый тест-кейс"
        self._mode_short_text = "Новый тест-кейс"
        self._updated_text = ""

        self.selected_uid: str | None = model.active_uid
        self.selected_test_types: list[str] = []
        self.selected_tags: list[str] = []
        self.pending_tags: list[str] = []
        self.tag_vars: dict[str, tk.BooleanVar] = {}
        self._flash_tags: set[str] = set()
        self.step_rows: list[dict[str, Any]] = []
        self.steps_data: list[dict[str, str]] = [{"action": "", "data": "", "expected": ""}]
        self.show_step_data: bool = False

        # Section 5 visibility
        self.show_expected = False
        self.show_actual = False
        self.show_postconditions = False
        self.show_comments = False

        # Popup state for 38 testing types
        self.test_types_popup: tk.Toplevel | None = None
        self.test_type_vars: dict[str, tk.BooleanVar] = {}
        self._last_popup_close_time = 0.0

        self._build_ui()
        self._load_initial_state()

    # ------------------------------------------------------------------
    # Public QAFrame Tab Interface (Zoom, Undo/Redo, Sync)
    # ------------------------------------------------------------------

    def set_zoom(self, zoom: float) -> None:
        self.zoom = zoom
        pt = scaled_pt(9, zoom)
        pt_bold = scaled_pt(10, zoom)
        try:
            self.suite_label.configure(font=("Segoe UI", pt_bold, "bold"))
            self.mode_label.configure(font=("Segoe UI", pt, "bold"))
            for txt in (
                self.txt_preconditions,
                self.txt_testdata,
                self.txt_expected,
                self.txt_actual,
                self.txt_postconditions,
                self.txt_comments,
            ):
                txt.configure(font=("Segoe UI", pt))
                txt.adjust_height()
            for row in self.step_rows:
                for key in ("action", "data", "expected"):
                    if row.get(key) is not None:
                        row[key].configure(font=("Segoe UI", pt))
                        row[key].adjust_height()
        except Exception:
            pass

    def _push_undo(self) -> None:
        snap = copy.deepcopy(self.model.to_dict())
        if not self._undo_stack or self._undo_stack[-1] != snap:
            self._undo_stack.append(snap)
            if len(self._undo_stack) > 60:
                self._undo_stack.pop(0)
            self._redo_stack.clear()

    def undo(self) -> None:
        if not self._undo_stack:
            return
        self._redo_stack.append(copy.deepcopy(self.model.to_dict()))
        prev = self._undo_stack.pop()
        self.model = TestCaseSuite.from_dict(prev)
        self.selected_uid = self.model.active_uid
        self._refresh_all_after_model_change()
        self.set_status("Отменено последнее действие")

    def redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(copy.deepcopy(self.model.to_dict()))
        nxt = self._redo_stack.pop()
        self.model = TestCaseSuite.from_dict(nxt)
        self.selected_uid = self.model.active_uid
        self._refresh_all_after_model_change()
        self.set_status("Действие возвращено")

    def sync_before_save(self) -> None:
        """Called by QAFrame before Ctrl+S writes the file to disk.
        Commits form changes into the suite if focus is not locked in the case list
        and the form has ID + Title (never interrupts saving an already-populated suite).
        """
        try:
            focused = self.focus_get()
            if focused is self.tree:
                return
        except Exception:
            pass
        cid = self.var_id.get().strip()
        title = self.var_title.get().strip()
        if cid and title:
            self.save_current_case(silent=True)

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        t = TC_PALETTE

        # Main responsive PanedWindow (switches horizontal <-> vertical below 940px)
        self.paned = tk.PanedWindow(
            self,
            orient="horizontal",
            bg=t["bg"],
            sashwidth=6,
            sashrelief="flat",
            bd=0,
        )
        self.paned.pack(fill="both", expand=True, padx=10, pady=(8, 6))

        # === LEFT SIDEBAR: Suite List, Run Progress, Filters, Sorting ===
        self.sidebar = tk.Frame(
            self.paned,
            bg=t["card"],
            highlightbackground=t["border"],
            highlightthickness=1,
        )

        sb_top = tk.Frame(self.sidebar, bg=t["card"])
        sb_top.pack(fill="x", padx=12, pady=(10, 6))

        tk.Label(
            sb_top,
            text="Название файла / набора:",
            bg=t["card"],
            fg=t["text_muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(0, 3))

        title_row = tk.Frame(sb_top, bg=t["card"])
        title_row.pack(fill="x")

        self.suite_title_var = tk.StringVar(value=self.model.title or "Новый набор тест-кейсов")
        self.suite_title_var.trace_add("write", self._on_suite_title_edit)
        self.suite_title_entry = ttk.Entry(
            title_row,
            textvariable=self.suite_title_var,
            font=("Segoe UI", 10, "bold"),
        )
        self.suite_title_entry.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.suite_label = tk.Label(
            title_row,
            text="0",
            bg=t["accent_soft"],
            fg=t["accent_fg"],
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=3,
        )
        self.suite_label.pack(side="right")

        # Mini Test Run Stats Bar
        stats_box = tk.Frame(
            self.sidebar,
            bg=t["surface"],
            highlightbackground=t["border"],
            highlightthickness=1,
            padx=10,
            pady=7,
        )
        stats_box.pack(fill="x", padx=12, pady=(0, 8))
        self.stats_text_lbl = tk.Label(
            stats_box,
            text="Прогон: 0%  •  ✓ 0   ✕ 0   ⊘ 0  (ост. 0)",
            bg=t["surface"],
            fg=t["text_sec"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.stats_text_lbl.pack(fill="x", pady=(0, 5))
        self.stats_canvas = tk.Canvas(stats_box, height=8, bg=t["sep"], highlightthickness=0, bd=0)
        self.stats_canvas.pack(fill="x")
        self.stats_canvas.bind("<Configure>", lambda _e: self.render_stats_bar())

        # Search, 4 Filters, Sorting
        filter_frame = tk.Frame(self.sidebar, bg=t["card"])
        filter_frame.pack(fill="x", padx=12, pady=(0, 6))

        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self.render_case_list())
        ttk.Entry(filter_frame, textvariable=self.search_var).pack(fill="x", pady=(0, 2))
        tk.Label(
            filter_frame,
            text="Поиск по ID, названию, модулю, тегам...",
            bg=t["card"],
            fg=t["text_muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(0, 5))

        f_row1 = tk.Frame(filter_frame, bg=t["card"])
        f_row1.pack(fill="x", pady=(0, 4))
        self.filter_priority_var = tk.StringVar(value="Все приоритеты")
        self.filter_status_var = tk.StringVar(value="Все статусы")
        cb_prio = ttk.Combobox(
            f_row1,
            textvariable=self.filter_priority_var,
            values=["Все приоритеты"] + [p for p in PRIORITIES if p],
            state="readonly",
            width=13,
        )
        cb_prio.pack(side="left", fill="x", expand=True, padx=(0, 4))
        cb_prio.bind("<<ComboboxSelected>>", lambda _e: self.render_case_list())

        cb_stat = ttk.Combobox(
            f_row1,
            textvariable=self.filter_status_var,
            values=["Все статусы"] + [s for s in STATUSES if s],
            state="readonly",
            width=13,
        )
        cb_stat.pack(side="left", fill="x", expand=True, padx=(4, 0))
        cb_stat.bind("<<ComboboxSelected>>", lambda _e: self.render_case_list())

        f_row2 = tk.Frame(filter_frame, bg=t["card"])
        f_row2.pack(fill="x", pady=(0, 4))
        self.filter_tag_var = tk.StringVar(value="Все теги")
        self.filter_type_var = tk.StringVar(value="Все виды")
        self.cb_filter_tag = ttk.Combobox(
            f_row2, textvariable=self.filter_tag_var, values=["Все теги"], state="readonly", width=13
        )
        self.cb_filter_tag.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.cb_filter_tag.bind("<<ComboboxSelected>>", lambda _e: self.render_case_list())

        self.cb_filter_type = ttk.Combobox(
            f_row2, textvariable=self.filter_type_var, values=["Все виды"], state="readonly", width=13
        )
        self.cb_filter_type.pack(side="left", fill="x", expand=True, padx=(4, 0))
        self.cb_filter_type.bind("<<ComboboxSelected>>", lambda _e: self.render_case_list())

        f_row3 = tk.Frame(filter_frame, bg=t["card"])
        f_row3.pack(fill="x")
        self.sort_var = tk.StringVar(value=SORT_OPTIONS[0])
        tk.Label(f_row3, text="Сортировка:", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).pack(
            side="left", padx=(0, 6)
        )
        cb_sort = ttk.Combobox(f_row3, textvariable=self.sort_var, values=SORT_OPTIONS, state="readonly")
        cb_sort.pack(side="left", fill="x", expand=True)
        cb_sort.bind("<<ComboboxSelected>>", lambda _e: self.render_case_list())

        # Case List Treeview
        tree_wrap = tk.Frame(self.sidebar, bg=t["card"])
        tree_wrap.pack(fill="both", expand=True, padx=12, pady=4)

        self.tree = ttk.Treeview(
            tree_wrap,
            columns=("id", "priority", "status", "title"),
            show="headings",
            selectmode="browse",
        )
        self.tree.heading("id", text="ID", anchor="center", command=lambda: self._quick_sort("ID (А → Я)"))
        self.tree.heading("priority", text="Приоритет", anchor="center", command=lambda: self._quick_sort("Приоритет (Critical → Low)"))
        self.tree.heading("status", text="Статус", anchor="center", command=lambda: self._quick_sort("Статус"))
        self.tree.heading("title", text="Название", anchor="w", command=lambda: self._quick_sort("Название (А → Я)"))

        self.tree.column("id", width=72, minwidth=62, anchor="center", stretch=False)
        self.tree.column("priority", width=94, minwidth=86, anchor="center", stretch=False)
        self.tree.column("status", width=106, minwidth=88, anchor="center", stretch=False)
        self.tree.column("title", width=170, minwidth=110, anchor="w", stretch=True)

        self.tree.tag_configure("st_passed", background=t["row_passed_bg"], foreground=t["row_passed_fg"])
        self.tree.tag_configure("st_failed", background=t["row_failed_bg"], foreground=t["row_failed_fg"])
        self.tree.tag_configure("st_blocked", background=t["row_blocked_bg"], foreground=t["row_blocked_fg"])
        self.tree.tag_configure("st_skipped", background=t["row_skipped_bg"], foreground=t["row_skipped_fg"])

        tree_scroll = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        tree_scroll.pack(side="right", fill="y")

        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Delete>", lambda _e: self.delete_selected_case())
        self.tree.bind("<Button-3>", self._show_tree_context_menu)
        self.tree.bind("<Button-2>", self._show_tree_context_menu)

        # Context menu with Quick Test Run Status submenu
        self.tree_menu = tk.Menu(self, tearoff=0)
        self.status_submenu = tk.Menu(self.tree_menu, tearoff=0)
        for st_label, st_val in [
            ("✓  Passed", "Passed"),
            ("✕  Failed", "Failed"),
            ("⊘  Blocked", "Blocked"),
            ("⏭  Skipped", "Skipped"),
            ("—  Утверждён", "Утверждён"),
            ("—  Готов к проверке", "Готов к проверке"),
            ("—  Черновик", "Черновик"),
        ]:
            self.status_submenu.add_command(
                label=st_label,
                command=lambda sv=st_val: self.quick_set_selected_status(sv),
            )
        self.tree_menu.add_cascade(label="Статус прогона", menu=self.status_submenu)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label="Сохранить тест-кейс", command=self.save_current_case)
        self.tree_menu.add_command(label="Экспорт кейса в Excel (.xlsx)", command=self.export_current_excel)
        self.tree_menu.add_separator()
        self.tree_menu.add_command(label="Дублировать", command=self.duplicate_current_case)
        self.tree_menu.add_command(label="Удалить (Delete)", command=self.delete_selected_case)

        sb_footer = tk.Frame(
            self.sidebar,
            bg=t["surface"],
            highlightbackground=t["border"],
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        sb_footer.pack(fill="x", side="bottom")
        make_pill_button(
            sb_footer,
            "Удалить выбранный кейс",
            self.delete_selected_case,
            accent_bg=t["danger_bg"],
            accent_fg=t["danger_fg"],
            padx=10,
            pady=5,
        ).pack(fill="x")

        # === RIGHT EDITOR PANEL ===
        self.right_panel = tk.Frame(self.paned, bg=t["bg"])

        # Responsive editor header:
        # - Wide (100% screen): 1 single horizontal row (status + date LEFT, all actions RIGHT)
        # - Tiles (50% & 25% screen): symmetrical 2x3 equal-width tile grid
        self.toolbar_card = tk.Frame(
            self.right_panel,
            bg=t["card"],
            highlightbackground=t["border"],
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        self.toolbar_card.pack(fill="x", pady=(0, 8))

        self.toolbar_grid = tk.Frame(self.toolbar_card, bg=t["card"])
        self.toolbar_grid.pack(fill="x")

        self.mode_label = tk.Label(
            self.toolbar_grid,
            text="Новый тест-кейс",
            bg=t["accent_soft"],
            fg=t["accent_fg"],
            font=("Segoe UI", 9, "bold"),
            padx=9,
            pady=4,
            anchor="w",
        )
        self.updated_label = tk.Label(
            self.toolbar_grid,
            text="",
            bg=t["card"],
            fg=t["text_muted"],
            font=("Segoe UI", 8),
            anchor="w",
            padx=4,
        )
        self.btn_new_case = make_pill_button(
            self.toolbar_grid,
            "＋ Новый",
            self.start_new_case,
            accent_bg=t["accent_soft"],
            accent_fg=t["accent_fg"],
            padx=9,
            pady=4,
        )
        self.btn_templates = make_pill_button(
            self.toolbar_grid, "Шаблоны ▾", self._show_templates_menu, padx=8, pady=4
        )
        self.btn_duplicate = make_pill_button(
            self.toolbar_grid, "Дублировать", self.duplicate_current_case, padx=8, pady=4
        )
        self.btn_reset = make_pill_button(
            self.toolbar_grid, "Сбросить", self.reset_form, padx=8, pady=4
        )
        self.toolbar_sep = tk.Frame(self.toolbar_grid, bg=t["border"], width=1, height=22)
        self.btn_save_case = make_pill_button(
            self.toolbar_grid,
            "Сохранить кейс",
            self.save_current_case,
            accent_bg=t["accent"],
            accent_fg="#ffffff",
            padx=11,
            pady=4,
        )

        # Scrollable 5-section Form
        self.scroll_area = SmoothScrollableFrame(self.right_panel, bg=t["bg"])
        self.scroll_area.pack(fill="both", expand=True)
        form = self.scroll_area.inner

        # --- Section 1: Core Info ---
        sec1 = self._create_section(form, "1. Основная информация")
        g1 = tk.Frame(sec1, bg=t["card"])
        g1.pack(fill="x")
        g1.columnconfigure(0, weight=1)
        g1.columnconfigure(1, weight=3)

        self.var_id = tk.StringVar()
        self.var_title = tk.StringVar()
        tk.Label(
            g1, text="ID тест-кейса *", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8), anchor="w"
        ).grid(row=0, column=0, sticky="ew", padx=(0, 10), pady=(0, 3))
        self.cb_id = ttk.Combobox(g1, textvariable=self.var_id, values=[], state="normal")
        self.cb_id.grid(row=1, column=0, sticky="ew", padx=(0, 10))
        self.cb_id.bind("<<ComboboxSelected>>", self._on_id_dropdown_selected)
        self._labeled_entry(g1, "Название (Title / Summary) *", self.var_title, 0, 1)

        self.g1b = tk.Frame(sec1, bg=t["card"])
        self.g1b.pack(fill="x", pady=(10, 0))
        self.var_project = tk.StringVar()
        self.var_module = tk.StringVar()
        self.var_requirement = tk.StringVar()
        self._sec1_fields = [
            self._make_field_pair(self.g1b, "Проект / Продукт", self.var_project, "entry"),
            self._make_field_pair(self.g1b, "Модуль / Компонент", self.var_module, "entry"),
            self._make_field_pair(self.g1b, "Связанное требование / Jira ID", self.var_requirement, "entry"),
        ]

        # --- Section 2: Attributes & Classification ---
        sec2 = self._create_section(form, "2. Атрибуты и классификация")
        self.g2 = tk.Frame(sec2, bg=t["card"])
        self.g2.pack(fill="x")

        self.var_priority = tk.StringVar(value="")
        self.var_severity = tk.StringVar(value="")
        self.var_status = tk.StringVar(value="")
        self.var_environment = tk.StringVar()
        self.var_automation = tk.StringVar(value="")
        self.var_author = tk.StringVar()
        self.var_assignee = tk.StringVar()

        lbl_types = tk.Label(
            self.g2,
            text="Вид тестирования (чекбоксы)",
            bg=t["card"],
            fg=t["text_sec"],
            font=("Segoe UI", 8),
            anchor="w",
        )
        self.btn_test_types = tk.Button(
            self.g2,
            text="— Не выбрано —  ▾",
            command=self._toggle_test_types_popup,
            bg=t["input_bg"],
            fg=t["text"],
            activebackground=t["surface"],
            relief="solid",
            bd=1,
            anchor="w",
            padx=8,
            pady=3,
            font=("Segoe UI", 9),
            cursor="hand2",
        )

        self._sec2_fields = [
            self._make_field_pair(self.g2, "Приоритет (Priority)", self.var_priority, "combo", PRIORITIES),
            self._make_field_pair(self.g2, "Серьёзность (Severity)", self.var_severity, "combo", SEVERITIES),
            (lbl_types, self.btn_test_types),
            self._make_field_pair(self.g2, "Статус", self.var_status, "combo", STATUSES),
            self._make_field_pair(self.g2, "Окружение (Environment)", self.var_environment, "entry"),
            self._make_field_pair(self.g2, "Автоматизация", self.var_automation, "combo", AUTOMATION_OPTIONS),
            self._make_field_pair(self.g2, "Автор", self.var_author, "entry"),
            self._make_field_pair(self.g2, "Исполнитель", self.var_assignee, "entry"),
        ]

        # Tags / Labels
        g2b = tk.Frame(sec2, bg=t["card"])
        g2b.pack(fill="x", pady=(12, 0))
        tk.Label(g2b, text="Теги / Метки", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8), anchor="w").pack(
            anchor="w", pady=(0, 3)
        )
        tag_input_row = tk.Frame(g2b, bg=t["card"])
        tag_input_row.pack(fill="x")
        self.var_new_tag = tk.StringVar()
        self.entry_new_tag = ttk.Entry(tag_input_row, textvariable=self.var_new_tag)
        self.entry_new_tag.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entry_new_tag.bind("<Return>", lambda _e: self.add_new_tag())
        make_pill_button(tag_input_row, "+ Добавить тег", self.add_new_tag, padx=10, pady=3).pack(side="left")

        self.tags_hint_lbl = tk.Label(
            g2b,
            text="Введите тег (или несколько через запятую) и нажмите «+ Добавить тег» — закрепятся после сохранения кейса",
            bg=t["card"],
            fg=t["text_muted"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
            wraplength=520,
        )
        self.tags_hint_lbl.pack(fill="x", anchor="w", pady=(3, 5))

        self.tags_checkbox_frame = tk.Frame(
            g2b, bg=t["surface"], highlightbackground=t["border"], highlightthickness=1, padx=10, pady=8
        )
        self.tags_checkbox_frame.pack(fill="x")

        # --- Section 3: Preconditions & Test Data ---
        sec3 = self._create_section(form, "3. Предусловия и тестовые данные")
        g3 = tk.Frame(sec3, bg=t["card"])
        g3.pack(fill="x")
        g3.columnconfigure(0, weight=1)
        g3.columnconfigure(1, weight=1)
        self.txt_preconditions = self._labeled_text(g3, "Предусловия (Preconditions)", 0, 0, min_height=4, padx=(0, 10))
        self.txt_testdata = self._labeled_text(g3, "Тестовые данные (Test Data)", 0, 1, min_height=4)

        # --- Section 4: Test Steps ---
        sec4 = self._create_section(form, "4. Шаги воспроизведения (Test Steps)", with_steps_controls=True)
        self.steps_container = tk.Frame(sec4, bg=t["card"])
        self.steps_container.pack(fill="x")

        # --- Section 5: Results, Postconditions & Comments (Toggleable) ---
        self.sec5_card = self._create_section(form, "5. Итоговый результат и постусловия", with_sec5_toggles=True)
        self.sec5_results_row = tk.Frame(self.sec5_card, bg=t["card"])

        self.expected_box = tk.Frame(self.sec5_results_row, bg=t["card"])
        self.expected_box.columnconfigure(0, weight=1)
        self.txt_expected = self._labeled_text(
            self.expected_box, "Общий ожидаемый результат (Expected Result)", 0, 0, min_height=4
        )

        self.actual_box = tk.Frame(self.sec5_results_row, bg=t["card"])
        self.actual_box.columnconfigure(0, weight=1)
        self.txt_actual = self._labeled_text(
            self.actual_box, "Фактический результат (Actual Result)", 0, 0, min_height=4
        )

        self.post_box = tk.Frame(self.sec5_card, bg=t["card"])
        self.post_box.columnconfigure(0, weight=1)
        self.txt_postconditions = self._labeled_text(
            self.post_box, "Постусловия (Postconditions)", 0, 0, min_height=4
        )

        self.comments_box = tk.Frame(self.sec5_card, bg=t["card"])
        self.comments_box.columnconfigure(0, weight=1)
        self.txt_comments = self._labeled_text(
            self.comments_box, "Комментарии / Примечания", 0, 0, min_height=3
        )

        self.sec5_placeholder = tk.Frame(
            self.sec5_card,
            bg=t["surface"],
            highlightbackground=t["border"],
            highlightthickness=1,
            padx=16,
            pady=18,
        )
        tk.Label(
            self.sec5_placeholder,
            text="Все поля раздела скрыты",
            bg=t["surface"],
            fg=t["text_sec"],
            font=("Segoe UI", 9, "bold"),
        ).pack()
        self.sec5_ph_desc = tk.Label(
            self.sec5_placeholder,
            text="Нажмите на нужные кнопки выше, чтобы добавить «Общий ожидаемый результат», «Фактический результат», «Постусловия» или «Комментарии».",
            bg=t["surface"],
            fg=t["text_muted"],
            font=("Segoe UI", 8),
            wraplength=560,
            justify="center",
        )
        self.sec5_ph_desc.pack(pady=(3, 0))

        self._update_section5_layout(preserve_scroll=False)

        # Bottom Status Bar
        self.status_bar = tk.Label(
            self,
            text="Готово к работе",
            bg=t["card"],
            fg=t["text_sec"],
            anchor="w",
            padx=12,
            pady=5,
            font=("Segoe UI", 8),
            highlightbackground=t["sep"],
            highlightthickness=1,
        )
        self.status_bar.pack(side="bottom", fill="x")

        self._apply_responsive_layout(1200, 760)
        self._apply_editor_responsive(760)
        self.bind("<Configure>", self._on_resize, add="+")
        self.right_panel.bind("<Configure>", self._on_editor_resize, add="+")

    def _on_resize(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        w = int(getattr(event, "width", 0))
        h = int(getattr(event, "height", 0))
        if w > 120:
            self._apply_responsive_layout(w, h)

    def _on_editor_resize(self, event: tk.Event) -> None:
        if event.widget is not self.right_panel:
            return
        ew = int(getattr(event, "width", 0))
        if ew > 120:
            self._apply_editor_responsive(ew)

    def _apply_responsive_layout(self, width: int, height: int = 760) -> None:
        if width < 940:
            target = "narrow"
        elif width < 1140:
            target = "medium"
        else:
            target = "wide"

        if target != self._layout_mode:
            existing = {str(p) for p in self.paned.panes()}
            for pane in (self.sidebar, self.right_panel):
                if str(pane) in existing:
                    try:
                        self.paned.forget(pane)
                    except tk.TclError:
                        pass
            if target == "narrow":
                # Stacked vertical mode (e.g. 25% quarter-screen): guarantee visible case list!
                avail_h = max(620, height - 40)
                sb_h = max(380, min(460, int(avail_h * 0.45)))
                self.paned.configure(orient="vertical")
                self.tree.configure(height=6)
                self.paned.add(self.sidebar, height=sb_h, minsize=330, stretch="never")
                self.paned.add(self.right_panel, minsize=260, stretch="always")
                self.tree.column("id", width=64, minwidth=54)
                self.tree.column("priority", width=80, minwidth=70)
                self.tree.column("status", width=88, minwidth=74)
                self.tree.column("title", width=150, minwidth=90)
                self.after_idle(lambda h_val=sb_h: self._safe_place_sash(0, h_val))
            elif target == "medium":
                # Half-screen (~960px): compact sidebar so editor gets comfortable room
                self.paned.configure(orient="horizontal")
                self.paned.add(self.sidebar, width=370, minsize=310, stretch="never")
                self.paned.add(self.right_panel, minsize=400, stretch="always")
                self.tree.column("id", width=66, minwidth=56)
                self.tree.column("priority", width=84, minwidth=74)
                self.tree.column("status", width=92, minwidth=78)
                self.tree.column("title", width=120, minwidth=90)
                self.after_idle(lambda: self._safe_place_sash(370, 0))
            else:
                self.paned.configure(orient="horizontal")
                self.paned.add(self.sidebar, width=445, minsize=340, stretch="never")
                self.paned.add(self.right_panel, minsize=420, stretch="always")
                self.tree.column("id", width=72, minwidth=62)
                self.tree.column("priority", width=94, minwidth=86)
                self.tree.column("status", width=106, minwidth=88)
                self.tree.column("title", width=170, minwidth=110)
            self._layout_mode = target

    def _safe_place_sash(self, x: int, y: int) -> None:
        try:
            self.paned.sash_place(0, x, y)
        except Exception:
            pass

    def _set_mode_text(self, full_text: str, short_text: str | None = None) -> None:
        self._mode_full_text = full_text
        self._mode_short_text = short_text or full_text
        self._sync_mode_label_display()

    def _sync_mode_label_display(self) -> None:
        text = self._mode_full_text
        if self._editor_tier == "tiles":
            tile_w = max(80, (self._editor_width - 24 - 12) // 3)
            max_text_w = max(40, tile_w - 14)
            try:
                f = tkfont.Font(font=self.mode_label.cget("font"))
                if f.measure(text) > max_text_w:
                    text = self._mode_short_text
                if f.measure(text) > max_text_w:
                    trimmed = text
                    while len(trimmed) > 3 and f.measure(trimmed + "…") > max_text_w:
                        trimmed = trimmed[:-1]
                    text = trimmed.rstrip() + "…"
            except Exception:
                pass
        self.mode_label.configure(text=text)

    def _set_updated_text(self, text: str) -> None:
        self._updated_text = text
        self.updated_label.configure(text=text)
        if self._editor_tier == "tiles":
            if text.strip():
                self.updated_label.grid(row=2, column=0, columnspan=3, sticky="w", padx=3, pady=(3, 1))
            else:
                self.updated_label.grid_forget()

    def _apply_editor_responsive(self, ew: int) -> None:
        self._editor_width = ew
        # Dynamic wraplengths so hints never clip
        wrap_w = max(200, ew - 64)
        if hasattr(self, "tags_hint_lbl"):
            self.tags_hint_lbl.configure(wraplength=wrap_w)
        if hasattr(self, "sec5_ph_desc"):
            self.sec5_ph_desc.configure(wraplength=max(200, ew - 84))

        # 1. Right editor toolbar:
        # - wide (100% screen): 1 single horizontal row (status + date LEFT, all actions RIGHT)
        # - tiles (50% & 25% screen): symmetrical 2x3 equal-width tiles
        inner_w = max(120, ew - 24)
        btns_total_w = (
            max(60, self.btn_new_case.winfo_reqwidth())
            + max(60, self.btn_templates.winfo_reqwidth())
            + max(60, self.btn_duplicate.winfo_reqwidth())
            + max(60, self.btn_reset.winfo_reqwidth())
            + max(80, self.btn_save_case.winfo_reqwidth())
            + 34
        )
        tier = "wide" if inner_w >= btns_total_w + 300 else "tiles"

        if tier != self._editor_tier:
            self._editor_tier = tier
            for w in (
                self.mode_label,
                self.updated_label,
                self.btn_new_case,
                self.btn_templates,
                self.btn_duplicate,
                self.btn_reset,
                self.toolbar_sep,
                self.btn_save_case,
            ):
                w.grid_forget()
            for c in range(8):
                self.toolbar_grid.columnconfigure(c, weight=0, uniform="")
            for r in range(3):
                self.toolbar_grid.rowconfigure(r, weight=0, uniform="")

            if tier == "wide":
                self.toolbar_card.configure(padx=10, pady=8)
                self.toolbar_grid.columnconfigure(1, weight=1)
                self.mode_label.configure(anchor="w", padx=9, pady=4)
                self.mode_label.grid(row=0, column=0, sticky="w")
                self.updated_label.grid(row=0, column=1, sticky="ew", padx=(6, 8))
                self.btn_new_case.grid(row=0, column=2, padx=(0, 5))
                self.btn_templates.grid(row=0, column=3, padx=(0, 5))
                self.btn_duplicate.grid(row=0, column=4, padx=(0, 5))
                self.btn_reset.grid(row=0, column=5, padx=(0, 6))
                self.toolbar_sep.grid(row=0, column=6, padx=(0, 6))
                self.btn_save_case.grid(row=0, column=7)
            else:
                self.toolbar_card.configure(padx=7, pady=5)
                for c in range(3):
                    self.toolbar_grid.columnconfigure(c, weight=1, uniform="tb_tile")
                for r in range(2):
                    self.toolbar_grid.rowconfigure(r, weight=1, uniform="tb_row")
                self.mode_label.configure(anchor="center", padx=6, pady=4)
                tiles = [
                    (self.mode_label, 0, 0),
                    (self.btn_new_case, 0, 1),
                    (self.btn_save_case, 0, 2),
                    (self.btn_duplicate, 1, 0),
                    (self.btn_reset, 1, 1),
                    (self.btn_templates, 1, 2),
                ]
                for w, r, c in tiles:
                    w.grid(row=r, column=c, sticky="nsew", padx=3, pady=3)
                if self._updated_text.strip():
                    self.updated_label.grid(row=2, column=0, columnspan=3, sticky="w", padx=3, pady=(3, 1))
        self._sync_mode_label_display()

        # 2. Section 1 (Project / Module / Requirement): 3 cols >= 540px, else 2 cols
        s1_cols = 3 if ew >= 540 else 2
        if s1_cols != self._sec1_cols and hasattr(self, "_sec1_fields"):
            self._sec1_cols = s1_cols
            for lbl, wdg in self._sec1_fields:
                lbl.grid_forget()
                wdg.grid_forget()
            for c in range(3):
                self.g1b.columnconfigure(c, weight=(1 if c < s1_cols else 0), uniform=("s1" if c < s1_cols else ""))
            if s1_cols == 3:
                for idx, (lbl, wdg) in enumerate(self._sec1_fields):
                    px = (0, 10) if idx < 2 else 0
                    lbl.grid(row=0, column=idx, sticky="ew", padx=px, pady=(0, 3))
                    wdg.grid(row=1, column=idx, sticky="ew", padx=px)
            else:
                (l0, w0), (l1, w1), (l2, w2) = self._sec1_fields
                l0.grid(row=0, column=0, sticky="ew", padx=(0, 8), pady=(0, 3))
                w0.grid(row=1, column=0, sticky="ew", padx=(0, 8))
                l1.grid(row=0, column=1, sticky="ew", pady=(0, 3))
                w1.grid(row=1, column=1, sticky="ew")
                l2.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 3))
                w2.grid(row=3, column=0, columnspan=2, sticky="ew")

        # 3. Section 2 (8 attributes): 4x2 >= 660px, else 2x4 so labels NEVER clip
        s2_cols = 4 if ew >= 660 else 2
        if s2_cols != self._sec2_cols and hasattr(self, "_sec2_fields"):
            self._sec2_cols = s2_cols
            for lbl, wdg in self._sec2_fields:
                lbl.grid_forget()
                wdg.grid_forget()
            for c in range(4):
                self.g2.columnconfigure(c, weight=(1 if c < s2_cols else 0), uniform=("sec2_cols" if c < s2_cols else ""))
            for idx, (lbl, wdg) in enumerate(self._sec2_fields):
                r_group, col = divmod(idx, s2_cols)
                px = (0, 8) if col < (s2_cols - 1) else 0
                py_top = 0 if r_group == 0 else 10
                lbl.grid(row=r_group * 2, column=col, sticky="ew", padx=px, pady=(py_top, 3))
                wdg.grid(row=r_group * 2 + 1, column=col, sticky="ew", padx=px)

        # 3b. Tag checkboxes grid columns: 4 (>=740) -> 3 (>=500) -> 2 (<500)
        tag_cols = 4 if ew >= 740 else (3 if ew >= 500 else 2)
        if tag_cols != self._tag_cols and hasattr(self, "tags_checkbox_frame"):
            self._tag_cols = tag_cols
            self.render_tag_checkboxes(preserve_scroll=True)
        elif hasattr(self, "_tags_empty_lbl") and self._tags_empty_lbl.winfo_exists():
            self._tags_empty_lbl.configure(wraplength=max(180, ew - 84))

        # 4. Section 4 (Test Steps header): single row >= 740px, else stacked FlexWrapBar
        want_s4_stack = ew < 740
        if want_s4_stack != self._sec4_stacked and hasattr(self, "steps_ctrl_wrap"):
            self._sec4_stacked = want_s4_stack
            self.sec4_title_lbl.pack_forget()
            self.steps_ctrl_wrap.pack_forget()
            if want_s4_stack:
                self.sec4_title_lbl.pack(side="top", anchor="w")
                self.steps_ctrl_wrap.set_align("left")
                self.steps_ctrl_wrap.pack(side="top", fill="x", pady=(6, 0))
            else:
                self.sec4_title_lbl.pack(side="left")
                self.steps_ctrl_wrap.set_align("right")
                self.steps_ctrl_wrap.pack(side="left", fill="x", expand=True, padx=(10, 0))
            self.steps_ctrl_wrap.after_idle(self.steps_ctrl_wrap.reflow)

    def _create_section(
        self,
        parent: tk.Misc,
        title: str,
        with_steps_controls: bool = False,
        with_sec5_toggles: bool = False,
    ) -> tk.Frame:
        t = TC_PALETTE
        card = tk.Frame(
            parent,
            bg=t["card"],
            highlightbackground=t["border"],
            highlightthickness=1,
            padx=14,
            pady=12,
        )
        card.pack(fill="x", pady=(0, 10), padx=(0, 6))

        hdr = tk.Frame(card, bg=t["card"])
        hdr.pack(fill="x", pady=(0, 8))
        title_lbl = tk.Label(hdr, text=title, bg=t["card"], fg=t["text"], font=("Segoe UI", 10, "bold"))
        title_lbl.pack(side="left")

        if with_steps_controls:
            self.sec4_title_lbl = title_lbl
            self.steps_ctrl_wrap = FlexWrapBar(hdr, bg=t["card"], padx=0, pady=0, gap_x=6, gap_y=4, align="right")
            self.steps_ctrl_wrap.pack(side="left", fill="x", expand=True, padx=(10, 0))
            step_cnt_box = tk.Frame(self.steps_ctrl_wrap, bg=t["card"])
            tk.Label(step_cnt_box, text="Шагов:", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).pack(
                side="left", padx=(0, 4)
            )
            self.var_step_count = tk.StringVar(value="1")
            self.spin_steps = ttk.Spinbox(
                step_cnt_box, from_=1, to=50, width=4, textvariable=self.var_step_count, justify="center"
            )
            self.spin_steps.pack(side="left", padx=(0, 4))
            self.spin_steps.bind("<Return>", lambda _e: self.apply_step_count())
            btn_apply = make_pill_button(step_cnt_box, "Применить", self.apply_step_count, padx=8, pady=3)
            btn_apply.pack(side="left")
            self.btn_toggle_step_data = make_pill_button(
                self.steps_ctrl_wrap, "+ Тестовые данные", self.toggle_step_data, padx=8, pady=3
            )
            btn_add_step = make_pill_button(self.steps_ctrl_wrap, "+ Добавить шаг", self.add_step, padx=8, pady=3)
            self.steps_ctrl_wrap.add_items([step_cnt_box, self.btn_toggle_step_data, btn_add_step])

        if with_sec5_toggles:
            toggles = FlexWrapBar(card, bg=t["card"], padx=0, pady=2, gap_x=6, gap_y=4)
            toggles.pack(fill="x", pady=(0, 8))
            self.btn_toggle_expected = make_pill_button(
                toggles, "+ Общий ожидаемый результат", lambda: self.toggle_section5_field("expected"), padx=9, pady=4
            )
            self.btn_toggle_actual = make_pill_button(
                toggles, "+ Фактический результат", lambda: self.toggle_section5_field("actual"), padx=9, pady=4
            )
            self.btn_toggle_post = make_pill_button(
                toggles, "+ Постусловия", lambda: self.toggle_section5_field("post"), padx=9, pady=4
            )
            self.btn_toggle_comments = make_pill_button(
                toggles, "+ Комментарии", lambda: self.toggle_section5_field("comments"), padx=9, pady=4
            )
            toggles.add_items(
                [self.btn_toggle_expected, self.btn_toggle_actual, self.btn_toggle_post, self.btn_toggle_comments]
            )

        tk.Frame(card, bg=t["sep"], height=1).pack(fill="x", pady=(0, 8))
        return card

    def _make_field_pair(
        self,
        parent: tk.Misc,
        label: str,
        var: tk.StringVar,
        kind: str = "entry",
        values: list[str] | None = None,
    ) -> tuple[tk.Label, tk.Widget]:
        t = TC_PALETTE
        lbl = tk.Label(
            parent,
            text=label,
            bg=t["card"],
            fg=t["text_sec"],
            font=("Segoe UI", 8),
            anchor="w",
            justify="left",
        )
        if kind == "combo":
            wdg: tk.Widget = ttk.Combobox(parent, textvariable=var, values=values or [], state="readonly")
        else:
            wdg = ttk.Entry(parent, textvariable=var)
        return lbl, wdg

    def _on_id_dropdown_selected(self, _event: tk.Event | None = None) -> None:
        picked = self.var_id.get().strip()
        if not picked:
            return
        existing_ids = [str(tc.get("id", "")).strip() for tc in self.model.cases if tc.get("id")]
        next_id = increment_case_id(picked, existing_ids)
        if next_id and next_id != picked:
            self.var_id.set(next_id)
            try:
                self.cb_id.icursor("end")
            except Exception:
                pass
            self.set_status(f"ID автоматически увеличен: {picked} → {next_id} (можно изменить вручную)")

    def _labeled_entry(
        self,
        parent: tk.Misc,
        label: str,
        var: tk.StringVar,
        row: int,
        col: int,
        padx: tuple[int, int] | int = 0,
        pady_top: int = 0,
    ) -> ttk.Entry:
        t = TC_PALETTE
        tk.Label(parent, text=label, bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8), anchor="w").grid(
            row=row, column=col, sticky="ew", padx=padx, pady=(pady_top, 3)
        )
        ent = ttk.Entry(parent, textvariable=var)
        ent.grid(row=row + 1, column=col, sticky="ew", padx=padx)
        return ent

    def _labeled_combo(
        self,
        parent: tk.Misc,
        label: str,
        var: tk.StringVar,
        values: list[str],
        row: int,
        col: int,
        padx: tuple[int, int] | int = 0,
        pady_top: int = 0,
    ) -> ttk.Combobox:
        t = TC_PALETTE
        tk.Label(parent, text=label, bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
            row=row, column=col, sticky="w", padx=padx, pady=(pady_top, 3)
        )
        cb = ttk.Combobox(parent, textvariable=var, values=values, state="readonly")
        cb.grid(row=row + 1, column=col, sticky="ew", padx=padx)
        return cb

    def _labeled_text(
        self,
        parent: tk.Misc,
        label: str,
        row: int,
        col: int,
        min_height: int = 4,
        padx: tuple[int, int] | int = 0,
    ) -> AutoGrowText:
        t = TC_PALETTE
        tk.Label(parent, text=label, bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
            row=row, column=col, sticky="w", padx=padx, pady=(0, 3)
        )
        txt = AutoGrowText(
            parent,
            min_height=min_height,
            font=("Segoe UI", scaled_pt(9, self.zoom)),
            bg=t["input_bg"],
            fg=t["input_fg"],
            insertbackground=t["input_fg"],
            relief="solid",
            bd=1,
            padx=7,
            pady=5,
        )
        txt.grid(row=row + 1, column=col, sticky="nsew", padx=padx)
        return txt

    def _on_suite_title_edit(self, *_args: object) -> None:
        new_t = self.suite_title_var.get().strip() or "Новый набор тест-кейсов"
        self.model.title = new_t
        if self.on_title_changed:
            self.on_title_changed(new_t)

    def set_status(self, message: str) -> None:
        self.status_bar.configure(text=message)

    # ------------------------------------------------------------------
    # Initial Load & Model Refresh
    # ------------------------------------------------------------------

    def _load_initial_state(self) -> None:
        self.model.collect_all_tags()
        self.render_case_list()
        if self.model.cases:
            target = next((c for c in self.model.cases if c.get("uid") == self.selected_uid), self.model.cases[0])
            self.select_case(target["uid"])
        else:
            self.start_new_case(silent=True)

    def _refresh_all_after_model_change(self) -> None:
        if hasattr(self, "suite_title_var") and self.suite_title_var.get() != self.model.title:
            self.suite_title_var.set(self.model.title)
        self.model.collect_all_tags()
        self.render_case_list()
        if self.model.cases:
            target = next((c for c in self.model.cases if c.get("uid") == self.selected_uid), self.model.cases[0])
            self.select_case(target["uid"])
        else:
            self.start_new_case(silent=True)

    # ------------------------------------------------------------------
    # Section 5 Toggleable Fields
    # ------------------------------------------------------------------

    def toggle_section5_field(self, field_name: str) -> None:
        focus_w = None
        if field_name == "expected":
            self.show_expected = not self.show_expected
            if self.show_expected:
                focus_w = self.txt_expected
        elif field_name == "actual":
            self.show_actual = not self.show_actual
            if self.show_actual:
                focus_w = self.txt_actual
        elif field_name == "post":
            self.show_postconditions = not self.show_postconditions
            if self.show_postconditions:
                focus_w = self.txt_postconditions
        elif field_name == "comments":
            self.show_comments = not self.show_comments
            if self.show_comments:
                focus_w = self.txt_comments
        self._update_section5_layout(preserve_scroll=True)
        if focus_w is not None:
            focus_w.focus_set()

    def _style_sec5_btn(self, btn: tk.Button, is_on: bool, label: str) -> None:
        t = TC_PALETTE
        if is_on:
            btn.configure(text=f"✓ {label}", bg=t["accent_soft"], fg=t["accent_fg"])
        else:
            btn.configure(text=f"+ {label}", bg=CHROME["pill_bg"], fg=CHROME["text"])

    def _update_section5_layout(self, preserve_scroll: bool = True) -> None:
        saved_y = self.scroll_area.get_scroll_y_px() if preserve_scroll else 0.0
        self.scroll_area._suspend_update = True
        try:
            self.sec5_results_row.pack_forget()
            self.expected_box.grid_forget()
            self.actual_box.grid_forget()
            self.post_box.pack_forget()
            self.comments_box.pack_forget()
            self.sec5_placeholder.pack_forget()

            self._style_sec5_btn(self.btn_toggle_expected, self.show_expected, "Общий ожидаемый результат")
            self._style_sec5_btn(self.btn_toggle_actual, self.show_actual, "Фактический результат")
            self._style_sec5_btn(self.btn_toggle_post, self.show_postconditions, "Постусловия")
            self._style_sec5_btn(self.btn_toggle_comments, self.show_comments, "Комментарии")

            any_visible = self.show_expected or self.show_actual or self.show_postconditions or self.show_comments
            if not any_visible:
                self.sec5_placeholder.pack(fill="x", pady=(4, 2))
            else:
                if self.show_expected or self.show_actual:
                    self.sec5_results_row.pack(fill="x", pady=(0, 10))
                    if self.show_expected and self.show_actual:
                        self.sec5_results_row.columnconfigure(0, weight=1)
                        self.sec5_results_row.columnconfigure(1, weight=1)
                        self.expected_box.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
                        self.actual_box.grid(row=0, column=1, sticky="nsew")
                    elif self.show_expected:
                        self.sec5_results_row.columnconfigure(0, weight=1)
                        self.sec5_results_row.columnconfigure(1, weight=0)
                        self.expected_box.grid(row=0, column=0, columnspan=2, sticky="nsew")
                    else:
                        self.sec5_results_row.columnconfigure(0, weight=1)
                        self.sec5_results_row.columnconfigure(1, weight=0)
                        self.actual_box.grid(row=0, column=0, columnspan=2, sticky="nsew")
                if self.show_postconditions:
                    self.post_box.pack(fill="x", pady=(0, 10))
                if self.show_comments:
                    self.comments_box.pack(fill="x")
        finally:
            self.scroll_area._suspend_update = False
            if preserve_scroll:
                self.scroll_area.restore_scroll_y_px(saved_y)

    # ------------------------------------------------------------------
    # 38 Testing Types Grouped Popup
    # ------------------------------------------------------------------

    def _update_test_types_button_text(self) -> None:
        if not self.selected_test_types:
            self.btn_test_types.configure(text="— Не выбрано —  ▾")
        elif len(self.selected_test_types) == 1:
            self.btn_test_types.configure(text=f"{self.selected_test_types[0]}  ▾")
        else:
            first = self.selected_test_types[0]
            self.btn_test_types.configure(text=f"{first} (+{len(self.selected_test_types) - 1})  ▾")

    def _close_test_types_popup(self) -> None:
        if self.test_types_popup is not None:
            try:
                self.test_types_popup.destroy()
            except Exception:
                pass
            self.test_types_popup = None

    def _toggle_test_types_popup(self) -> None:
        if self.test_types_popup is not None and self.test_types_popup.winfo_exists():
            self._close_test_types_popup()
            return

        t = TC_PALETTE
        popup = tk.Toplevel(self)
        popup.title("Виды тестирования")
        popup.transient(self.winfo_toplevel())
        popup.configure(bg=t["card"])
        popup.resizable(True, True)
        self.test_types_popup = popup

        top_bar = tk.Frame(popup, bg=t["surface"], padx=14, pady=10)
        top_bar.pack(fill="x")
        tk.Label(
            top_bar,
            text="Выберите виды тестирования (38 видов по 10 классификациям)",
            bg=t["surface"],
            fg=t["text"],
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        def _clear_all() -> None:
            for v in self.test_type_vars.values():
                v.set(False)
            self.selected_test_types = []
            self._update_test_types_button_text()

        make_pill_button(top_bar, "Сбросить все", _clear_all, padx=10, pady=3).pack(side="right", padx=(6, 0))
        make_pill_button(
            top_bar, "Готово", self._close_test_types_popup, accent_bg=t["accent"], accent_fg="#ffffff", padx=12, pady=3
        ).pack(side="right")

        scroll = SmoothScrollableFrame(popup, bg=t["card"])
        scroll.pack(fill="both", expand=True, padx=10, pady=8)
        body = scroll.inner
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)

        self.test_type_vars.clear()
        cur_set = set(self.selected_test_types)

        def _on_toggle(opt_name: str, var: tk.BooleanVar) -> None:
            if var.get():
                if opt_name not in self.selected_test_types:
                    self.selected_test_types.append(opt_name)
            else:
                if opt_name in self.selected_test_types:
                    self.selected_test_types.remove(opt_name)
            self._update_test_types_button_text()

        for col_idx, groups in enumerate((TEST_TYPE_GROUPS_LEFT, TEST_TYPE_GROUPS_RIGHT)):
            col_frame = tk.Frame(body, bg=t["card"])
            col_frame.grid(row=0, column=col_idx, sticky="nsew", padx=(0 if col_idx == 0 else 10, 0))
            for grp_title, items in groups:
                tk.Label(
                    col_frame,
                    text=grp_title,
                    bg=t["card"],
                    fg=t["accent_fg"],
                    font=("Segoe UI", 9, "bold"),
                    anchor="w",
                ).pack(fill="x", pady=(8, 3))
                for opt in items:
                    v = tk.BooleanVar(value=(opt in cur_set))
                    self.test_type_vars[opt] = v
                    cb = tk.Checkbutton(
                        col_frame,
                        text=opt,
                        variable=v,
                        command=lambda o=opt, bv=v: _on_toggle(o, bv),
                        bg=t["card"],
                        fg=t["text"],
                        activebackground=t["card"],
                        selectcolor=t["card"],
                        font=("Segoe UI", 9),
                        anchor="w",
                        cursor="hand2",
                    )
                    cb.pack(fill="x", padx=(8, 0), pady=1)

        popup.geometry("860x580")
        popup.minsize(700, 420)
        popup.grab_set()
        center_window_on_parent(popup, self)
        popup.focus_set()
        popup.bind("<Escape>", lambda _e: self._close_test_types_popup())

    # ------------------------------------------------------------------
    # Tags / Labels Checkboxes
    # ------------------------------------------------------------------

    def _visible_tags_list(self) -> list[str]:
        """Returns ordered unique list of confirmed tab tags (all_tags) + unconfirmed pending_tags."""
        tags = list(self.model.all_tags)
        for tg in self.pending_tags:
            if tg not in tags:
                tags.append(tg)
        return tags

    def _absorb_typed_tag_input(self) -> list[str]:
        """Parses text from the tag input field into pending_tags & selected_tags (NOT all_tags yet)."""
        raw = self.var_new_tag.get().strip()
        if not raw:
            return []
        added: list[str] = []
        for item in parse_csv_items(raw):
            if item not in self.model.all_tags and item not in self.pending_tags:
                self.pending_tags.append(item)
                added.append(item)
            if item not in self.selected_tags:
                self.selected_tags.append(item)
        self.var_new_tag.set("")
        return added

    def _commit_pending_tags(self) -> None:
        """Commits pending_tags & selected_tags into the tab's confirmed all_tags list."""
        for tg in list(self.pending_tags) + list(self.selected_tags):
            if tg and tg not in self.model.all_tags:
                self.model.all_tags.append(tg)
        self.pending_tags.clear()

    def add_new_tag(self) -> None:
        added = self._absorb_typed_tag_input()
        self._flash_tags.update(added)
        self.render_tag_checkboxes(preserve_scroll=True)
        if added:
            self.set_status(
                f"Добавлены теги: {', '.join(added)}. Сохраните кейс, чтобы закрепить их в справочнике вкладки."
            )
            self.after(480, self._clear_tag_flash)

    def _clear_tag_flash(self) -> None:
        self._flash_tags.clear()
        self.render_tag_checkboxes(preserve_scroll=True)

    def _on_tag_toggle(self, tag: str, var: tk.BooleanVar) -> None:
        if var.get():
            if tag not in self.selected_tags:
                self.selected_tags.append(tag)
        else:
            if tag in self.selected_tags:
                self.selected_tags.remove(tag)

    def render_tag_checkboxes(self, preserve_scroll: bool = False) -> None:
        saved_y = self.scroll_area.get_scroll_y_px() if preserve_scroll else 0.0
        t = TC_PALETTE
        for w in self.tags_checkbox_frame.winfo_children():
            w.destroy()
        self.tag_vars.clear()
        all_t = self._visible_tags_list()
        if not all_t:
            self._tags_empty_lbl = tk.Label(
                self.tags_checkbox_frame,
                text="Тегов пока нет — введите тег в поле выше и нажмите «+ Добавить тег»",
                bg=t["surface"],
                fg=t["text_muted"],
                font=("Segoe UI", 8, "italic"),
                justify="left",
                anchor="w",
                wraplength=max(180, getattr(self, "_editor_width", 560) - 84),
            )
            self._tags_empty_lbl.pack(fill="x", anchor="w")
            return
        cols = max(2, getattr(self, "_tag_cols", 4))
        for c in range(5):
            self.tags_checkbox_frame.columnconfigure(c, weight=(1 if c < cols else 0))
        for idx, tg in enumerate(all_t):
            r, c = divmod(idx, cols)
            bv = tk.BooleanVar(value=(tg in self.selected_tags))
            self.tag_vars[tg] = bv
            bg_c = "#fef3c7" if tg in self._flash_tags else t["surface"]
            tk.Checkbutton(
                self.tags_checkbox_frame,
                text=tg,
                variable=bv,
                command=lambda tag=tg, v=bv: self._on_tag_toggle(tag, v),
                bg=bg_c,
                fg=t["text"],
                activebackground=bg_c,
                selectcolor=t["surface"],
                font=("Segoe UI", 9),
                anchor="w",
                cursor="hand2",
            ).grid(row=r, column=c, sticky="w", padx=(0, 8), pady=2)
        if preserve_scroll:
            self.scroll_area.restore_scroll_y_px(saved_y)

    # ------------------------------------------------------------------
    # Dynamic Test Steps Cards
    # ------------------------------------------------------------------

    def toggle_step_data(self) -> None:
        self._sync_steps_from_widgets()
        self.show_step_data = not self.show_step_data
        self._sync_step_data_btn()
        self.render_steps(preserve_scroll=True)

    def _sync_step_data_btn(self) -> None:
        t = TC_PALETTE
        if hasattr(self, "btn_toggle_step_data"):
            if self.show_step_data:
                self.btn_toggle_step_data.configure(
                    text="✓ Тестовые данные", bg=t["accent_soft"], fg=t["accent_fg"]
                )
            else:
                self.btn_toggle_step_data.configure(
                    text="+ Тестовые данные", bg=CHROME["pill_bg"], fg=CHROME["text"]
                )

    def _sync_steps_from_widgets(self) -> None:
        synced: list[dict[str, str]] = []
        for idx, row in enumerate(self.step_rows):
            old_data = self.steps_data[idx].get("data", "") if idx < len(self.steps_data) else ""
            data_val = row["data"].get("1.0", "end-1c").strip() if row.get("data") is not None else old_data
            synced.append(
                {
                    "action": row["action"].get("1.0", "end-1c").strip(),
                    "data": data_val,
                    "expected": row["expected"].get("1.0", "end-1c").strip(),
                }
            )
        if synced:
            self.steps_data = synced

    def render_steps(self, preserve_scroll: bool = True) -> None:
        saved_y = self.scroll_area.get_scroll_y_px() if preserve_scroll else 0.0
        self.scroll_area._suspend_update = True
        t = TC_PALETTE
        try:
            for w in self.steps_container.winfo_children():
                w.destroy()
            self.step_rows.clear()
            if not self.steps_data:
                self.steps_data = [{"action": "", "data": "", "expected": ""}]
            self.var_step_count.set(str(len(self.steps_data)))
            pt = scaled_pt(9, self.zoom)

            for idx, st in enumerate(self.steps_data):
                box = tk.Frame(
                    self.steps_container,
                    bg=t["card"],
                    highlightbackground=t["border"],
                    highlightthickness=1,
                )
                box.pack(fill="x", pady=(0, 8))

                hdr = tk.Frame(box, bg=t["step_hdr_bg"], padx=10, pady=5)
                hdr.pack(fill="x")
                tk.Label(
                    hdr,
                    text=f"Шаг {idx + 1}",
                    bg=t["step_hdr_bg"],
                    fg=t["step_hdr_fg"],
                    font=("Segoe UI", 9, "bold"),
                ).pack(side="left")

                btns = tk.Frame(hdr, bg=t["step_hdr_bg"])
                btns.pack(side="right")
                make_pill_button(
                    btns, "+ ниже", lambda i=idx: self.insert_step_after(i), padx=7, pady=2
                ).pack(side="left", padx=(0, 4))
                make_pill_button(
                    btns, "↑", lambda i=idx: self.move_step(i, -1), padx=6, pady=2
                ).pack(side="left", padx=(0, 4))
                make_pill_button(
                    btns, "↓", lambda i=idx: self.move_step(i, 1), padx=6, pady=2
                ).pack(side="left", padx=(0, 4))
                make_pill_button(
                    btns,
                    "✕",
                    lambda i=idx: self.remove_step(i),
                    accent_bg=t["danger_bg"],
                    accent_fg=t["danger_fg"],
                    padx=6,
                    pady=2,
                ).pack(side="left")

                body = tk.Frame(box, bg=t["card"], padx=10, pady=8)
                body.pack(fill="x")
                t_act = AutoGrowText(body, min_height=3, font=("Segoe UI", pt), bg=t["input_bg"], fg=t["input_fg"], relief="solid", bd=1, padx=6, pady=4)
                t_exp = AutoGrowText(body, min_height=3, font=("Segoe UI", pt), bg=t["input_bg"], fg=t["input_fg"], relief="solid", bd=1, padx=6, pady=4)

                if self.show_step_data:
                    body.columnconfigure(0, weight=2)
                    body.columnconfigure(1, weight=1)
                    body.columnconfigure(2, weight=2)
                    tk.Label(body, text="Действие (Action)", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
                        row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 2)
                    )
                    tk.Label(body, text="Тестовые данные", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
                        row=0, column=1, sticky="w", padx=(0, 8), pady=(0, 2)
                    )
                    tk.Label(body, text="Ожидаемый результат", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
                        row=0, column=2, sticky="w", pady=(0, 2)
                    )
                    t_dat = AutoGrowText(body, min_height=3, font=("Segoe UI", pt), bg=t["input_bg"], fg=t["input_fg"], relief="solid", bd=1, padx=6, pady=4)
                    t_act.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
                    t_dat.grid(row=1, column=1, sticky="nsew", padx=(0, 8))
                    t_exp.grid(row=1, column=2, sticky="nsew")
                    t_dat.set_text(st.get("data", ""))
                else:
                    body.columnconfigure(0, weight=1)
                    body.columnconfigure(1, weight=1)
                    tk.Label(body, text="Действие (Action)", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
                        row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 2)
                    )
                    tk.Label(body, text="Ожидаемый результат", bg=t["card"], fg=t["text_sec"], font=("Segoe UI", 8)).grid(
                        row=0, column=1, sticky="w", pady=(0, 2)
                    )
                    t_dat = None
                    t_act.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
                    t_exp.grid(row=1, column=1, sticky="nsew")

                t_act.set_text(st.get("action", ""))
                t_exp.set_text(st.get("expected", ""))
                self.step_rows.append({"action": t_act, "data": t_dat, "expected": t_exp})
        finally:
            self.scroll_area._suspend_update = False
            if preserve_scroll:
                self.scroll_area.restore_scroll_y_px(saved_y)

    def apply_step_count(self) -> None:
        self._sync_steps_from_widgets()
        try:
            target = max(1, min(50, int(self.var_step_count.get().strip())))
        except Exception:
            target = len(self.steps_data)
        while len(self.steps_data) < target:
            self.steps_data.append({"action": "", "data": "", "expected": ""})
        if len(self.steps_data) > target:
            self.steps_data = self.steps_data[:target]
        self.render_steps(preserve_scroll=True)

    def add_step(self) -> None:
        self._sync_steps_from_widgets()
        self.steps_data.append({"action": "", "data": "", "expected": ""})
        self.render_steps(preserve_scroll=True)

    def insert_step_after(self, idx: int) -> None:
        self._sync_steps_from_widgets()
        self.steps_data.insert(idx + 1, {"action": "", "data": "", "expected": ""})
        self.render_steps(preserve_scroll=True)

    def move_step(self, idx: int, delta: int) -> None:
        self._sync_steps_from_widgets()
        new_idx = idx + delta
        if 0 <= new_idx < len(self.steps_data):
            self.steps_data[idx], self.steps_data[new_idx] = self.steps_data[new_idx], self.steps_data[idx]
            self.render_steps(preserve_scroll=True)

    def remove_step(self, idx: int) -> None:
        self._sync_steps_from_widgets()
        if len(self.steps_data) <= 1:
            self.steps_data = [{"action": "", "data": "", "expected": ""}]
        else:
            self.steps_data.pop(idx)
        self.render_steps(preserve_scroll=True)

    # ------------------------------------------------------------------
    # Stats Bar, Filters, Sorting & Case List
    # ------------------------------------------------------------------

    def render_stats_bar(self) -> None:
        stats = compute_run_stats(self.model.cases)
        self.stats_text_lbl.configure(
            text=f"Прогон: {stats['pass_rate']}%  •  ✓ {stats['passed']}   ✕ {stats['failed']}   ⊘ {stats['blocked']}  (ост. {stats['remaining']})"
        )
        c = self.stats_canvas
        c.delete("all")
        w = c.winfo_width()
        h = c.winfo_height()
        if w <= 2 or stats["total"] == 0:
            return
        t = TC_PALETTE
        x = 0.0
        for key, color in [
            ("passed", t["bar_passed"]),
            ("failed", t["bar_failed"]),
            ("blocked", t["bar_blocked"]),
            ("skipped", t["bar_skipped"]),
        ]:
            cnt = stats[key]
            if cnt > 0:
                seg_w = (cnt / stats["total"]) * w
                c.create_rectangle(x, 0, x + seg_w, h, fill=color, outline="")
                x += seg_w

    def _refresh_dynamic_filter_options(self) -> None:
        # Filter shows ONLY confirmed tab tags (all_tags), never unconfirmed pending_tags
        tags = ["Все теги"] + list(self.model.all_tags)
        self.cb_filter_tag.configure(values=tags)
        if self.filter_tag_var.get() not in tags:
            self.filter_tag_var.set("Все теги")

        # Update editable ID combobox dropdown with existing IDs from the suite
        existing_ids: list[str] = []
        for tc in self.model.cases:
            cid = str(tc.get("id", "")).strip()
            if cid and cid not in existing_ids:
                existing_ids.append(cid)
        if hasattr(self, "cb_id"):
            self.cb_id.configure(values=existing_ids)

        used_types: list[str] = []
        for tc in self.model.cases:
            for item in parse_csv_items(tc.get("test_type", "")):
                if item not in used_types:
                    used_types.append(item)
        type_vals = ["Все виды"] + (used_types if used_types else TEST_TYPE_OPTIONS)
        self.cb_filter_type.configure(values=type_vals)
        if self.filter_type_var.get() not in type_vals:
            self.filter_type_var.set("Все виды")

    def _quick_sort(self, option: str) -> None:
        self.sort_var.set(option)
        self.render_case_list()

    def _get_filtered_sorted_cases(self) -> list[dict[str, Any]]:
        q = self.search_var.get().strip().lower()
        p_f = self.filter_priority_var.get()
        s_f = self.filter_status_var.get()
        t_f = self.filter_tag_var.get()
        type_f = self.filter_type_var.get()

        out: list[dict[str, Any]] = []
        for tc in self.model.cases:
            if p_f != "Все приоритеты" and tc.get("priority", "") != p_f:
                continue
            if s_f != "Все статусы" and tc.get("status", "") != s_f:
                continue
            if t_f != "Все теги" and t_f not in parse_csv_items(tc.get("tags", "")):
                continue
            if type_f != "Все виды" and type_f not in parse_csv_items(tc.get("test_type", "")):
                continue
            if q:
                hay = " ".join(
                    str(tc.get(k, "")) for k in ("id", "title", "module", "project", "tags", "requirement")
                ).lower()
                if q not in hay:
                    continue
            out.append(tc)

        sort_by = self.sort_var.get()
        if sort_by == "ID (А → Я)":
            out.sort(key=lambda c: str(c.get("id", "")).lower())
        elif sort_by == "Приоритет (Critical → Low)":
            out.sort(key=lambda c: PRIORITY_ORDER.get(c.get("priority", ""), 99))
        elif sort_by == "Статус":
            out.sort(key=lambda c: str(c.get("status", "")).lower())
        elif sort_by == "Название (А → Я)":
            out.sort(key=lambda c: str(c.get("title", "")).lower())
        return out

    def render_case_list(self) -> None:
        self._refresh_dynamic_filter_options()
        self.suite_label.configure(text=f"{len(self.model.cases)} шт.")
        self.render_stats_bar()

        for item in self.tree.get_children():
            self.tree.delete(item)

        for tc in self._get_filtered_sorted_cases():
            uid = tc["uid"]
            st = tc.get("status", "")
            tag = ()
            if st == "Passed":
                tag = ("st_passed",)
            elif st == "Failed":
                tag = ("st_failed",)
            elif st == "Blocked":
                tag = ("st_blocked",)
            elif st == "Skipped":
                tag = ("st_skipped",)
            self.tree.insert(
                "",
                "end",
                iid=uid,
                values=(tc.get("id", ""), tc.get("priority", ""), st, tc.get("title", "")),
                tags=tag,
            )

        if self.selected_uid and self.tree.exists(self.selected_uid):
            self._syncing_tree = True
            try:
                if self.tree.selection() != (self.selected_uid,):
                    self.tree.selection_set(self.selected_uid)
            finally:
                self._syncing_tree = False

    def _on_tree_select(self, _event: tk.Event | None = None) -> None:
        if self._syncing_tree:
            return
        sel = self.tree.selection()
        if sel and sel[0] != self.selected_uid:
            self.select_case(sel[0])

    def _show_tree_context_menu(self, event: tk.Event) -> None:
        row_id = self.tree.identify_row(event.y)
        if row_id:
            self._syncing_tree = True
            try:
                self.tree.selection_set(row_id)
            finally:
                self._syncing_tree = False
            self.select_case(row_id)
        try:
            self.tree_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.tree_menu.grab_release()

    def quick_set_selected_status(self, new_status: str) -> None:
        sel = self.tree.selection()
        uid = sel[0] if sel else self.selected_uid
        if not uid:
            return
        tc = next((c for c in self.model.cases if c.get("uid") == uid), None)
        if not tc:
            return
        self._push_undo()
        tc["status"] = new_status
        tc["updated_at"] = now_formatted()
        if self.selected_uid == uid:
            self.var_status.set(new_status)
            self._set_updated_text(f"Обновлён: {tc['updated_at']}")
        self.render_case_list()
        self.set_status(f"Статус кейса {tc.get('id', '')} → {new_status}")

    # ------------------------------------------------------------------
    # Form Fill / Read / CRUD
    # ------------------------------------------------------------------

    def _next_tc_id(self) -> str:
        max_num = 0
        for tc in self.model.cases:
            raw = str(tc.get("id", ""))
            digits = "".join(ch for ch in raw if ch.isdigit())
            if digits:
                max_num = max(max_num, int(digits))
        return f"TC-{max_num + 1:03d}"

    def fill_form(self, tc: dict[str, Any]) -> None:
        self._loading_form = True
        try:
            self.var_id.set(tc.get("id", ""))
            self.var_title.set(tc.get("title", ""))
            self.var_project.set(tc.get("project", ""))
            self.var_module.set(tc.get("module", ""))
            self.var_requirement.set(tc.get("requirement", ""))
            self.var_priority.set(tc.get("priority", ""))
            self.var_severity.set(tc.get("severity", ""))
            self.var_status.set(tc.get("status", ""))
            self.var_environment.set(tc.get("environment", ""))
            self.var_automation.set(tc.get("automation", ""))
            self.var_author.set(tc.get("author", ""))
            self.var_assignee.set(tc.get("assignee", ""))

            self.selected_test_types = parse_csv_items(tc.get("test_type", ""))
            self._update_test_types_button_text()

            self.selected_tags = parse_csv_items(tc.get("tags", ""))
            self.render_tag_checkboxes()

            self.txt_preconditions.set_text(tc.get("preconditions", ""))
            self.txt_testdata.set_text(tc.get("test_data", ""))

            steps = tc.get("steps") or [{"action": "", "data": "", "expected": ""}]
            self.steps_data = copy.deepcopy(steps)
            self.show_step_data = any(str(s.get("data", "")).strip() for s in self.steps_data)
            self._sync_step_data_btn()
            self.render_steps(preserve_scroll=False)

            exp_val = tc.get("expected_result", "")
            act_val = tc.get("actual_result", "")
            post_val = tc.get("postconditions", "")
            com_val = tc.get("comments", "")
            self.txt_expected.set_text(exp_val)
            self.txt_actual.set_text(act_val)
            self.txt_postconditions.set_text(post_val)
            self.txt_comments.set_text(com_val)

            self.show_expected = bool(tc.get("show_expected", bool(exp_val.strip())))
            self.show_actual = bool(tc.get("show_actual", bool(act_val.strip())))
            self.show_postconditions = bool(tc.get("show_postconditions", bool(post_val.strip())))
            self.show_comments = bool(tc.get("show_comments", bool(com_val.strip())))
            self._update_section5_layout(preserve_scroll=False)

            cid = tc.get("id", "")
            self._set_mode_text(
                f"Редактирование: {cid}" if cid else "Новый тест-кейс",
                f"Кейс: {cid}" if cid else "Новый тест-кейс",
            )
            upd = tc.get("updated_at", "")
            self._set_updated_text(f"Обновлён: {upd}" if upd else "")
        finally:
            self._loading_form = False

    def read_form(self) -> dict[str, Any]:
        self._absorb_typed_tag_input()
        self._sync_steps_from_widgets()
        return {
            "uid": self.selected_uid or f"tc_{len(self.model.cases) + 1}_{abs(hash(now_formatted())) % 100000}",
            "id": self.var_id.get().strip(),
            "title": self.var_title.get().strip(),
            "project": self.var_project.get().strip(),
            "module": self.var_module.get().strip(),
            "requirement": self.var_requirement.get().strip(),
            "priority": self.var_priority.get().strip(),
            "severity": self.var_severity.get().strip(),
            "test_type": ", ".join(self.selected_test_types),
            "status": self.var_status.get().strip(),
            "environment": self.var_environment.get().strip(),
            "automation": self.var_automation.get().strip(),
            "author": self.var_author.get().strip(),
            "assignee": self.var_assignee.get().strip(),
            "tags": ", ".join(self.selected_tags),
            "preconditions": self.txt_preconditions.get("1.0", "end-1c").strip(),
            "test_data": self.txt_testdata.get("1.0", "end-1c").strip(),
            "steps": copy.deepcopy(self.steps_data),
            "expected_result": self.txt_expected.get("1.0", "end-1c").strip(),
            "actual_result": self.txt_actual.get("1.0", "end-1c").strip(),
            "postconditions": self.txt_postconditions.get("1.0", "end-1c").strip(),
            "comments": self.txt_comments.get("1.0", "end-1c").strip(),
            "show_expected": self.show_expected,
            "show_actual": self.show_actual,
            "show_postconditions": self.show_postconditions,
            "show_comments": self.show_comments,
            "updated_at": now_formatted(),
        }

    def select_case(self, uid: str) -> None:
        tc = next((c for c in self.model.cases if c.get("uid") == uid), None)
        if not tc:
            return
        self.pending_tags.clear()
        self.var_new_tag.set("")
        self.selected_uid = uid
        self.model.active_uid = uid
        self.fill_form(tc)
        if self.tree.exists(uid):
            self._syncing_tree = True
            try:
                if self.tree.selection() != (uid,):
                    self.tree.selection_set(uid)
            finally:
                self._syncing_tree = False

    def start_new_case(self, silent: bool = False) -> None:
        self.pending_tags.clear()
        self.var_new_tag.set("")
        self.selected_uid = None
        self.model.active_uid = None
        if self.tree.selection():
            self._syncing_tree = True
            try:
                self.tree.selection_remove(self.tree.selection())
            finally:
                self._syncing_tree = False
        blank = {
            "uid": "",
            "id": self._next_tc_id(),
            "title": "",
            "project": "",
            "module": "",
            "requirement": "",
            "priority": "",
            "severity": "",
            "test_type": "",
            "status": "Черновик",
            "environment": "",
            "automation": "Ручной",
            "author": "",
            "assignee": "",
            "tags": "",
            "preconditions": "",
            "test_data": "",
            "steps": [{"action": "", "data": "", "expected": ""}],
            "expected_result": "",
            "actual_result": "",
            "postconditions": "",
            "comments": "",
            "show_expected": False,
            "show_actual": False,
            "show_postconditions": False,
            "show_comments": False,
            "updated_at": "",
        }
        self.fill_form(blank)
        self._set_mode_text("Новый тест-кейс")
        if not silent:
            self.set_status("Создание нового тест-кейса")

    def save_current_case(self, silent: bool = False) -> bool:
        data = self.read_form()
        if not data["id"] or not data["title"]:
            if not silent:
                messagebox.showwarning(
                    "Обязательные поля",
                    "Заполните поля «ID тест-кейса *» и «Название (Title / Summary) *».",
                    parent=self,
                )
            return False

        self._push_undo()
        existing = next((i for i, c in enumerate(self.model.cases) if c.get("uid") == self.selected_uid), None)
        if existing is not None:
            data["uid"] = self.selected_uid
            self.model.cases[existing] = data
        else:
            self.selected_uid = data["uid"]
            self.model.cases.append(data)

        self._commit_pending_tags()
        self.model.active_uid = self.selected_uid
        self.model.collect_all_tags()
        self.render_tag_checkboxes(preserve_scroll=True)
        self.render_case_list()
        self._set_mode_text(f"Редактирование: {data['id']}", f"Кейс: {data['id']}")
        self._set_updated_text(f"Обновлён: {data['updated_at']}")
        if not silent:
            self.set_status(f"Тест-кейс {data['id']} сохранён в наборе")
        return True

    def duplicate_current_case(self) -> None:
        data = self.read_form()
        if not data["title"]:
            messagebox.showinfo("Дублировать", "Сначала выберите или заполните тест-кейс.", parent=self)
            return
        self._push_undo()
        dup = copy.deepcopy(data)
        dup["uid"] = f"tc_{len(self.model.cases) + 1}_{abs(hash(now_formatted() + dup['id'])) % 100000}"
        dup["id"] = self._next_tc_id()
        dup["title"] = f"{dup['title']} (копия)"
        dup["updated_at"] = now_formatted()
        self.model.cases.append(dup)
        self.selected_uid = dup["uid"]
        self.model.active_uid = dup["uid"]
        self.render_case_list()
        self.select_case(dup["uid"])
        self.set_status(f"Создана копия: {dup['id']}")

    def reset_form(self) -> None:
        if self.selected_uid:
            self.select_case(self.selected_uid)
            self.set_status("Изменения формы сброшены")
        else:
            self.start_new_case()

    def delete_selected_case(self) -> None:
        sel = self.tree.selection()
        uid = sel[0] if sel else self.selected_uid
        if not uid:
            return
        tc = next((c for c in self.model.cases if c.get("uid") == uid), None)
        if not tc:
            return
        if not messagebox.askyesno(
            "Удалить тест-кейс",
            f"Удалить тест-кейс «{tc.get('id', '')} — {tc.get('title', '')}»?",
            parent=self,
        ):
            return
        self._push_undo()
        self.model.cases = [c for c in self.model.cases if c.get("uid") != uid]
        self.selected_uid = self.model.cases[0]["uid"] if self.model.cases else None
        self.model.active_uid = self.selected_uid
        self.render_case_list()
        if self.selected_uid:
            self.select_case(self.selected_uid)
        else:
            self.start_new_case(silent=True)
        self.set_status("Тест-кейс удалён")

    # ------------------------------------------------------------------
    # Templates (Built-in + Persistent Custom Templates)
    # ------------------------------------------------------------------

    def _get_custom_templates(self) -> list[dict[str, Any]]:
        raw = get_user_setting(self.CUSTOM_TEMPLATES_KEY, [])
        return raw if isinstance(raw, list) else []

    def _show_templates_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        for tpl in DEFAULT_TEMPLATES:
            m.add_command(
                label=f"📄 {tpl['name']}",
                command=lambda t_data=tpl: self.apply_template(t_data),
            )
        custom = self._get_custom_templates()
        if custom:
            m.add_separator()
            for idx, tpl in enumerate(custom):
                m.add_command(
                    label=f"★ {tpl.get('name', f'Шаблон {idx + 1}')}",
                    command=lambda t_data=tpl: self.apply_template(t_data),
                )
        m.add_separator()
        m.add_command(label="＋ Сохранить текущий кейс как шаблон...", command=self.save_current_as_template)
        if custom:
            del_menu = tk.Menu(m, tearoff=0)
            for idx, tpl in enumerate(custom):
                del_menu.add_command(
                    label=tpl.get("name", f"Шаблон {idx + 1}"),
                    command=lambda i=idx: self.delete_template(i),
                )
            m.add_cascade(label="Удалить пользовательский шаблон", menu=del_menu)
        x = self.btn_templates.winfo_rootx()
        y = self.btn_templates.winfo_rooty() + self.btn_templates.winfo_height()
        m.tk_popup(x, y)

    def apply_template(self, tpl: dict[str, Any]) -> None:
        self.selected_uid = None
        self.model.active_uid = None
        self.pending_tags.clear()
        self.var_new_tag.set("")
        filled = copy.deepcopy(tpl.get("data", {}))
        filled["uid"] = ""
        filled["id"] = self._next_tc_id()
        filled["updated_at"] = ""
        for tg in parse_csv_items(filled.get("tags", "")):
            if tg not in self.model.all_tags and tg not in self.pending_tags:
                self.pending_tags.append(tg)
        self.fill_form(filled)
        tpl_name = tpl.get("name", "")
        self._set_mode_text(f"Шаблон: {tpl_name}", tpl_name or "Шаблон")
        self.set_status(f"Применён шаблон «{tpl.get('name', '')}»")

    def save_current_as_template(self) -> None:
        name = simpledialog.askstring("Новый шаблон", "Название шаблона:", parent=self)
        if not name or not name.strip():
            return
        data = self.read_form()
        data.pop("uid", None)
        data.pop("updated_at", None)
        custom = self._get_custom_templates()
        custom.append({"name": name.strip(), "data": data})
        set_user_setting(self.CUSTOM_TEMPLATES_KEY, custom)
        self.set_status(f"Шаблон «{name.strip()}» сохранён")

    def delete_template(self, idx: int) -> None:
        custom = self._get_custom_templates()
        if 0 <= idx < len(custom):
            removed = custom.pop(idx)
            set_user_setting(self.CUSTOM_TEMPLATES_KEY, custom)
            self.set_status(f"Шаблон «{removed.get('name', '')}» удалён")

    # ------------------------------------------------------------------
    # Single-Case Excel Export
    # ------------------------------------------------------------------

    def export_current_excel(self) -> None:
        tc = self.read_form()
        if not tc["id"] and not tc["title"]:
            messagebox.showinfo("Экспорт", "Нет данных кейса для экспорта.", parent=self)
            return
        path = filedialog.asksaveasfilename(
            title="Экспорт тест-кейса в Excel",
            initialfile=f"{tc['id'] or 'testcase'}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            export_cases_to_xlsx([tc], path, all_tags=self.model.all_tags)
            self.set_status(f"Экспортировано: {path}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc), parent=self)
