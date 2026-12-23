"""Responsive Chrome-style New Tab Picker for QAFrame (always pixel-centered)."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Callable

from ui.theme import CHROME, make_pill_button


class NewTabView(tk.Frame):
    """Responsive start page shown when clicking '+' in the Chrome tab bar.
    Always stays strictly centered horizontally at any window width, reflowing
    cards between 3 columns (>=900px), 2 columns (>=610px), and 1 column (<610px).
    """

    def __init__(
        self,
        parent: tk.Misc,
        on_create: Callable[[str], None],
        on_import_excel: Callable[[], None],
        on_open_json: Callable[[], None],
    ) -> None:
        super().__init__(parent, bg=CHROME["bg"])
        self._on_create = on_create
        self._current_cols = 0
        self._cards: list[tk.Frame] = []

        self.canvas = tk.Canvas(self, bg=CHROME["bg"], highlightthickness=0)
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        # Full-width wrapper anchored at (0, 0) so scrollregion never shifts horizontally
        self.outer = tk.Frame(self.canvas, bg=CHROME["bg"])
        self._win_id = self.canvas.create_window((0, 0), window=self.outer, anchor="nw")

        self.container = tk.Frame(self.outer, bg=CHROME["bg"], padx=20, pady=34)
        self.container.pack(anchor="center")

        self.outer.bind("<Configure>", self._sync_scrollregion)
        self.canvas.bind("<Configure>", self._on_resize)

        tk.Label(
            self.container,
            text="QAFrame",
            bg=CHROME["bg"],
            fg=CHROME["text"],
            font=("Segoe UI", 24, "bold"),
        ).pack(pady=(6, 4))

        self.subtitle_lbl = tk.Label(
            self.container,
            text="Выберите рабочую область для новой вкладки или откройте готовый файл",
            bg=CHROME["bg"],
            fg=CHROME["text_secondary"],
            font=("Segoe UI", 10),
            justify="center",
        )
        self.subtitle_lbl.pack(pady=(0, 22))

        self.cards_grid = tk.Frame(self.container, bg=CHROME["bg"])
        self.cards_grid.pack(anchor="center")

        cards_data = [
            (
                "decision_table",
                "⊞",
                "Таблица принятия решений",
                "Условия (Да/Нет и расширенные), правила, результаты, автогенерация 2ⁿ, свёртка с «-», поиск противоречий и тест-кейсы.",
                CHROME["blue"],
                CHROME["blue_soft"],
            ),
            (
                "ep_bva",
                "◫",
                "Классы эквивалентности\n+ Граничные значения",
                "Таблица КЭ и ГЗ (название класса, границы, значения внутри и на границах), авторасчёт 2- и 3-точечных границ, генератор диапазона.",
                CHROME["green"],
                CHROME["green_soft"],
            ),
            (
                "pairwise",
                "⋈",
                "Попарное тестирование\n(Pairwise / All-Pairs)",
                "Прямой ввод параметров в таблице (как в pairwise.teremok), условия, генерация пар и полный перебор комбинаций.",
                CHROME["purple"],
                CHROME["purple_soft"],
            ),
            (
                "test_cases",
                "📝",
                "Написание тест-кейсов\n(Test Case Studio)",
                "Наборы тест-кейсов, 38 видов тестирования, теги, шаги воспроизведения, фильтры, прогресс прогона и Excel (.xlsx).",
                CHROME["indigo"],
                CHROME["indigo_soft"],
            ),
        ]

        for key, icon, title, desc, color, soft_bg in cards_data:
            card = tk.Frame(
                self.cards_grid,
                bg=CHROME["surface"],
                width=266,
                height=248,
                highlightthickness=1,
                highlightbackground=CHROME["border"],
                cursor="hand2",
            )
            card.pack_propagate(False)

            top_bar = tk.Frame(card, bg=color, height=5)
            top_bar.pack(fill="x")

            body = tk.Frame(card, bg=CHROME["surface"], padx=18, pady=16)
            body.pack(fill="both", expand=True)

            badge = tk.Label(
                body,
                text=icon,
                bg=soft_bg,
                fg=color,
                font=("Segoe UI", 18, "bold"),
                width=3,
                pady=4,
            )
            badge.pack(anchor="w", pady=(0, 12))

            t_lbl = tk.Label(
                body,
                text=title,
                bg=CHROME["surface"],
                fg=CHROME["text"],
                font=("Segoe UI", 11, "bold"),
                justify="left",
                anchor="w",
            )
            t_lbl.pack(fill="x", pady=(0, 8))

            d_lbl = tk.Label(
                body,
                text=desc,
                bg=CHROME["surface"],
                fg=CHROME["text_secondary"],
                font=("Segoe UI", 9),
                justify="left",
                anchor="w",
                wraplength=226,
            )
            d_lbl.pack(fill="x")

            def _bind_card(widget: tk.Misc, k: str = key, c_frame: tk.Frame = card, col: str = color) -> None:
                widget.bind("<Button-1>", lambda _e: self._on_create(k))
                widget.bind("<Enter>", lambda _e: c_frame.configure(highlightbackground=col, highlightthickness=2))
                widget.bind("<Leave>", lambda _e: c_frame.configure(highlightbackground=CHROME["border"], highlightthickness=1))

            for w in (card, top_bar, body, badge, t_lbl, d_lbl):
                _bind_card(w)

            self._cards.append(card)

        self.open_row = tk.Frame(self.container, bg=CHROME["bg"])
        self.open_row.pack(pady=(24, 12), anchor="center")

        self.btn_xlsx = make_pill_button(
            self.open_row,
            "📂 Загрузить из Excel (.xlsx)",
            on_import_excel,
            accent_bg=CHROME["surface"],
            padx=16,
            pady=8,
        )
        self.btn_json = make_pill_button(
            self.open_row,
            "📄 Открыть проект JSON",
            on_open_json,
            accent_bg=CHROME["surface"],
            padx=16,
            pady=8,
        )

        self._reflow(960)

    def _sync_scrollregion(self, _event: tk.Event | None = None) -> None:
        w = max(self.canvas.winfo_width(), self.outer.winfo_reqwidth())
        h = max(self.canvas.winfo_height(), self.outer.winfo_reqheight())
        self.canvas.configure(scrollregion=(0, 0, w, h))

    def _on_resize(self, event: tk.Event) -> None:
        w = int(getattr(event, "width", 0))
        if w <= 40:
            return
        self.canvas.itemconfigure(self._win_id, width=w)
        self.subtitle_lbl.configure(wraplength=max(240, w - 60))
        self._reflow(w)
        self._sync_scrollregion()

    def _reflow(self, width: int) -> None:
        if width >= 1160:
            cols = 4
        elif width >= 610:
            cols = 2
        else:
            cols = 1

        if cols == self._current_cols:
            return
        self._current_cols = cols

        for c in self._cards:
            c.grid_forget()

        for idx, card in enumerate(self._cards):
            r, col = divmod(idx, cols)
            card.grid(row=r, column=col, padx=10, pady=10, sticky="n")

        self.btn_xlsx.pack_forget()
        self.btn_json.pack_forget()
        if cols == 1:
            self.btn_xlsx.pack(fill="x", pady=4)
            self.btn_json.pack(fill="x", pady=4)
        else:
            self.btn_xlsx.pack(side="left", padx=8)
            self.btn_json.pack(side="left", padx=8)
