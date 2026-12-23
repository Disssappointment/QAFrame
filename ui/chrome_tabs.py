"""
Chrome-style interactive Tab Bar with:
- Sleek active/inactive tab styling & technique color badges
- '+' button to open New Tab Picker
- Close ('×') button and Detach ('↗') button on tabs
- Drag-out tear-off (pull a tab downward > 45px to detach into its own window, just like Chrome!)
- Horizontal drag reordering & right-click context menu
"""

from __future__ import annotations

import tkinter as tk
from typing import Callable

from ui.theme import CHROME, TECHNIQUE_META


class ChromeTabBar(tk.Frame):
    """Browser-style top tab strip."""

    def __init__(
        self,
        parent: tk.Misc,
        on_select: Callable[[str], None],
        on_close: Callable[[str], None],
        on_new_tab: Callable[[], None],
        on_detach: Callable[[str, int, int], None],
        on_rename: Callable[[str], None],
        on_duplicate: Callable[[str], None],
        on_move: Callable[[str, int], None],
    ) -> None:
        super().__init__(parent, bg=CHROME["tab_strip"], height=40)
        self.pack_propagate(False)

        self.on_select = on_select
        self.on_close = on_close
        self.on_new_tab = on_new_tab
        self.on_detach = on_detach
        self.on_rename = on_rename
        self.on_duplicate = on_duplicate
        self.on_move = on_move

        self._drag_tab_id: str | None = None
        self._drag_start_x = 0
        self._drag_start_y = 0
        self._drag_detached = False

        self.tabs_container = tk.Frame(self, bg=CHROME["tab_strip"])
        self.tabs_container.pack(side="left", fill="y", padx=(8, 0), pady=(6, 0))

        self.plus_btn = tk.Button(
            self,
            text="＋",
            command=self.on_new_tab,
            bg=CHROME["tab_strip"],
            fg=CHROME["text"],
            activebackground=CHROME["tab_hover"],
            relief="flat",
            bd=0,
            font=("Segoe UI", 12, "bold"),
            width=3,
            cursor="hand2",
        )
        self.plus_btn.pack(side="left", padx=4, pady=(6, 4))
        self.plus_btn.bind("<Enter>", lambda _e: self.plus_btn.configure(bg=CHROME["tab_hover"]))
        self.plus_btn.bind("<Leave>", lambda _e: self.plus_btn.configure(bg=CHROME["tab_strip"]))

    def render(self, tabs: list[tuple[str, str, str]], active_id: str | None) -> None:
        """
        tabs: list of (tab_id, title, tab_type)
        """
        for child in self.tabs_container.winfo_children():
            child.destroy()

        for tab_id, title, tab_type in tabs:
            is_active = tab_id == active_id
            meta = TECHNIQUE_META.get(tab_type, TECHNIQUE_META["new_tab"])
            bg = CHROME["tab_active"] if is_active else CHROME["tab_inactive"]

            outer = tk.Frame(
                self.tabs_container,
                bg=meta["color"] if is_active else CHROME["tab_strip"],
                padx=0,
                pady=0,
            )
            outer.pack(side="left", fill="y", padx=(0, 2))

            # Top colored accent bar on active tab (2px)
            inner = tk.Frame(outer, bg=bg, padx=10, pady=4)
            inner.pack(fill="both", expand=True, pady=(2 if is_active else 0, 0))

            # Technique icon
            icon_lbl = tk.Label(
                inner,
                text=meta["icon"],
                bg=bg,
                fg=meta["color"],
                font=("Segoe UI", 10, "bold"),
                cursor="hand2",
            )
            icon_lbl.pack(side="left", padx=(0, 6))

            short_title = title if len(title) <= 22 else title[:20] + "…"
            title_lbl = tk.Label(
                inner,
                text=short_title,
                bg=bg,
                fg=CHROME["text"] if is_active else CHROME["text_secondary"],
                font=("Segoe UI", 9, "bold" if is_active else "normal"),
                cursor="hand2",
            )
            title_lbl.pack(side="left", padx=(0, 8))

            # Detach button (for non-new-tab tabs)
            if tab_type != "new_tab":
                det_btn = tk.Label(
                    inner,
                    text="↗",
                    bg=bg,
                    fg=CHROME["text_muted"],
                    font=("Segoe UI", 9),
                    padx=2,
                    cursor="hand2",
                )
                det_btn.pack(side="left")
                det_btn.bind("<Enter>", lambda _e, w=det_btn: w.configure(fg=CHROME["blue"]))
                det_btn.bind("<Leave>", lambda _e, w=det_btn: w.configure(fg=CHROME["text_muted"]))
                det_btn.bind(
                    "<Button-1>",
                    lambda e, tid=tab_id: self.on_detach(tid, e.x_root, e.y_root),
                )

            # Close button
            close_btn = tk.Label(
                inner,
                text="×",
                bg=bg,
                fg=CHROME["text_muted"],
                font=("Segoe UI", 11),
                padx=3,
                cursor="hand2",
            )
            close_btn.pack(side="left", padx=(2, 0))
            close_btn.bind("<Enter>", lambda _e, w=close_btn: w.configure(fg=CHROME["red"]))
            close_btn.bind("<Leave>", lambda _e, w=close_btn: w.configure(fg=CHROME["text_muted"]))
            close_btn.bind("<Button-1>", lambda _e, tid=tab_id: self.on_close(tid))

            # Hover effect on inactive tabs
            if not is_active:
                hover_widgets = [inner, icon_lbl, title_lbl, close_btn]

                def _enter(_e: tk.Event, ws=hover_widgets) -> None:
                    for w in ws:
                        if w.winfo_exists():
                            w.configure(bg=CHROME["tab_hover"])

                def _leave(_e: tk.Event, ws=hover_widgets) -> None:
                    for w in ws:
                        if w.winfo_exists():
                            w.configure(bg=CHROME["tab_inactive"])

                for w in (inner, icon_lbl, title_lbl):
                    w.bind("<Enter>", _enter)
                    w.bind("<Leave>", _leave)

            # Click, double-click, right-click, and Chrome drag-out tear-off
            for w in (inner, icon_lbl, title_lbl):
                w.bind("<ButtonPress-1>", lambda e, tid=tab_id: self._on_press(e, tid))
                w.bind("<B1-Motion>", lambda e, tid=tab_id, tt=tab_type: self._on_drag(e, tid, tt))
                w.bind("<ButtonRelease-1>", lambda e, tid=tab_id: self._on_release(e, tid))
                w.bind("<Double-Button-1>", lambda _e, tid=tab_id: self.on_rename(tid))
                w.bind("<Button-3>", lambda e, tid=tab_id, tt=tab_type: self._context_menu(e, tid, tt))

            # Subtle divider after inactive tab
            if not is_active:
                tk.Frame(self.tabs_container, bg=CHROME["tab_divider"], width=1).pack(
                    side="left", fill="y", pady=8
                )

    def _on_press(self, event: tk.Event, tab_id: str) -> None:
        self._drag_tab_id = tab_id
        self._drag_start_x = event.x_root
        self._drag_start_y = event.y_root
        self._drag_detached = False
        self.on_select(tab_id)

    def _on_drag(self, event: tk.Event, tab_id: str, tab_type: str) -> None:
        if self._drag_tab_id != tab_id or self._drag_detached:
            return
        dy = abs(event.y_root - self._drag_start_y)
        dx = event.x_root - self._drag_start_x
        # Tear off tab when dragged vertically outside the Chrome tab strip
        if dy > 48 and tab_type != "new_tab":
            self._drag_detached = True
            self._drag_tab_id = None
            self.on_detach(tab_id, event.x_root, event.y_root)
            return
        # Horizontal reorder when dragged left/right > 70px
        if dx > 75:
            self._drag_start_x = event.x_root
            self.on_move(tab_id, 1)
        elif dx < -75:
            self._drag_start_x = event.x_root
            self.on_move(tab_id, -1)

    def _on_release(self, _event: tk.Event, _tab_id: str) -> None:
        self._drag_tab_id = None
        self._drag_detached = False

    def _context_menu(self, event: tk.Event, tab_id: str, tab_type: str) -> None:
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Переименовать вкладку", command=lambda: self.on_rename(tab_id))
        if tab_type != "new_tab":
            menu.add_command(
                label="Отсоединить в отдельное окно ↗",
                command=lambda: self.on_detach(tab_id, event.x_root, event.y_root),
            )
            menu.add_command(label="Дублировать вкладку", command=lambda: self.on_duplicate(tab_id))
        menu.add_separator()
        menu.add_command(label="Переместить влево ←", command=lambda: self.on_move(tab_id, -1))
        menu.add_command(label="Переместить вправо →", command=lambda: self.on_move(tab_id, 1))
        menu.add_separator()
        menu.add_command(label="Закрыть вкладку", command=lambda: self.on_close(tab_id))
        menu.tk_popup(event.x_root, event.y_root)
