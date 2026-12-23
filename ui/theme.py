"""Chrome-inspired modern design tokens, centering, zoom, responsive FlexWrapBar, and reusable helpers for QAFrame."""

from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from typing import Callable

CHROME = {
    # Chrome frame & tabs
    "tab_strip": "#dee1e6",
    "tab_inactive": "#dee1e6",
    "tab_hover": "#e8eaed",
    "tab_active": "#ffffff",
    "tab_divider": "#bdc1c6",
    # Surfaces
    "bg": "#f8f9fa",
    "surface": "#ffffff",
    "toolbar": "#ffffff",
    "pill_bg": "#f1f3f4",
    "pill_hover": "#e8eaed",
    "subtle_add_bg": "#fafbfc",
    "subtle_add_hover": "#eef1f4",
    "subtle_add_fg": "#9aa0a6",
    "border": "#dadce0",
    "border_light": "#e8eaed",
    "border_strong": "#cbd5e1",
    # Typography
    "text": "#202124",
    "text_secondary": "#5f6368",
    "text_muted": "#80868b",
    # Brand & technique accents
    "blue": "#1a73e8",
    "blue_hover": "#1557b0",
    "blue_soft": "#e8f0fe",
    "green": "#188038",
    "green_soft": "#e6f4ea",
    "purple": "#9334e6",
    "purple_soft": "#f3e8fd",
    "indigo": "#4f46e5",
    "indigo_soft": "#eef2ff",
    "red": "#d93025",
    "red_soft": "#fce8e6",
    "amber": "#e37400",
    "amber_soft": "#fef7e0",
    # Table headers & cells
    "table_hdr_bg": "#202124",
    "table_hdr_fg": "#ffffff",
    "section_bg": "#f1f3f4",
    "section_fg": "#3c4043",
    "na_bg": "#e8eaed",
    "na_fg": "#80868b",
}

TECHNIQUE_META = {
    "decision_table": {"icon": "⊞", "color": CHROME["blue"], "label": "Таблица решений"},
    "ep_bva": {"icon": "◫", "color": CHROME["green"], "label": "КЭ + Границы"},
    "pairwise": {"icon": "⋈", "color": CHROME["purple"], "label": "Pairwise"},
    "test_cases": {"icon": "📝", "color": CHROME["indigo"], "label": "Тест-кейсы"},
    "new_tab": {"icon": "✦", "color": CHROME["text_secondary"], "label": "Новая вкладка"},
}


def resource_path(relative_path: str) -> Path:
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return Path(base) / relative_path
    return Path(__file__).resolve().parent.parent / relative_path


def scaled_pt(base_size: int, zoom: float = 1.0, min_size: int = 7) -> int:
    return max(min_size, int(round(base_size * zoom)))


def scaled_px(base_px: int, zoom: float = 1.0, min_px: int = 2) -> int:
    return max(min_px, int(round(base_px * zoom)))


def center_window_on_parent(win: tk.Toplevel, parent: tk.Misc) -> None:
    """Centers a modal Toplevel strictly over the main application window."""
    win.update_idletasks()
    top = parent.winfo_toplevel()
    top.update_idletasks()
    w = win.winfo_width()
    h = win.winfo_height()
    if w <= 1:
        w = win.winfo_reqwidth()
    if h <= 1:
        h = win.winfo_reqheight()
    px = top.winfo_rootx() + (top.winfo_width() - w) // 2
    py = top.winfo_rooty() + (top.winfo_height() - h) // 2
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    px = max(10, min(px, sw - w - 10))
    py = max(10, min(py, sh - h - 40))
    win.geometry(f"+{px}+{py}")


def make_pill_button(
    parent: tk.Misc,
    text: str,
    command: Callable[[], None],
    primary: bool = False,
    accent_bg: str | None = None,
    accent_fg: str | None = None,
    padx: int = 11,
    pady: int = 5,
) -> tk.Button:
    bg = CHROME["blue"] if primary else (accent_bg or CHROME["pill_bg"])
    fg = "#ffffff" if primary else (accent_fg or CHROME["text"])
    hover = CHROME["blue_hover"] if primary else CHROME["pill_hover"]

    btn = tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=hover,
        activeforeground=fg,
        relief="flat",
        bd=0,
        padx=padx,
        pady=pady,
        font=("Segoe UI", 9, "bold" if primary else "normal"),
        cursor="hand2",
    )
    btn.bind("<Enter>", lambda _e: btn.configure(bg=hover))
    btn.bind("<Leave>", lambda _e: btn.configure(bg=bg))
    return btn


def make_subtle_add_bar(
    parent: tk.Misc,
    text: str,
    command: Callable[[], None],
    zoom: float = 1.0,
) -> tk.Button:
    """Subtle, low-contrast '+' row bar placed underneath tables."""
    btn = tk.Button(
        parent,
        text=text,
        command=command,
        bg=CHROME["subtle_add_bg"],
        fg=CHROME["subtle_add_fg"],
        activebackground=CHROME["subtle_add_hover"],
        activeforeground=CHROME["text_secondary"],
        relief="flat",
        bd=0,
        font=("Segoe UI", scaled_pt(9, zoom)),
        anchor="w",
        padx=14,
        pady=scaled_px(6, zoom),
        cursor="hand2",
        highlightthickness=1,
        highlightbackground=CHROME["border_light"],
    )
    btn.bind("<Enter>", lambda _e: btn.configure(bg=CHROME["subtle_add_hover"], fg=CHROME["text_secondary"]))
    btn.bind("<Leave>", lambda _e: btn.configure(bg=CHROME["subtle_add_bg"], fg=CHROME["subtle_add_fg"]))
    return btn


class FlexWrapBar(tk.Frame):
    """CSS-like flexbox wrapping toolbar (`display: flex; flex-wrap: wrap`).
    Automatically reflows child widgets across multiple rows when the window narrows
    so buttons are never clipped off-screen.
    """

    def __init__(
        self,
        parent: tk.Misc,
        bg: str = CHROME["toolbar"],
        padx: int = 10,
        pady: int = 6,
        gap_x: int = 6,
        gap_y: int = 6,
        align: str = "left",
        **kwargs,
    ) -> None:
        super().__init__(parent, bg=bg, height=40, **kwargs)
        self.pack_propagate(False)
        self._padx = padx
        self._pady = pady
        self._gap_x = gap_x
        self._gap_y = gap_y
        self._align = align
        self._items: list[tuple[tk.Widget, bool]] = []  # (widget, is_separator)
        self._last_width = 0
        self.bind("<Configure>", self._on_configure)

    def add(self, widget: tk.Widget) -> tk.Widget:
        self._items.append((widget, False))
        self.after_idle(self.reflow)
        return widget

    def add_items(self, widgets: list[tk.Widget]) -> None:
        for w in widgets:
            self._items.append((w, False))
        self.after_idle(self.reflow)

    def add_separator(self) -> tk.Frame:
        sep = tk.Frame(self, bg=CHROME["border"], width=1, height=22)
        self._items.append((sep, True))
        self.after_idle(self.reflow)
        return sep

    def set_align(self, align: str) -> None:
        self._align = align
        self.after_idle(self.reflow)

    def _on_configure(self, event: tk.Event) -> None:
        w = int(getattr(event, "width", 0))
        if w > 10 and abs(w - self._last_width) >= 3:
            self._last_width = w
            self.reflow(w)

    def reflow(self, width: int | None = None) -> None:
        avail_w = width or self.winfo_width()
        try:
            self.update_idletasks()
        except Exception:
            pass
        if avail_w <= 20:
            avail_w = self.winfo_width()
        if avail_w <= 20:
            try:
                mw = self.master.winfo_width()
                if mw > 20:
                    avail_w = mw
            except Exception:
                pass
        if avail_w <= 20:
            avail_w = 960
        else:
            self._last_width = avail_w

        rows: list[list[tuple[tk.Widget, bool, int, int]]] = []
        cur_row: list[tuple[tk.Widget, bool, int, int]] = []
        cur_w = 0
        avail_inner = max(40, avail_w - 2 * self._padx)

        for w, is_sep in self._items:
            if not w.winfo_exists():
                continue
            req_w = 1 if is_sep else max(24, w.winfo_reqwidth())
            req_h = 22 if is_sep else max(26, w.winfo_reqheight())

            # Hide separator if it would land at the start of a row
            if is_sep and not cur_row:
                w.place_forget()
                continue

            next_w = req_w if not cur_row else (cur_w + self._gap_x + req_w)
            if cur_row and next_w > avail_inner:
                if is_sep:
                    w.place_forget()
                    continue
                rows.append(cur_row)
                cur_row = [(w, is_sep, req_w, req_h)]
                cur_w = req_w
            else:
                cur_row.append((w, is_sep, req_w, req_h))
                cur_w = next_w

        if cur_row:
            rows.append(cur_row)

        y = self._pady
        last_row_h = 0
        for r_items in rows:
            # Drop trailing separator in row
            if r_items and r_items[-1][1]:
                r_items[-1][0].place_forget()
                r_items = r_items[:-1]
            if not r_items:
                continue
            row_h = max(item[3] for item in r_items)
            row_w = sum(item[2] for item in r_items) + self._gap_x * (len(r_items) - 1)
            x = (avail_w - self._padx - row_w) if self._align == "right" else self._padx
            x = max(self._padx, x)
            for w, is_sep, req_w, req_h in r_items:
                place_y = y + (row_h - req_h) // 2 if is_sep else y
                w.place(x=x, y=place_y, width=req_w, height=req_h)
                x += req_w + self._gap_x
            y += row_h + self._gap_y
            last_row_h = row_h

        total_h = max(36, (y - self._gap_y + self._pady) if rows else 36)
        if int(self.cget("height")) != total_h:
            self.configure(height=total_h)
