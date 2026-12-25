"""Layout-independent (RU & EN) clipboard and Select-All hotkeys for QAFrame.

Supports:
- Ctrl+C (keycode 67) — Copy
- Ctrl+V (keycode 86) — Paste
- Ctrl+X (keycode 88) — Cut
- Ctrl+A (keycode 65) — Select All

Works uniformly across tk.Entry, ttk.Entry, ttk.Combobox, ttk.Spinbox, tk.Text,
and AutoGrowText inside the main window, DetachedTabWindow, and modal dialogs.
"""

from __future__ import annotations

import sys
import tkinter as tk
from tkinter import ttk
from typing import Any

KEYCODE_A = 65
KEYCODE_C = 67
KEYCODE_V = 86
KEYCODE_X = 88

TEXT_WIDGET_CLASSES = ("Entry", "TEntry", "TCombobox", "TSpinbox", "Text")
_TEXT_WIDGET_TYPES = (tk.Entry, ttk.Entry, ttk.Combobox, ttk.Spinbox, tk.Text)


def is_text_input_widget(widget: Any) -> bool:
    """Returns True if widget is one of the supported text/input controls."""
    if widget is None:
        return False
    if isinstance(widget, _TEXT_WIDGET_TYPES):
        return True
    try:
        return widget.winfo_class() in TEXT_WIDGET_CLASSES
    except Exception:
        return False


def is_readonly_or_disabled(widget: tk.Misc) -> bool:
    """Returns True if widget is currently readonly or disabled."""
    if isinstance(widget, ttk.Widget):
        try:
            if widget.instate(("readonly",)) or widget.instate(("disabled",)):
                return True
        except Exception:
            pass
    try:
        state = str(widget.cget("state")).lower()
        if state in ("readonly", "disabled"):
            return True
    except Exception:
        pass
    return False


def _is_alt_pressed(state: int) -> bool:
    """Detects Alt / AltGr without misinterpreting Windows NumLock (0x0008)."""
    if state & 0x20000:
        return True
    if not sys.platform.startswith("win"):
        return bool(state & 0x0008)
    return False


def _resolve_text_widget(event: Any) -> tk.Misc | None:
    widget = getattr(event, "widget", None)
    if is_text_input_widget(widget):
        return widget
    if isinstance(widget, (tk.Tk, tk.Toplevel)):
        try:
            focused = widget.focus_get()
            if is_text_input_widget(focused):
                return focused
        except Exception:
            pass
    return None


def _schedule_adjust_height(widget: tk.Misc) -> None:
    adjust = getattr(widget, "adjust_height", None)
    if callable(adjust):
        try:
            widget.after_idle(adjust)
        except Exception:
            pass


def select_all_in_widget(widget: tk.Misc) -> bool:
    """Selects all text according to widget kind:
    - Text / AutoGrowText: '1.0' .. 'end-1c' and insert cursor at 'end-1c'
    - Entry / Combobox / Spinbox: 0 .. 'end' and cursor at 'end'
    """
    if not is_text_input_widget(widget):
        return False
    try:
        if isinstance(widget, tk.Text) or widget.winfo_class() == "Text":
            widget.tag_remove("sel", "1.0", "end")  # type: ignore[union-attr]
            if widget.get("1.0", "end-1c"):  # type: ignore[union-attr]
                widget.tag_add("sel", "1.0", "end-1c")  # type: ignore[union-attr]
            widget.mark_set("insert", "end-1c")  # type: ignore[union-attr]
            widget.see("insert")  # type: ignore[union-attr]
            return True
        widget.selection_range(0, "end")  # type: ignore[union-attr]
        widget.icursor("end")  # type: ignore[union-attr]
        return True
    except tk.TclError:
        return False


def install_select_all_class_bindings(root: tk.Misc) -> None:
    """Normalizes Tk's <<SelectAll>> virtual event across all text widget classes."""

    def _on_select_all(event: tk.Event) -> str | None:
        w = getattr(event, "widget", None)
        if is_text_input_widget(w):
            select_all_in_widget(w)
            return "break"
        return None

    for cls in TEXT_WIDGET_CLASSES:
        root.bind_class(cls, "<<SelectAll>>", _on_select_all)


def handle_clipboard_ctrl_key(event: Any) -> str | None:
    """Handles Ctrl+C / Ctrl+V / Ctrl+X / Ctrl+A on both RU and EN layouts.

    Returns 'break' only when a supported clipboard/select-all shortcut was handled
    inside a text input widget; returns None otherwise so other hotkeys (Ctrl+S,
    Ctrl+Z, Ctrl+Y, Zoom, etc.) continue unaffected.
    """
    state = int(getattr(event, "state", 0) or 0)
    if (state & 0x0001) or _is_alt_pressed(state):
        return None

    raw_ks = getattr(event, "keysym", "") or ""
    kc = int(getattr(event, "keycode", 0) or 0)

    is_a = kc == KEYCODE_A or raw_ks in ("a", "A")
    is_c = kc == KEYCODE_C or raw_ks in ("c", "C")
    is_v = kc == KEYCODE_V or raw_ks in ("v", "V")
    is_x = kc == KEYCODE_X or raw_ks in ("x", "X")

    if not (is_a or is_c or is_v or is_x):
        return None

    widget = _resolve_text_widget(event)
    if widget is None:
        return None

    if is_a:
        select_all_in_widget(widget)
        return "break"

    if is_c:
        # On EN lowercase 'c', let Tk's native <<Copy>> handle it untouched (return None).
        # On RU or Caps Lock ('C'), trigger <<Copy>> explicitly and stop propagation.
        if raw_ks == "c":
            return None
        widget.event_generate("<<Copy>>")
        return "break"

    if is_v:
        if is_readonly_or_disabled(widget):
            return "break"
        _schedule_adjust_height(widget)
        if raw_ks == "v":
            return None
        widget.event_generate("<<Paste>>")
        return "break"

    if is_x:
        if is_readonly_or_disabled(widget):
            return "break"
        _schedule_adjust_height(widget)
        if raw_ks == "x":
            return None
        widget.event_generate("<<Cut>>")
        return "break"

    return None
