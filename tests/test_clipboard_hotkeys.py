"""Tests for layout-independent (RU & EN) clipboard and Select-All hotkeys."""

from __future__ import annotations

import sys
import tkinter as tk
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from tkinter import ttk

from models.test_cases import TestCaseSuite
from ui.app import DetachedTabWindow, QAStudioApp
from ui.clipboard_hotkeys import (
    KEYCODE_A,
    KEYCODE_C,
    KEYCODE_V,
    KEYCODE_X,
    handle_clipboard_ctrl_key,
    install_select_all_class_bindings,
)
from ui.test_cases_tab import AutoGrowText


def _make_event(widget: tk.Misc, keysym: str, keycode: int, state: int = 0x0004) -> SimpleNamespace:
    return SimpleNamespace(widget=widget, keysym=keysym, keycode=keycode, state=state)


class TestClipboardHotkeys(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.root = tk.Tk()
        # Keep off-screen yet mapped so tk.Text virtual events (<<Paste>>/<<Cut>>) execute in Tk 8.6.
        cls.root.geometry("420x320+-3200+0")
        cls.root.update()
        install_select_all_class_bindings(cls.root)

    @classmethod
    def tearDownClass(cls) -> None:
        try:
            cls.root.destroy()
        except Exception:
            pass

    def _set_clipboard(self, text: str) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update_idletasks()

    def _get_clipboard(self) -> str:
        self.root.update_idletasks()
        return self.root.clipboard_get()

    def _assert_entry_like_ru_cycle(self, widget: tk.Misc, get_val, set_val) -> None:
        set_val("Привет QAFrame")
        self.root.update_idletasks()

        # RU Ctrl+A (Cyrillic_ef, keycode 65): select 0..end and cursor at end
        res = handle_clipboard_ctrl_key(_make_event(widget, "Cyrillic_ef", KEYCODE_A))
        self.assertEqual(res, "break")
        self.assertTrue(widget.selection_present())  # type: ignore[union-attr]
        self.assertEqual(widget.index("insert"), len("Привет QAFrame"))  # type: ignore[union-attr]

        # RU Ctrl+C (Cyrillic_es, keycode 67)
        self._set_clipboard("OLD")
        res = handle_clipboard_ctrl_key(_make_event(widget, "Cyrillic_es", KEYCODE_C))
        self.assertEqual(res, "break")
        self.assertEqual(self._get_clipboard(), "Привет QAFrame")

        # RU Ctrl+V (Cyrillic_em, keycode 86) replaces selection once
        self._set_clipboard("Новый текст")
        res = handle_clipboard_ctrl_key(_make_event(widget, "Cyrillic_em", KEYCODE_V))
        self.assertEqual(res, "break")
        self.assertEqual(get_val(), "Новый текст")

        # RU Ctrl+A + Ctrl+X (Cyrillic_che, keycode 88)
        handle_clipboard_ctrl_key(_make_event(widget, "Cyrillic_ef", KEYCODE_A))
        self._set_clipboard("OLD")
        res = handle_clipboard_ctrl_key(_make_event(widget, "Cyrillic_che", KEYCODE_X))
        self.assertEqual(res, "break")
        self.assertEqual(self._get_clipboard(), "Новый текст")
        self.assertEqual(get_val(), "")

    def test_entry_ttk_entry_combobox_spinbox_ru_hotkeys(self) -> None:
        tk_entry = tk.Entry(self.root)
        tk_entry.pack()
        self._assert_entry_like_ru_cycle(
            tk_entry,
            tk_entry.get,
            lambda v: (tk_entry.delete(0, "end"), tk_entry.insert(0, v)),
        )

        ttk_entry = ttk.Entry(self.root)
        ttk_entry.pack()
        self._assert_entry_like_ru_cycle(
            ttk_entry,
            ttk_entry.get,
            lambda v: (ttk_entry.delete(0, "end"), ttk_entry.insert(0, v)),
        )

        combo = ttk.Combobox(self.root, values=["TC-001", "TC-002"], state="normal")
        combo.pack()
        self._assert_entry_like_ru_cycle(combo, combo.get, combo.set)

        spin = ttk.Spinbox(self.root, from_=1, to=99)
        spin.pack()
        self._assert_entry_like_ru_cycle(spin, spin.get, spin.set)

        for w in (tk_entry, ttk_entry, combo, spin):
            w.destroy()

    def test_readonly_combobox_allows_select_copy_blocks_paste_cut(self) -> None:
        cb_ro = ttk.Combobox(self.root, values=["Черновик", "Passed"], state="readonly")
        cb_ro.set("Черновик")
        cb_ro.pack()
        self.root.update_idletasks()

        # Select All + Copy work on readonly combobox
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(cb_ro, "Cyrillic_ef", KEYCODE_A)), "break")
        self.assertTrue(cb_ro.selection_present())
        self.assertEqual(cb_ro.index("insert"), len("Черновик"))

        self._set_clipboard("OLD")
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(cb_ro, "Cyrillic_es", KEYCODE_C)), "break")
        self.assertEqual(self._get_clipboard(), "Черновик")

        # Paste & Cut are blocked (return "break" without altering value)
        self._set_clipboard("HACKED")
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(cb_ro, "Cyrillic_em", KEYCODE_V)), "break")
        self.assertEqual(cb_ro.get(), "Черновик")

        self.assertEqual(handle_clipboard_ctrl_key(_make_event(cb_ro, "Cyrillic_che", KEYCODE_X)), "break")
        self.assertEqual(cb_ro.get(), "Черновик")

        cb_ro.destroy()

    def test_text_and_autogrow_text_ru_en_and_height_recalc(self) -> None:
        txt = tk.Text(self.root)
        txt.insert("1.0", "Строка 1\nСтрока 2")
        txt.pack()
        self.root.update_idletasks()

        # RU Ctrl+A selects strictly 1.0 .. end-1c (no trailing synthetic newline)
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(txt, "Cyrillic_ef", KEYCODE_A)), "break")
        self.assertEqual(txt.index("sel.first"), "1.0")
        self.assertEqual(txt.index("sel.last"), txt.index("end-1c"))
        self.assertEqual(txt.get("sel.first", "sel.last"), "Строка 1\nСтрока 2")

        # <<SelectAll>> class binding also selects 1.0 .. end-1c
        txt.tag_remove("sel", "1.0", "end")
        txt.event_generate("<<SelectAll>>")
        self.assertEqual(txt.index("sel.last"), txt.index("end-1c"))
        txt.destroy()

        # AutoGrowText height recalculation after RU paste/cut AND EN paste/cut
        ag = AutoGrowText(self.root, min_height=3, max_height=20)
        ag.pack()
        self.root.update_idletasks()
        self.assertEqual(int(ag.cget("height")), 3)

        multiline = "\n".join(f"Шаг {i}" for i in range(1, 9))
        self._set_clipboard(multiline)
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(ag, "Cyrillic_em", KEYCODE_V)), "break")
        self.root.update()
        self.assertEqual(ag.get("1.0", "end-1c"), multiline)
        self.assertGreaterEqual(int(ag.cget("height")), 8)

        # RU Select All + Cut shrinks height back to min_height
        handle_clipboard_ctrl_key(_make_event(ag, "Cyrillic_ef", KEYCODE_A))
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(ag, "Cyrillic_che", KEYCODE_X)), "break")
        self.root.update()
        self.assertEqual(ag.get("1.0", "end-1c"), "")
        self.assertEqual(int(ag.cget("height")), 3)

        # EN lowercase 'v' returns None (no double paste!) and STILL schedules adjust_height() via after_idle
        ag.insert("1.0", multiline)  # simulates native Tk <<Paste>> already completed
        ag.configure(height=3)
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(ag, "v", KEYCODE_V)))
        self.root.update()
        self.assertEqual(ag.get("1.0", "end-1c"), multiline)  # NOT pasted twice!
        self.assertGreaterEqual(int(ag.cget("height")), 8)

        # EN lowercase 'x' returns None (no double cut!) and STILL schedules adjust_height() via after_idle
        ag.delete("1.0", "end")  # simulates native Tk <<Cut>> already completed
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(ag, "x", KEYCODE_X)))
        self.root.update()
        self.assertEqual(int(ag.cget("height")), 3)

        ag.destroy()

    def test_en_no_double_paste_and_capslock_works(self) -> None:
        entry = tk.Entry(self.root)
        entry.pack()
        self.root.update()

        # EN lowercase 'v' on editable Entry: returns None so native Tk handles it once (no double paste)
        entry.insert(0, "ABC")
        self._set_clipboard("ABC")
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "v", KEYCODE_V)))
        self.assertEqual(entry.get(), "ABC")

        # EN lowercase 'c' on Entry: returns None so native Tk handles it once
        self._set_clipboard("KEEP")
        entry.selection_range(0, "end")
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "c", KEYCODE_C)))
        self.assertEqual(self._get_clipboard(), "KEEP")

        # EN lowercase 'x' on editable Entry: returns None so native Tk handles it once
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "x", KEYCODE_X)))
        self.assertEqual(entry.get(), "ABC")

        # EN lowercase 'v'/'x' on readonly Entry still returns "break"
        entry.configure(state="readonly")
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(entry, "v", KEYCODE_V)), "break")
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(entry, "x", KEYCODE_X)), "break")
        entry.configure(state="normal")

        # Caps Lock ('V' / 'C' / 'X', state includes Lock 0x0002): generates virtual event and returns "break"!
        entry.delete(0, "end")
        self._set_clipboard("CAPS")
        self.assertEqual(
            handle_clipboard_ctrl_key(_make_event(entry, "V", KEYCODE_V, state=0x0006)),
            "break",
        )
        self.assertEqual(entry.get(), "CAPS")

        entry.selection_range(0, "end")
        self._set_clipboard("OLD")
        self.assertEqual(
            handle_clipboard_ctrl_key(_make_event(entry, "C", KEYCODE_C, state=0x0006)),
            "break",
        )
        self.assertEqual(self._get_clipboard(), "CAPS")

        self.assertEqual(
            handle_clipboard_ctrl_key(_make_event(entry, "X", KEYCODE_X, state=0x0006)),
            "break",
        )
        self.assertEqual(entry.get(), "")

        # NumLock bit (0x0008 on Windows) must NOT block shortcuts!
        self._set_clipboard("NUMLOCK_OK")
        self.assertEqual(
            handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_em", KEYCODE_V, state=0x000C)),
            "break",
        )
        self.assertEqual(entry.get(), "NUMLOCK_OK")

        entry.destroy()

    def test_modifiers_and_non_text_widgets_return_none(self) -> None:
        entry = tk.Entry(self.root)
        entry.insert(0, "hello")
        btn = tk.Button(self.root, text="OK")
        entry.pack()
        btn.pack()
        self.root.update_idletasks()

        # Shift+Ctrl+V ignored
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_em", KEYCODE_V, state=0x0005)))
        # Alt+Ctrl+V (AltGr / Windows Alt 0x20000) ignored
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_em", KEYCODE_V, state=0x20004)))
        # Non-text widget returns None (NOT "break")
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(btn, "Cyrillic_em", KEYCODE_V, state=0x0004)))
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(btn, "Cyrillic_ef", KEYCODE_A, state=0x0004)))
        # Ctrl+S / Ctrl+Z / Ctrl+Y return None so app shortcuts run normally
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_yeru", 83, state=0x0004)))
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_ya", 90, state=0x0004)))
        self.assertIsNone(handle_clipboard_ctrl_key(_make_event(entry, "Cyrillic_en", 89, state=0x0004)))

        entry.destroy()
        btn.destroy()

    def test_modal_dialog_and_detached_window_and_app_shortcuts_no_conflict(self) -> None:
        # 1. Modal Toplevel dialog inherits handle_clipboard_ctrl_key cleanly
        modal = tk.Toplevel(self.root)
        modal.withdraw()
        m_entry = ttk.Entry(modal)
        m_entry.pack()
        self._set_clipboard("Из диалога")
        self.assertEqual(handle_clipboard_ctrl_key(_make_event(m_entry, "Cyrillic_em", KEYCODE_V)), "break")
        self.assertEqual(m_entry.get(), "Из диалога")
        modal.destroy()

        # 2. DetachedTabWindow._on_detached_ctrl_key handles RU clipboard AND keeps Undo/Redo & returns None for Ctrl+S
        self.root._on_ctrl_wheel = lambda _e: None  # type: ignore[attr-defined]
        suite = TestCaseSuite(title="Откреплённый набор")
        detached = DetachedTabWindow(self.root, suite, 50, 50)
        detached.geometry("700x500+-3200+0")
        detached.update()
        try:
            entry = detached.view.suite_title_entry  # type: ignore[attr-defined]
            entry.delete(0, "end")
            self._set_clipboard("Новое имя набора")
            self.assertEqual(
                detached._on_detached_ctrl_key(_make_event(entry, "Cyrillic_em", KEYCODE_V)),
                "break",
            )
            self.assertEqual(entry.get(), "Новое имя набора")

            # EN lowercase 'v' returns None so native Tk handles it once
            self.assertIsNone(detached._on_detached_ctrl_key(_make_event(entry, "v", KEYCODE_V)))

            # Ctrl+S (kc 83) is NOT swallowed by detached clipboard check
            self.assertIsNone(detached._on_detached_ctrl_key(_make_event(entry, "Cyrillic_yeru", 83)))

            # Ctrl+Z / Ctrl+Y still invoke view.undo / view.redo
            detached.view.undo = MagicMock()  # type: ignore[attr-defined]
            detached.view.redo = MagicMock()  # type: ignore[attr-defined]
            self.assertEqual(detached._on_detached_ctrl_key(_make_event(entry, "Cyrillic_ya", 90)), "break")
            detached.view.undo.assert_called_once()
            self.assertEqual(detached._on_detached_ctrl_key(_make_event(entry, "Cyrillic_en", 89)), "break")
            detached.view.redo.assert_called_once()
        finally:
            detached.destroy()

        # 3. QAStudioApp._on_ctrl_keypress routes Ctrl+S / Z / Y and RU clipboard cleanly
        dummy_app = SimpleNamespace(
            change_zoom=MagicMock(),
            reset_zoom=MagicMock(),
            undo_active=MagicMock(),
            redo_active=MagicMock(),
            save_active_tab=MagicMock(),
            open_new_tab_picker=MagicMock(),
            close_tab=MagicMock(),
            open_any_file=MagicMock(),
            active_tab_id="t1",
        )
        e = tk.Entry(self.root)
        e.pack()
        self._set_clipboard("Проверка")
        self.assertEqual(
            QAStudioApp._on_ctrl_keypress(dummy_app, _make_event(e, "Cyrillic_em", KEYCODE_V)),
            "break",
        )
        self.assertEqual(e.get(), "Проверка")
        dummy_app.save_active_tab.assert_not_called()

        # Ctrl+S still saves
        self.assertEqual(
            QAStudioApp._on_ctrl_keypress(dummy_app, _make_event(e, "Cyrillic_yeru", 83)),
            "break",
        )
        dummy_app.save_active_tab.assert_called_once_with(force_dialog=False)

        # Ctrl+Z still undoes, Ctrl+Y still redoes
        self.assertEqual(
            QAStudioApp._on_ctrl_keypress(dummy_app, _make_event(e, "Cyrillic_ya", 90)),
            "break",
        )
        dummy_app.undo_active.assert_called_once()
        self.assertEqual(
            QAStudioApp._on_ctrl_keypress(dummy_app, _make_event(e, "Cyrillic_en", 89)),
            "break",
        )
        dummy_app.redo_active.assert_called_once()
        e.destroy()


if __name__ == "__main__":
    unittest.main()
