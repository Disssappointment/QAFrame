"""
Main Chrome-style Browser Window and Detached Tab Window manager for QAFrame v2.4.0.
Features:
- Per-tab file binding: Ctrl+S saves existing files directly without file picker
- Independent copies when opening the same file in multiple tabs + save prompt on close
- Universal Undo (↶ / Ctrl+Z) and Redo (↷ / Ctrl+Y / Ctrl+Shift+Z) across all tabs
- Multiple simultaneous 'Новая вкладка' tabs before picking a QA area
- Chrome-like session persistence (including per-tab source_path) & close-last-tab exit
- Zoom on Ctrl + MouseWheel, Ctrl + (+ / -), and Ctrl + 0 (reset 100%) on RU/EN layouts
- Responsive top bar (clean 3-button menu + Undo/Redo arrows + adaptive omnibar)
"""

from __future__ import annotations

import json
import sys
import tkinter as tk
import uuid
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any

from models.decision_table import DecisionTable
from models.ep_bva import EPBVATable
from models.pairwise import PairwiseTable
from models.test_cases import TestCaseSuite
from models.workspace_io import (
    FileReferenceTracker,
    TabModel,
    deserialize_tab,
    export_tabs_to_xlsx,
    import_xlsx_to_tabs,
    load_session_with_paths,
    load_workspace_json,
    save_session,
    sanitize_filename_stem,
    save_workspace_json,
    serialize_tab,
)
from ui.chrome_tabs import ChromeTabBar
from ui.clipboard_hotkeys import handle_clipboard_ctrl_key, install_select_all_class_bindings
from ui.decision_tab import DecisionTableTabView
from ui.ep_bva_tab import EPBVATabView
from ui.new_tab_view import NewTabView
from ui.pairwise_tab import PairwiseTabView
from ui.test_cases_tab import TestCasesTabView
from ui.theme import (
    CHROME,
    TECHNIQUE_META,
    center_window_on_parent,
    make_pill_button,
    resource_path,
)

APP_TITLE = "QAFrame"
APP_VERSION = "3.0.0"


def model_snapshot(model: TabModel | None) -> str:
    if model is None:
        return ""
    return json.dumps(serialize_tab(model), sort_keys=True, ensure_ascii=False)


@dataclass
class TabEntry:
    tab_id: str
    tab_type: str  # "decision_table" | "ep_bva" | "pairwise" | "new_tab"
    title: str
    model: TabModel | None
    view: tk.Frame | None = None
    source_path: Path | None = None
    saved_snapshot: str = ""
    disk_version: int = 0


def _build_view_for_model(
    parent: tk.Misc,
    model: TabModel,
    on_title_changed: Any = None,
    zoom: float = 1.0,
) -> tk.Frame:
    if isinstance(model, DecisionTable):
        return DecisionTableTabView(parent, model, on_title_changed=on_title_changed, zoom=zoom)
    if isinstance(model, EPBVATable):
        return EPBVATabView(parent, model, on_title_changed=on_title_changed, zoom=zoom)
    if isinstance(model, TestCaseSuite):
        return TestCasesTabView(parent, model, on_title_changed=on_title_changed, zoom=zoom)
    return PairwiseTabView(parent, model, on_title_changed=on_title_changed, zoom=zoom)


def _tab_type_for_model(model: TabModel) -> str:
    if isinstance(model, DecisionTable):
        return "decision_table"
    if isinstance(model, EPBVATable):
        return "ep_bva"
    if isinstance(model, TestCaseSuite):
        return "test_cases"
    return "pairwise"


class DetachedTabWindow(tk.Toplevel):
    """Floating window created when a tab is torn off / detached from the Chrome tab strip."""

    def __init__(
        self,
        app: "QAStudioApp",
        model: TabModel,
        x: int,
        y: int,
        zoom: float = 1.0,
        source_path: Path | None = None,
        saved_snapshot: str = "",
    ) -> None:
        super().__init__(app)
        self.app = app
        self.model = model
        self.source_path = source_path
        self.saved_snapshot = saved_snapshot or model_snapshot(model)
        self.tab_type = _tab_type_for_model(model)
        meta = TECHNIQUE_META[self.tab_type]

        self.title(f"{model.title} — {APP_TITLE}")
        self.geometry(f"1060x680+{max(20, x - 120)}+{max(20, y - 20)}")
        self.configure(bg=CHROME["bg"])

        ico = resource_path("assets/icon.ico")
        if ico.exists() and sys.platform.startswith("win"):
            try:
                self.iconbitmap(default=str(ico))
            except Exception:
                pass

        bar = tk.Frame(self, bg=CHROME["tab_strip"], padx=10, pady=6)
        bar.pack(fill="x")

        tk.Label(
            bar,
            text=f"{meta['icon']}  {meta['label']}",
            bg=CHROME["tab_strip"],
            fg=meta["color"],
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left", padx=(4, 12))

        make_pill_button(
            bar,
            "↩ Вернуть во вкладки",
            self.redock,
            primary=True,
            padx=12,
            pady=4,
        ).pack(side="right", padx=4)

        self.view = _build_view_for_model(self, self.model, on_title_changed=self._on_title, zoom=zoom)
        self.view.pack(fill="both", expand=True)

        self.bind("<Control-MouseWheel>", self.app._on_ctrl_wheel)
        self.bind("<Control-KeyPress>", self._on_detached_ctrl_key)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_detached_ctrl_key(self, event: tk.Event) -> str | None:
        if handle_clipboard_ctrl_key(event) == "break":
            return "break"
        ks = (event.keysym or "").lower()
        kc = getattr(event, "keycode", 0)
        shift = bool(event.state & 0x0001)
        if ks in ("plus", "equal", "kp_add") or kc in (187, 107):
            self.app.change_zoom(0.1)
            return "break"
        if ks in ("minus", "underscore", "kp_subtract") or kc in (189, 109):
            self.app.change_zoom(-0.1)
            return "break"
        if ks in ("0", "kp_0") or kc in (48, 96):
            self.app.reset_zoom()
            return "break"
        if (ks == "z" or kc == 90) and not shift:
            if hasattr(self.view, "undo"):
                self.view.undo()
            return "break"
        if ks == "y" or kc == 89 or ((ks == "z" or kc == 90) and shift):
            if hasattr(self.view, "redo"):
                self.view.redo()
            return "break"
        return None

    def _on_title(self, new_title: str) -> None:
        self.title(f"{new_title} — {APP_TITLE}")

    def redock(self) -> None:
        latest_model = getattr(self.view, "model", self.model)
        self.app.redock_detached_window(self, latest_model, self.source_path, self.saved_snapshot)

    def _on_close(self) -> None:
        if messagebox.askyesno(
            "Закрыть окно",
            "Вернуть вкладку обратно в главное окно перед закрытием?",
            parent=self,
        ):
            self.redock()
        else:
            if self in self.app.detached_windows:
                self.app.detached_windows.remove(self)
            self.destroy()
            if not self.app.tabs and not self.app.detached_windows:
                save_session([], 0)
                self.app.destroy()


class QAStudioApp(tk.Tk):
    """Chrome-style multi-tab QAFrame desktop application."""

    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1260x780")
        self.minsize(460, 480)
        self.configure(bg=CHROME["bg"])

        ico = resource_path("assets/icon.ico")
        if ico.exists() and sys.platform.startswith("win"):
            try:
                self.iconbitmap(default=str(ico))
            except Exception:
                pass

        self.tabs: list[TabEntry] = []
        self.active_tab_id: str | None = None
        self.detached_windows: list[DetachedTabWindow] = []
        self.zoom_scale: float = 1.0
        self._file_tracker = FileReferenceTracker()
        self._flash_after_id: str | None = None

        self._configure_ttk()
        self._build_chrome_header()
        self._build_content_area()
        self._bind_shortcuts()
        self.protocol("WM_DELETE_WINDOW", self.on_app_close)

        saved_models, active_idx, saved_paths = load_session_with_paths()
        if saved_models:
            for i, model in enumerate(saved_models):
                sp = saved_paths[i] if i < len(saved_paths) else None
                self.open_model_in_new_tab(model, activate=(i == active_idx), source_path=sp)
        else:
            self.open_new_tab_picker()

    def _configure_ttk(self) -> None:
        style = ttk.Style(self)
        try:
            if "vista" in style.theme_names():
                style.theme_use("vista")
            elif "clam" in style.theme_names():
                style.theme_use("clam")
        except Exception:
            pass
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build_chrome_header(self) -> None:
        self.tab_bar = ChromeTabBar(
            self,
            on_select=self.select_tab,
            on_close=self.close_tab,
            on_new_tab=self.open_new_tab_picker,
            on_detach=self.detach_tab,
            on_rename=self.rename_tab,
            on_duplicate=self.duplicate_tab,
            on_move=self.move_tab,
        )
        self.tab_bar.pack(fill="x", side="top")

        self.nav_bar = tk.Frame(self, bg=CHROME["surface"], padx=10, pady=6)
        self.nav_bar.pack(fill="x", side="top")

        self.btn_open = make_pill_button(self.nav_bar, "📂 Открыть", self.open_any_file, padx=10, pady=5)
        self.btn_open.pack(side="left", padx=(2, 3))

        self.btn_save = make_pill_button(
            self.nav_bar,
            "💾 Сохранить ▾",
            self._save_menu,
            accent_bg=CHROME["blue_soft"],
            accent_fg=CHROME["blue"],
            padx=10,
            pady=5,
        )
        self.btn_save.pack(side="left", padx=3)

        self.btn_export = make_pill_button(self.nav_bar, "↗ Экспорт ▾", self._export_menu, padx=10, pady=5)
        self.btn_export.pack(side="left", padx=3)

        tk.Frame(self.nav_bar, bg=CHROME["border"], width=1, height=22).pack(side="left", padx=6, pady=2)

        self.btn_undo = make_pill_button(self.nav_bar, "↶", self.undo_active, padx=9, pady=5)
        self.btn_undo.pack(side="left", padx=2)
        self.btn_redo = make_pill_button(self.nav_bar, "↷", self.redo_active, padx=9, pady=5)
        self.btn_redo.pack(side="left", padx=2)

        self.nav_sep = tk.Frame(self.nav_bar, bg=CHROME["border"], width=1, height=22)
        self.nav_sep.pack(side="left", padx=6, pady=2)

        self.omnibar_var = tk.StringVar(value="Новая вкладка")
        self.omnibar_inline = tk.Label(
            self.nav_bar,
            textvariable=self.omnibar_var,
            bg=CHROME["pill_bg"],
            fg=CHROME["text_secondary"],
            font=("Segoe UI", 9),
            anchor="w",
            padx=12,
            pady=5,
        )
        self.omnibar_inline.pack(side="left", fill="x", expand=True, padx=(2, 10))

        self.zoom_btn = make_pill_button(self.nav_bar, "🔍 100%", self.reset_zoom, padx=9, pady=5)
        self.zoom_btn.pack(side="right", padx=3)

        self.help_btn = make_pill_button(self.nav_bar, "❓ Справка", self.show_help, padx=10, pady=5)
        self.help_btn.pack(side="right", padx=3)

        # Compact second-row omnibar shown automatically when window width < 860px
        self.omnibar_subrow = tk.Frame(self, bg=CHROME["surface"], padx=10, pady=4)
        tk.Label(
            self.omnibar_subrow,
            textvariable=self.omnibar_var,
            bg=CHROME["pill_bg"],
            fg=CHROME["text_secondary"],
            font=("Segoe UI", 8),
            anchor="w",
            padx=10,
            pady=3,
        ).pack(fill="x")
        self._nav_compact = False

        self.nav_bottom_border = tk.Frame(self, bg=CHROME["border"], height=1)
        self.nav_bottom_border.pack(fill="x", side="top")
        self.bind("<Configure>", self._on_window_resize)

    def _build_content_area(self) -> None:
        self.content_area = tk.Frame(self, bg=CHROME["bg"])
        self.content_area.pack(fill="both", expand=True)

    def _bind_shortcuts(self) -> None:
        # Layout-independent Ctrl shortcuts (works on both RU and EN Windows keyboard layouts!)
        install_select_all_class_bindings(self)
        self.bind_all("<Control-KeyPress>", self._on_ctrl_keypress)
        self.bind_all("<Control-MouseWheel>", self._on_ctrl_wheel)
        self.bind_all("<MouseWheel>", self._on_plain_wheel)
        self.bind_all("<Control-Button-4>", lambda _e: self.change_zoom(0.1))
        self.bind_all("<Control-Button-5>", lambda _e: self.change_zoom(-0.1))

    def _on_ctrl_keypress(self, event: tk.Event) -> str | None:
        if handle_clipboard_ctrl_key(event) == "break":
            return "break"
        ks = (event.keysym or "").lower()
        kc = getattr(event, "keycode", 0)
        shift = bool(event.state & 0x0001)

        # Zoom In: + / = / Numpad +
        if ks in ("plus", "equal", "kp_add") or kc in (187, 107):
            self.change_zoom(0.1)
            return "break"
        # Zoom Out: - / Numpad -
        if ks in ("minus", "underscore", "kp_subtract") or kc in (189, 109):
            self.change_zoom(-0.1)
            return "break"
        # Zoom Reset: 0 / Numpad 0
        if ks in ("0", "kp_0") or kc in (48, 96):
            self.reset_zoom()
            return "break"

        # Undo: Ctrl+Z (keycode 90, works on RU 'Я' & EN 'Z')
        if (ks == "z" or kc == 90) and not shift:
            self.undo_active()
            return "break"
        # Redo: Ctrl+Y (keycode 89) or Ctrl+Shift+Z
        if ks == "y" or kc == 89 or ((ks == "z" or kc == 90) and shift):
            self.redo_active()
            return "break"

        # Save: Ctrl+S (direct save without dialog if file exists!) / Ctrl+Shift+S (Save As)
        if ks == "s" or kc == 83:
            self.save_active_tab(force_dialog=shift)
            return "break"

        # Ctrl+T (New Tab), Ctrl+W (Close Tab), Ctrl+O (Open)
        if ks == "t" or kc == 84:
            self.open_new_tab_picker()
            return "break"
        if ks == "w" or kc == 87:
            if self.active_tab_id:
                self.close_tab(self.active_tab_id)
            return "break"
        if ks == "o" or kc == 79:
            self.open_any_file()
            return "break"
        return None

    def undo_active(self) -> None:
        active = self._get_tab(self.active_tab_id)
        if active and active.view is not None and hasattr(active.view, "undo"):
            active.view.undo()  # type: ignore[attr-defined]
            self._render_tab_bar()

    def redo_active(self) -> None:
        active = self._get_tab(self.active_tab_id)
        if active and active.view is not None and hasattr(active.view, "redo"):
            active.view.redo()  # type: ignore[attr-defined]
            self._render_tab_bar()

    def _on_window_resize(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        w = int(getattr(event, "width", 0))
        if w <= 100:
            return
        want_compact = w < 1040
        want_ultra = w < 560
        if want_compact != self._nav_compact:
            self._nav_compact = want_compact
            if want_compact:
                self.omnibar_inline.pack_forget()
                self.nav_sep.pack_forget()
                self.omnibar_subrow.pack(fill="x", side="top", before=self.nav_bottom_border)
                self.help_btn.configure(text="❓")
            else:
                self.omnibar_subrow.pack_forget()
                self.nav_sep.pack(side="left", padx=6, pady=2, after=self.btn_redo)
                self.omnibar_inline.pack(side="left", fill="x", expand=True, padx=(2, 10), after=self.nav_sep)
                self.help_btn.configure(text="❓ Справка")
        if want_ultra != getattr(self, "_nav_ultra", False):
            self._nav_ultra = want_ultra
            pad_x = 6 if want_ultra else 10
            for btn in (self.btn_open, self.btn_save, self.btn_export, self.help_btn):
                btn.configure(padx=pad_x)
            self.btn_undo.configure(padx=6 if want_ultra else 9)
            self.btn_redo.configure(padx=6 if want_ultra else 9)
            self.zoom_btn.configure(padx=6 if want_ultra else 9)

    def _on_plain_wheel(self, event: tk.Event) -> None:
        if event.state & 0x0004:
            return
        steps = int(-1 * (event.delta / 120))
        if steps == 0:
            return
        w = event.widget
        while w is not None:
            if isinstance(w, tk.Canvas):
                try:
                    w.yview_scroll(steps, "units")
                    return
                except Exception:
                    break
            w = getattr(w, "master", None)
        active = self._get_tab(self.active_tab_id)
        if active and active.view is not None and hasattr(active.view, "canvas"):
            try:
                active.view.canvas.yview_scroll(steps, "units")
            except Exception:
                pass

    # --- Zoom ---

    def _on_ctrl_wheel(self, event: tk.Event) -> str:
        delta = 0.1 if event.delta > 0 else -0.1
        self.change_zoom(delta)
        return "break"

    def change_zoom(self, delta: float) -> None:
        new_scale = round(max(0.7, min(1.8, self.zoom_scale + delta)), 2)
        if abs(new_scale - self.zoom_scale) < 1e-6:
            return
        self.zoom_scale = new_scale
        self._apply_zoom()

    def reset_zoom(self) -> None:
        self.zoom_scale = 1.0
        self._apply_zoom()

    def _apply_zoom(self) -> None:
        pct = int(round(self.zoom_scale * 100))
        self.zoom_btn.configure(text=f"🔍 {pct}%")
        for t in self.tabs:
            if t.view is not None and hasattr(t.view, "set_zoom"):
                t.view.set_zoom(self.zoom_scale)  # type: ignore[attr-defined]
        for win in self.detached_windows:
            if hasattr(win.view, "set_zoom"):
                win.view.set_zoom(self.zoom_scale)  # type: ignore[attr-defined]

    # --- Dirty Tracking & Per-Tab Save Logic ---

    def _current_tab_model(self, entry: TabEntry) -> TabModel | None:
        if entry.tab_type == "new_tab" or entry.view is None:
            return None
        return getattr(entry.view, "model", entry.model)

    def is_tab_dirty(self, entry: TabEntry) -> bool:
        m = self._current_tab_model(entry)
        if m is None:
            return False
        return model_snapshot(m) != entry.saved_snapshot

    def is_tab_stale_against_disk(self, entry: TabEntry) -> bool:
        return self._file_tracker.is_stale(entry.source_path, entry.disk_version)

    def is_tab_path_occupied(self, entry: TabEntry) -> bool:
        return self._file_tracker.is_occupied_by_other(entry.tab_id, entry.source_path)

    def _flash_omnibar(self, message: str) -> None:
        if self._flash_after_id:
            try:
                self.after_cancel(self._flash_after_id)
            except Exception:
                pass
        self.omnibar_var.set(message)
        self._flash_after_id = self.after(2400, self._update_omnibar)

    def _save_entry_to_path(self, entry: TabEntry, path: Path, allow_auto_rename: bool = False) -> bool:
        if entry.view is not None and hasattr(entry.view, "sync_before_save"):
            entry.view.sync_before_save()  # type: ignore[attr-defined]
        m = self._current_tab_model(entry)
        if m is None:
            return False
        target_path = path
        renamed_from: Path | None = None

        # If the user edited the file/suite title in-app, rename the bound file on save automatically
        if allow_auto_rename and entry.source_path is not None:
            desired_stem = sanitize_filename_stem(m.title, fallback=path.stem)
            if desired_stem and desired_stem != path.stem:
                candidate = path.with_name(f"{desired_stem}{path.suffix}")
                if not self._file_tracker.is_occupied_by_other(entry.tab_id, candidate):
                    if not candidate.exists() or candidate.resolve() == path.resolve():
                        renamed_from = path
                        target_path = candidate

        try:
            if target_path.suffix.lower() == ".xlsx":
                export_tabs_to_xlsx([m], target_path)
            else:
                save_workspace_json([m], target_path)

            if renamed_from is not None and renamed_from != target_path:
                try:
                    if renamed_from.exists() and renamed_from.resolve() != target_path.resolve():
                        renamed_from.unlink()
                except Exception:
                    pass
                self._file_tracker.rename_path(entry.tab_id, renamed_from, target_path)

            entry.source_path = target_path
            entry.saved_snapshot = model_snapshot(m)
            entry.disk_version = self._file_tracker.mark_saved(entry.tab_id, target_path)
            self._render_tab_bar()
            if renamed_from is not None:
                self._flash_omnibar(f"✓ Переименовано и сохранено: {target_path.name}")
            else:
                self._flash_omnibar(f"✓ Сохранено (эталон): {target_path.name}   ({target_path})")
            return True
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения", str(exc), parent=self)
            return False

    def save_tab_entry(self, entry: TabEntry, force_dialog: bool = False) -> bool:
        m = self._current_tab_model(entry)
        if m is None:
            messagebox.showinfo("Сохранение", "Выберите рабочую вкладку для сохранения.", parent=self)
            return False

        occupied = self.is_tab_path_occupied(entry)

        # Direct silent save ONLY when bound to a file that is NOT already occupied by another tab's reference!
        if entry.source_path is not None and not force_dialog and not occupied:
            return self._save_entry_to_path(entry, entry.source_path, allow_auto_rename=True)

        if occupied and entry.source_path is not None:
            dlg_title = "Файл занят эталоном — Сохранить как..."
            init_dir = str(entry.source_path.parent)
            init_file = f"{entry.source_path.stem}_копия{entry.source_path.suffix}"
            def_ext = entry.source_path.suffix or ".xlsx"
        else:
            dlg_title = "Сохранить вкладку как..."
            init_dir = str(entry.source_path.parent) if entry.source_path else ""
            init_file = (entry.source_path.name if entry.source_path else sanitize_filename_stem(m.title, "qaframe_tab"))
            def_ext = entry.source_path.suffix if (entry.source_path and entry.source_path.suffix) else ".xlsx"

        while True:
            kwargs: dict[str, Any] = {
                "title": dlg_title,
                "initialfile": init_file,
                "defaultextension": def_ext,
                "filetypes": [
                    ("Excel Workbook (*.xlsx)", "*.xlsx"),
                    ("QAFrame Project (*.qastudio.json)", "*.qastudio.json"),
                    ("JSON (*.json)", "*.json"),
                ],
            }
            if init_dir:
                kwargs["initialdir"] = init_dir
            path_str = filedialog.asksaveasfilename(**kwargs)
            if not path_str:
                return False
            chosen = Path(path_str)
            if self._file_tracker.is_occupied_by_other(entry.tab_id, chosen):
                messagebox.showwarning(
                    "Файл занят эталоном",
                    f"Файл «{chosen.name}» уже сохранён как эталон в другой вкладке.\n"
                    f"Выберите другое имя файла или другую папку для сохранения копии.",
                    parent=self,
                )
                init_dir = str(chosen.parent)
                init_file = f"{chosen.stem}_копия{chosen.suffix}"
                continue
            return self._save_entry_to_path(entry, chosen)

    def save_active_tab(self, force_dialog: bool = False) -> bool:
        active = self._get_tab(self.active_tab_id)
        if not active or active.tab_type == "new_tab":
            messagebox.showinfo("Сохранение", "Откройте рабочую вкладку, чтобы сохранить файл.", parent=self)
            return False
        return self.save_tab_entry(active, force_dialog=force_dialog)

    # --- App Close & Session Persistence ---

    def _collect_all_models_with_active(self) -> tuple[list[TabModel], int, list[Path | None]]:
        models: list[TabModel] = []
        paths: list[Path | None] = []
        active_idx = 0
        for t in self.tabs:
            if t.tab_type != "new_tab" and t.view is not None:
                m = getattr(t.view, "model", t.model)
                if m is not None:
                    if t.tab_id == self.active_tab_id:
                        active_idx = len(models)
                    models.append(m)
                    paths.append(t.source_path)
        for win in self.detached_windows:
            m = getattr(win.view, "model", win.model)
            if m is not None:
                models.append(m)
                paths.append(win.source_path)
        return models, active_idx, paths

    def on_app_close(self) -> None:
        models, active_idx, paths = self._collect_all_models_with_active()
        try:
            save_session(models, active_idx, source_paths=paths)
        except Exception:
            pass
        for win in list(self.detached_windows):
            try:
                win.destroy()
            except Exception:
                pass
        self.detached_windows.clear()
        self.destroy()

    # --- Tab Management ---

    def _render_tab_bar(self) -> None:
        items = []
        for t in self.tabs:
            dirty_prefix = "● " if self.is_tab_dirty(t) else ""
            items.append((t.tab_id, f"{dirty_prefix}{t.title}", t.tab_type))
        self.tab_bar.render(items, self.active_tab_id)

    def _update_omnibar(self) -> None:
        self._flash_after_id = None
        active = self._get_tab(self.active_tab_id)
        if not active:
            self.omnibar_var.set("Новая вкладка")
            return
        meta = TECHNIQUE_META.get(active.tab_type, TECHNIQUE_META["new_tab"])
        if active.source_path:
            if self.is_tab_path_occupied(active):
                self.omnibar_var.set(
                    f"{meta['label']}  •  {active.title}   |   Копия (эталон занят): {active.source_path.name}"
                )
            else:
                self.omnibar_var.set(f"{meta['label']}  •  {active.title}   |   Файл: {active.source_path}")
        else:
            self.omnibar_var.set(f"{meta['label']}  •  {active.title}")

    def _sync_active_view(self) -> None:
        for t in self.tabs:
            if t.view is not None:
                t.view.pack_forget()
        active = self._get_tab(self.active_tab_id)
        if active and active.view is not None:
            active.view.pack(fill="both", expand=True)
        self._update_omnibar()

    def _get_tab(self, tab_id: str | None) -> TabEntry | None:
        if not tab_id:
            return None
        return next((t for t in self.tabs if t.tab_id == tab_id), None)

    def open_model_in_new_tab(
        self,
        model: TabModel,
        activate: bool = True,
        source_path: Path | None = None,
        saved_snapshot: str | None = None,
    ) -> TabEntry:
        tab_id = f"tab_{uuid.uuid4().hex[:8]}"
        t_type = _tab_type_for_model(model)
        snap = saved_snapshot if saved_snapshot is not None else model_snapshot(model)
        disk_ver = self._file_tracker.get_version(source_path)
        entry = TabEntry(
            tab_id=tab_id,
            tab_type=t_type,
            title=model.title,
            model=model,
            source_path=source_path,
            saved_snapshot=snap,
            disk_version=disk_ver,
        )
        entry.view = _build_view_for_model(
            self.content_area,
            model,
            on_title_changed=lambda new_t, tid=tab_id: self._update_tab_title(tid, new_t),
            zoom=self.zoom_scale,
        )
        self.tabs.append(entry)
        if activate or self.active_tab_id is None:
            self.active_tab_id = tab_id
        self._render_tab_bar()
        self._sync_active_view()
        return entry

    def open_new_tab_picker(self) -> None:
        """Always creates a brand-new 'Новая вкладка' (allows multiple open new tabs)."""
        tab_id = f"tab_{uuid.uuid4().hex[:8]}"
        entry = TabEntry(tab_id=tab_id, tab_type="new_tab", title="Новая вкладка", model=None)
        entry.view = NewTabView(
            self.content_area,
            on_create=lambda kind, tid=tab_id: self._convert_new_tab(tid, kind),
            on_import_excel=self.import_excel_dialog,
            on_open_json=self.open_json_dialog,
        )
        self.tabs.append(entry)
        self.active_tab_id = tab_id
        self._render_tab_bar()
        self._sync_active_view()

    def _convert_new_tab(self, tab_id: str, kind: str) -> None:
        entry = self._get_tab(tab_id)
        if not entry:
            return
        if kind == "decision_table":
            model: TabModel = DecisionTable(
                title="Новая таблица решений",
                description="",
                conditions=[],
                actions=[],
                rules=[],
            )
        elif kind == "ep_bva":
            model = EPBVATable(
                title="Новые классы эквивалентности",
                description="",
                bva_mode="3-point",
                rows=[],
            )
        elif kind == "test_cases":
            model = TestCaseSuite(
                title="Новый набор тест-кейсов",
                description="",
                cases=[],
                all_tags=[],
                active_uid=None,
            )
        else:
            model = PairwiseTable(
                title="Новое попарное тестирование",
                description="",
                parameters=[],
                constraints=[],
                test_cases=[],
            )

        if entry.view is not None:
            entry.view.destroy()
        entry.tab_type = kind
        entry.model = model
        entry.title = model.title
        entry.source_path = None
        entry.saved_snapshot = model_snapshot(model)
        entry.disk_version = 0
        entry.view = _build_view_for_model(
            self.content_area,
            model,
            on_title_changed=lambda new_t, tid=tab_id: self._update_tab_title(tid, new_t),
            zoom=self.zoom_scale,
        )
        self._render_tab_bar()
        self._sync_active_view()

    def _update_tab_title(self, tab_id: str, new_title: str) -> None:
        entry = self._get_tab(tab_id)
        if entry:
            entry.title = new_title.strip() or TECHNIQUE_META[entry.tab_type]["label"]
            self._render_tab_bar()
            if self.active_tab_id == tab_id:
                self._update_omnibar()

    def select_tab(self, tab_id: str) -> None:
        if self._get_tab(tab_id):
            self.active_tab_id = tab_id
            self._render_tab_bar()
            self._sync_active_view()

    def close_tab(self, tab_id: str, skip_prompt: bool = False) -> None:
        idx = next((i for i, t in enumerate(self.tabs) if t.tab_id == tab_id), -1)
        if idx < 0:
            return
        entry = self.tabs[idx]

        # Ask whether to save if modified OR if another tab updated the same file on disk
        if not skip_prompt and entry.tab_type != "new_tab":
            dirty = self.is_tab_dirty(entry)
            stale = self.is_tab_stale_against_disk(entry)
            if dirty or stale:
                if stale and not dirty and entry.source_path:
                    prompt = (
                        f"Файл «{entry.source_path.name}» был обновлён в другой вкладке.\n"
                        f"Сохранить версию из вкладки «{entry.title}» перед закрытием?"
                    )
                else:
                    prompt = f"Сохранить изменения во вкладке «{entry.title}» перед закрытием?"
                ans = messagebox.askyesnocancel("Сохранить файл?", prompt, parent=self)
                if ans is None:
                    return  # Cancelled close
                if ans is True:
                    if not self.save_tab_entry(entry, force_dialog=False):
                        return  # Cancelled save dialog -> keep tab open

        self.tabs.pop(idx)
        if entry.view is not None:
            entry.view.destroy()

        if not self.tabs:
            self.active_tab_id = None
            if not self.detached_windows:
                try:
                    save_session([], 0)
                except Exception:
                    pass
                self.destroy()
                return
            self.open_new_tab_picker()
            return

        if self.active_tab_id == tab_id:
            next_idx = min(idx, len(self.tabs) - 1)
            self.active_tab_id = self.tabs[next_idx].tab_id
        self._render_tab_bar()
        self._sync_active_view()

    def rename_tab(self, tab_id: str) -> None:
        entry = self._get_tab(tab_id)
        if not entry or entry.tab_type == "new_tab":
            return
        new_name = simpledialog.askstring("Переименовать вкладку", "Новое название:", initialvalue=entry.title, parent=self)
        if new_name and new_name.strip():
            entry.title = new_name.strip()
            if entry.view is not None and hasattr(entry.view, "title_var"):
                entry.view.title_var.set(entry.title)
            self._render_tab_bar()

    def duplicate_tab(self, tab_id: str) -> None:
        entry = self._get_tab(tab_id)
        if not entry or entry.view is None:
            return
        model = getattr(entry.view, "model", entry.model)
        if model is None:
            return
        cloned = deserialize_tab(serialize_tab(model))
        cloned.title = f"{cloned.title} (копия)"
        self.open_model_in_new_tab(cloned, activate=True, source_path=None)

    def move_tab(self, tab_id: str, delta: int) -> None:
        idx = next((i for i, t in enumerate(self.tabs) if t.tab_id == tab_id), -1)
        new_idx = idx + delta
        if 0 <= idx < len(self.tabs) and 0 <= new_idx < len(self.tabs):
            self.tabs[idx], self.tabs[new_idx] = self.tabs[new_idx], self.tabs[idx]
            self._render_tab_bar()

    # --- Chrome-style Detach & Re-dock ---

    def detach_tab(self, tab_id: str, x: int, y: int) -> None:
        entry = self._get_tab(tab_id)
        if not entry or entry.tab_type == "new_tab" or entry.view is None:
            return
        latest_model = getattr(entry.view, "model", entry.model)
        if latest_model is None:
            return
        win = DetachedTabWindow(
            self,
            latest_model,
            x,
            y,
            zoom=self.zoom_scale,
            source_path=entry.source_path,
            saved_snapshot=entry.saved_snapshot,
        )
        self.detached_windows.append(win)
        self.close_tab(tab_id, skip_prompt=True)

    def redock_detached_window(
        self,
        win: DetachedTabWindow,
        model: TabModel,
        source_path: Path | None = None,
        saved_snapshot: str = "",
    ) -> None:
        if win in self.detached_windows:
            self.detached_windows.remove(win)
        win.destroy()
        self.open_model_in_new_tab(
            model, activate=True, source_path=source_path, saved_snapshot=saved_snapshot or None
        )
        self.lift()

    # --- Workspace & File I/O ---

    def _collect_all_models(self) -> list[TabModel]:
        models, _, _ = self._collect_all_models_with_active()
        return models

    def _active_model(self) -> TabModel | None:
        t = self._get_tab(self.active_tab_id)
        if not t or t.tab_type == "new_tab" or t.view is None:
            return None
        return getattr(t.view, "model", t.model)

    def open_any_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Открыть Excel (.xlsx) или проект JSON",
            filetypes=[
                ("Excel и проекты QAFrame", "*.xlsx *.qastudio.json *.json"),
                ("Excel Workbook", "*.xlsx"),
                ("QAFrame JSON", "*.qastudio.json *.json"),
                ("Все файлы", "*.*"),
            ],
        )
        if not path:
            return
        if path.lower().endswith(".xlsx"):
            self._import_excel_path(path)
        else:
            self._load_json_path(path)

    def import_excel_dialog(self) -> None:
        path = filedialog.askopenfilename(
            title="Импорт из Excel (.xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if path:
            self._import_excel_path(path)

    def _import_excel_path(self, path: str) -> None:
        try:
            loaded = import_xlsx_to_tabs(path)
            if not loaded:
                messagebox.showwarning("Импорт Excel", "В файле не найдено подходящих таблиц.", parent=self)
                return
            p_obj = Path(path)
            for m in loaded:
                # Each opened tab gets its own independent copy bound to p_obj
                self.open_model_in_new_tab(m, activate=True, source_path=p_obj)
        except Exception as exc:
            messagebox.showerror("Ошибка импорта Excel", str(exc), parent=self)

    def open_json_dialog(self) -> None:
        path = filedialog.askopenfilename(
            title="Открыть проект JSON",
            filetypes=[("QAFrame JSON", "*.qastudio.json *.json")],
        )
        if path:
            self._load_json_path(path)

    def _load_json_path(self, path: str) -> None:
        try:
            loaded = load_workspace_json(path)
            p_obj = Path(path)
            for m in loaded:
                self.open_model_in_new_tab(m, activate=True, source_path=p_obj)
        except Exception as exc:
            messagebox.showerror("Ошибка открытия JSON", str(exc), parent=self)

    def save_workspace_json_dialog(self) -> None:
        models = self._collect_all_models()
        if not models:
            messagebox.showinfo("Сохранение", "Нет открытых рабочих вкладок для сохранения.", parent=self)
            return
        path = filedialog.asksaveasfilename(
            title="Сохранить все вкладки в проект JSON",
            defaultextension=".qastudio.json",
            filetypes=[("QAFrame Project", "*.qastudio.json"), ("JSON", "*.json")],
        )
        if not path:
            return
        try:
            save_workspace_json(models, path)
            self._flash_omnibar(f"✓ Проект ({len(models)} вкл.) сохранён: {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения", str(exc), parent=self)

    def export_all_to_excel(self) -> None:
        models = self._collect_all_models()
        if not models:
            messagebox.showinfo("Экспорт", "Нет открытых рабочих вкладок.", parent=self)
            return
        path = filedialog.asksaveasfilename(
            title="Экспорт всех вкладок в один Excel (.xlsx)",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            export_tabs_to_xlsx(models, path)
            self._flash_omnibar(f"✓ Все вкладки ({len(models)}) экспортированы: {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("Ошибка экспорта", str(exc), parent=self)

    def _save_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Сохранить    Ctrl+S", command=lambda: self.save_active_tab(force_dialog=False))
        m.add_command(label="Сохранить как...    Ctrl+Shift+S", command=lambda: self.save_active_tab(force_dialog=True))
        m.add_separator()
        m.add_command(label="Сохранить все вкладки в проект (.json)", command=self.save_workspace_json_dialog)
        m.add_command(label="Сохранить все вкладки в Excel (.xlsx)", command=self.export_all_to_excel)
        x = self.btn_save.winfo_rootx()
        y = self.btn_save.winfo_rooty() + self.btn_save.winfo_height()
        m.tk_popup(x, y)

    def _export_menu(self) -> None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Текущая вкладка → Excel (.xlsx)", command=self.export_active_to_excel)
        m.add_command(label="Все вкладки → Excel (.xlsx)", command=self.export_all_to_excel)
        m.add_separator()
        m.add_command(label="Текущая вкладка → CSV (.csv)", command=lambda: self._export_active("csv"))
        m.add_command(label="Текущая вкладка → Markdown (.md)", command=lambda: self._export_active("md"))
        m.add_command(label="Текущая вкладка → HTML-отчёт (.html)", command=lambda: self._export_active("html"))
        x = self.btn_export.winfo_rootx()
        y = self.btn_export.winfo_rooty() + self.btn_export.winfo_height()
        m.tk_popup(x, y)

    def export_active_to_excel(self) -> None:
        active = self._get_tab(self.active_tab_id)
        model = self._active_model()
        if not active or not model:
            messagebox.showinfo("Экспорт", "Выберите рабочую вкладку для экспорта в Excel.", parent=self)
            return
        path = filedialog.asksaveasfilename(
            title="Экспорт текущей вкладки в Excel (.xlsx)",
            initialfile=(model.title or "qaframe_tab").strip(),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        self._save_entry_to_path(active, Path(path))

    def _export_active(self, fmt: str) -> None:
        model = self._active_model()
        if not model:
            messagebox.showinfo("Экспорт", "Выберите рабочую вкладку для экспорта.", parent=self)
            return
        ext_map = {"csv": (".csv", "CSV"), "md": (".md", "Markdown"), "html": (".html", "HTML")}
        ext, label = ext_map[fmt]
        path = filedialog.asksaveasfilename(
            title=f"Экспорт в {label}",
            defaultextension=ext,
            filetypes=[(label, f"*{ext}")],
        )
        if not path:
            return
        if fmt == "csv":
            model.export_csv(path)
        elif fmt == "md":
            model.export_markdown(path)
        else:
            model.export_html(path)
        self._flash_omnibar(f"✓ Экспортировано в {label}: {Path(path).name}")

    def show_help(self) -> None:
        win = tk.Toplevel(self)
        win.title(f"Справка — {APP_TITLE} v{APP_VERSION}")
        win.geometry("680x500")
        win.transient(self)
        txt = tk.Text(win, wrap="word", font=("Segoe UI", 10), padx=16, pady=14)
        txt.pack(fill="both", expand=True)
        txt.insert(
            "1.0",
            """QAFRAME — СПРАВКА

1. Вкладки, редактирование и отмена действий:
• «＋» (или Ctrl+T) — открывает новую вкладку (можно открывать сколько угодно новых вкладок).
• Клик по ячейке таблицы — прямой ввод текста; стрелки клавиатуры (↑ ↓ ← →) и Enter — переход между ячейками.
• Отмена и возврат: стрелочки «↶» / «↷» в верхней панели или Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) — работают на RU и EN раскладках.
• ПКМ (правая кнопка мыши) в любом месте таблицы — быстрое добавление строк, параметров, условий и правил.
• Масштаб: Ctrl + колёсико мыши, Ctrl + «+» / «-», Ctrl + 0 (сброс на 100%).

2. Сохранение и работа с одинаковыми файлами:
• Ctrl+S (или «Сохранить») сохраняет уже существующий файл напрямую без выбора пути.
• Ctrl+Shift+S (или «Сохранить как...») позволяет выбрать новый путь или формат.
• Если один и тот же файл открыт в нескольких вкладках, каждая вкладка независима: сохраняется только та, где вы нажали Ctrl+S, а нетронутые остаются без изменений. При закрытии вкладки с изменениями программа спросит, сохранить ли файл.
• Закрытие последней вкладки закрывает программу; закрытие окна с открытыми вкладками сохраняет сессию и восстанавливает её при следующем запуске.
""",
        )
        txt.configure(state="disabled")
        center_window_on_parent(win, self)


def run_app() -> None:
    app = QAStudioApp()
    app.mainloop()
