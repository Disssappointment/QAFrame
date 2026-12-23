"""
Unified Workspace I/O and Session Persistence for QA Test Design Studio.
Supports:
- Automatic session save/restore (%LOCALAPPDATA%/QATestDesignStudio/session.json)
- JSON (.qastudio.json / .json): full multi-tab workspace OR single tab
- Excel (.xlsx): export single tab OR entire multi-tab workspace;
  auto-detecting import from any .xlsx (Decision Table, EP+BVA like 'КЭ ДЗ.xlsx', Pairwise)
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any, Union

from models.decision_table import ACTION_NO, ACTION_YES, DecisionTable
from models.ep_bva import EPBVATable
from models.pairwise import PairwiseTable, PairwiseTestCase
from models.test_cases import META_SHEET_NAME, TestCaseSuite, export_cases_to_xlsx, import_cases_from_xlsx

TabModel = Union[DecisionTable, EPBVATable, PairwiseTable, TestCaseSuite]


def _safe_sheet_name(title: str, existing: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "", title).strip() or "Лист"
    base = cleaned[:28]
    name = base
    idx = 2
    while name in existing:
        name = f"{base[:25]}_{idx}"
        idx += 1
    existing.add(name)
    return name


# ---------------------------------------------------------------------------
# Automatic Session Persistence (Chrome-like restore on reopen)
# ---------------------------------------------------------------------------

def get_session_file_path() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        base = Path(local_app_data) / "QAFrame"
        legacy = Path(local_app_data) / "QATestDesignStudio"
    else:
        base = Path.home() / ".qaframe"
        legacy = Path.home() / ".qa_test_design_studio"
    base.mkdir(parents=True, exist_ok=True)
    # One-time transparent migration of session.json / settings.json from old folder
    for fname in ("session.json", "settings.json"):
        dst = base / fname
        src = legacy / fname
        if not dst.exists() and src.exists():
            try:
                dst.write_bytes(src.read_bytes())
            except Exception:
                pass
    return base / "session.json"


def save_session(
    tabs: list[TabModel],
    active_index: int = 0,
    path: Path | None = None,
    source_paths: list[str | Path | None] | None = None,
) -> None:
    target = path or get_session_file_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    sp_list = [str(sp) if sp else "" for sp in (source_paths or [None] * len(tabs))]
    payload = {
        "format": "qa_test_design_studio_session",
        "version": "2.4",
        "active_index": max(0, min(active_index, len(tabs) - 1)) if tabs else 0,
        "tabs": [serialize_tab(t) for t in tabs],
        "source_paths": sp_list,
    }
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_session_with_paths(path: Path | None = None) -> tuple[list[TabModel], int, list[Path | None]]:
    target = path or get_session_file_path()
    if not target.exists():
        return [], 0, []
    try:
        raw = json.loads(target.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            return [], 0, []
        raw_tabs = raw.get("tabs", [])
        if not isinstance(raw_tabs, list) or not raw_tabs:
            return [], 0, []
        models = [deserialize_tab(item) for item in raw_tabs if isinstance(item, dict)]
        raw_paths = raw.get("source_paths", [])
        paths: list[Path | None] = []
        for i in range(len(models)):
            sp = raw_paths[i] if isinstance(raw_paths, list) and i < len(raw_paths) else ""
            paths.append(Path(sp) if sp else None)
        active_idx = int(raw.get("active_index", 0))
        if not (0 <= active_idx < len(models)):
            active_idx = 0
        return models, active_idx, paths
    except Exception:
        return [], 0, []


def load_session(path: Path | None = None) -> tuple[list[TabModel], int]:
    models, active_idx, _ = load_session_with_paths(path)
    return models, active_idx


# ---------------------------------------------------------------------------
# Persistent User Preferences (%LOCALAPPDATA%/QATestDesignStudio/settings.json)
# ---------------------------------------------------------------------------

def get_settings_file_path() -> Path:
    return get_session_file_path().parent / "settings.json"


def load_user_settings(path: Path | None = None) -> dict[str, Any]:
    target = path or get_settings_file_path()
    if not target.exists():
        return {}
    try:
        raw = json.loads(target.read_text(encoding="utf-8"))
        return raw if isinstance(raw, dict) else {}
    except Exception:
        return {}


def save_user_settings(settings: dict[str, Any], path: Path | None = None) -> None:
    target = path or get_settings_file_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8")


def get_user_setting(key: str, default: Any = None, path: Path | None = None) -> Any:
    return load_user_settings(path).get(key, default)


def set_user_setting(key: str, value: Any, path: Path | None = None) -> None:
    data = load_user_settings(path)
    data[key] = value
    save_user_settings(data, path)


# ---------------------------------------------------------------------------
# Reference File Ownership Tracker (Эталон vs Независимые копии)
# ---------------------------------------------------------------------------

def sanitize_filename_stem(name: str, fallback: str = "QAFrame") -> str:
    """Cleans a tab/suite title into a safe Windows filename stem."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", (name or "").strip())
    cleaned = cleaned.rstrip(". ").strip()
    return cleaned or fallback


def norm_file_path(path: str | Path) -> str:
    try:
        return os.path.normcase(str(Path(path).resolve()))
    except Exception:
        return os.path.normcase(str(Path(path)))


class FileReferenceTracker:
    """Tracks which tab owns the saved reference ('эталон') for a file path.
    Once a tab saves a path, that tab becomes the reference owner; any other tab
    pointing to the same path must use 'Save As' instead of overwriting it.
    """

    def __init__(self) -> None:
        self._owners: dict[str, str] = {}
        self._versions: dict[str, int] = {}

    def mark_saved(self, tab_id: str, path: str | Path) -> int:
        key = norm_file_path(path)
        self._owners[key] = tab_id
        new_ver = self._versions.get(key, 0) + 1
        self._versions[key] = new_ver
        return new_ver

    def is_occupied_by_other(self, tab_id: str, path: str | Path | None) -> bool:
        if path is None:
            return False
        key = norm_file_path(path)
        owner = self._owners.get(key)
        return owner is not None and owner != tab_id

    def get_owner(self, path: str | Path | None) -> str | None:
        if path is None:
            return None
        return self._owners.get(norm_file_path(path))

    def get_version(self, path: str | Path | None) -> int:
        if path is None:
            return 0
        return self._versions.get(norm_file_path(path), 0)

    def is_stale(self, path: str | Path | None, tab_disk_version: int) -> bool:
        if path is None:
            return False
        return self.get_version(path) > tab_disk_version

    def transfer_owner(self, old_tab_id: str, new_tab_id: str) -> None:
        for key, owner in list(self._owners.items()):
            if owner == old_tab_id:
                self._owners[key] = new_tab_id

    def rename_path(self, tab_id: str, old_path: str | Path, new_path: str | Path) -> None:
        old_k = norm_file_path(old_path)
        new_k = norm_file_path(new_path)
        if old_k != new_k and self._owners.get(old_k) == tab_id:
            self._owners.pop(old_k, None)
            self._versions.pop(old_k, None)
        self._owners[new_k] = tab_id


# ---------------------------------------------------------------------------
# JSON Save / Load (Workspace & Single Tab)
# ---------------------------------------------------------------------------

def serialize_tab(tab: TabModel) -> dict[str, Any]:
    data = tab.to_dict()
    if isinstance(tab, DecisionTable):
        data["tab_type"] = "decision_table"
    elif isinstance(tab, EPBVATable):
        data["tab_type"] = "ep_bva"
    elif isinstance(tab, PairwiseTable):
        data["tab_type"] = "pairwise"
    elif isinstance(tab, TestCaseSuite):
        data["tab_type"] = "test_cases"
    return data


def deserialize_tab(data: dict[str, Any]) -> TabModel:
    tab_type = data.get("tab_type")
    if tab_type == "ep_bva" or ("rows" in data and "conditions" not in data):
        return EPBVATable.from_dict(data)
    if tab_type == "test_cases" or "cases" in data:
        return TestCaseSuite.from_dict(data)
    if tab_type == "pairwise" or "parameters" in data:
        return PairwiseTable.from_dict(data)
    return DecisionTable.from_dict(data)


def save_workspace_json(tabs: list[TabModel], path: str | Path) -> None:
    payload = {
        "format": "qa_test_design_studio",
        "version": "2.1",
        "tabs": [serialize_tab(t) for t in tabs],
    }
    Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_workspace_json(path: str | Path) -> list[TabModel]:
    raw = json.loads(Path(path).read_text(encoding="utf-8"))
    if isinstance(raw, dict) and "tabs" in raw and isinstance(raw["tabs"], list):
        return [deserialize_tab(item) for item in raw["tabs"]]
    if isinstance(raw, dict):
        return [deserialize_tab(raw)]
    raise ValueError("Неподдерживаемый формат JSON файла.")


# ---------------------------------------------------------------------------
# Excel (.xlsx) Export (Single Tab & Multi-Tab Workspace)
# ---------------------------------------------------------------------------

def _write_decision_table_sheet(wb: Any, table: DecisionTable, sheet_name: str, existing: set[str]) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ws = wb.create_sheet(sheet_name)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    section_fill = PatternFill("solid", fgColor="E2E8F0")
    yes_fill = PatternFill("solid", fgColor="DCFCE7")
    no_fill = PatternFill("solid", fgColor="FEE2E2")
    dc_fill = PatternFill("solid", fgColor="F1F5F9")
    act_fill = PatternFill("solid", fgColor="DBEAFE")
    na_fill = PatternFill("solid", fgColor="E5E7EB")

    ws["A1"] = table.title
    ws["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="0F172A")
    if table.description:
        ws["A2"] = table.description
        ws["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="475569")

    start_row = 4
    c0 = ws.cell(row=start_row, column=1, value="Условия / Результаты")
    c0.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    c0.fill = header_fill
    c0.border = border

    for idx, r in enumerate(table.rules, start=2):
        c = ws.cell(row=start_row, column=idx, value=f"{r.id} (N/A)" if r.impossible else r.id)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="6B7280" if r.impossible else "FFFFFF")
        c.fill = na_fill if r.impossible else header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")

    row_ptr = start_row + 1
    ws.cell(row=row_ptr, column=1, value="УСЛОВИЯ (Conditions)").font = Font(name="Segoe UI", size=10, bold=True, color="334155")
    for ci in range(1, len(table.rules) + 2):
        ws.cell(row=row_ptr, column=ci).fill = section_fill
        ws.cell(row=row_ptr, column=ci).border = border
    row_ptr += 1

    for cond in table.conditions:
        lbl = ws.cell(row=row_ptr, column=1, value=cond.name)
        lbl.font = Font(name="Segoe UI", size=10)
        lbl.border = border
        for idx, r in enumerate(table.rules, start=2):
            val = r.conditions.get(cond.id, "")
            c = ws.cell(row=row_ptr, column=idx, value=val)
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if r.impossible:
                c.fill = na_fill
            elif val == "Да":
                c.fill = yes_fill
                c.font = Font(name="Segoe UI", size=10, bold=True, color="166534")
            elif val == "Нет":
                c.fill = no_fill
                c.font = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
            elif val == "-":
                c.fill = dc_fill
                c.font = Font(name="Segoe UI", size=10, color="64748B")
        row_ptr += 1

    ws.cell(row=row_ptr, column=1, value="РЕЗУЛЬТАТЫ / ДЕЙСТВИЯ (Actions)").font = Font(name="Segoe UI", size=10, bold=True, color="334155")
    for ci in range(1, len(table.rules) + 2):
        ws.cell(row=row_ptr, column=ci).fill = section_fill
        ws.cell(row=row_ptr, column=ci).border = border
    row_ptr += 1

    for act in table.actions:
        lbl = ws.cell(row=row_ptr, column=1, value=act.name)
        lbl.font = Font(name="Segoe UI", size=10)
        lbl.border = border
        for idx, r in enumerate(table.rules, start=2):
            val = "N/A" if r.impossible else (r.actions.get(act.id, "") or ACTION_NO)
            c = ws.cell(row=row_ptr, column=idx, value=val)
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            if r.impossible:
                c.fill = na_fill
            elif val == ACTION_YES:
                c.fill = act_fill
                c.font = Font(name="Segoe UI", size=11, bold=True, color="1D4ED8")
        row_ptr += 1

    if any(r.comment for r in table.rules):
        lbl = ws.cell(row=row_ptr, column=1, value="Комментарий")
        lbl.font = Font(name="Segoe UI", size=10, italic=True, color="475569")
        lbl.border = border
        for idx, r in enumerate(table.rules, start=2):
            c = ws.cell(row=row_ptr, column=idx, value=r.comment)
            c.border = border

    ws.column_dimensions["A"].width = 38
    for ci in range(2, len(table.rules) + 2):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    tc_sheet = _safe_sheet_name(f"{sheet_name[:20]}_TC", existing)
    ws2 = wb.create_sheet(tc_sheet)
    headers = ["ID", "Правило", "Условия (входные данные)", "Ожидаемый результат", "Комментарий"]
    for ci, h in enumerate(headers, start=1):
        c = ws2.cell(row=1, column=ci, value=h)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r_i, tc in enumerate(table.generate_test_cases(), start=2):
        for ci, v in enumerate([tc["tc_id"], tc["rule_id"], tc["preconditions"], tc["expected_result"], tc["comment"]], start=1):
            c = ws2.cell(row=r_i, column=ci, value=v)
            c.border = border
            c.alignment = Alignment(horizontal="center" if ci <= 2 else "left", vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 10
    ws2.column_dimensions["B"].width = 10
    ws2.column_dimensions["C"].width = 48
    ws2.column_dimensions["D"].width = 40
    ws2.column_dimensions["E"].width = 26


def _write_ep_bva_sheet(wb: Any, table: EPBVATable, sheet_name: str) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws = wb.create_sheet(sheet_name)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    valid_fill = PatternFill("solid", fgColor="DCFCE7")
    invalid_fill = PatternFill("solid", fgColor="FEE2E2")

    headers = [
        "Название класса",
        "Границы класса",
        "Тестовые данные внутри класса",
        "Тестовые значения на границах",
        "Тип класса",
        "Ожидаемый результат",
    ]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    for r_i, row in enumerate(table.rows, start=2):
        vals = [
            row.class_name,
            row.boundaries,
            row.inside_values,
            row.boundary_values,
            "Валидный" if row.is_valid else "Невалидный",
            row.expected_result,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r_i, column=ci, value=v)
            c.font = Font(name="Segoe UI", size=10)
            c.border = border
            c.alignment = Alignment(
                horizontal="left" if ci in (1, 6) else "center",
                vertical="center",
                wrap_text=True,
            )
            if ci == 5:
                c.fill = valid_fill if row.is_valid else invalid_fill
                c.font = Font(name="Segoe UI", size=10, bold=True, color="166534" if row.is_valid else "991B1B")

    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 15
    ws.column_dimensions["F"].width = 34


def _write_pairwise_sheet(wb: Any, table: PairwiseTable, sheet_name: str) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    ws = wb.create_sheet(sheet_name)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")

    stats = table.get_stats()
    ws["A1"] = table.title
    ws["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="0F172A")
    ws["A2"] = (
        f"Попарное тестирование (Pairwise) | Полный перебор: {stats.full_combinations} | "
        f"Тестов: {stats.generated_cases} | Экономия: {stats.savings_percent}% | "
        f"Покрытие пар: {stats.pair_coverage_percent}%"
    )
    ws["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="475569")

    inc_exp = table.include_expected_in_export()
    inc_com = table.include_comment_in_export()
    headers = ["ID"] + [p.name or f"Параметр {i + 1}" for i, p in enumerate(table.parameters)]
    if inc_exp:
        headers.append("Ожидаемый результат")
    if inc_com:
        headers.append("Комментарий")
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_i, tc in enumerate(table.test_cases, start=5):
        vals = [tc.id] + [tc.values.get(p.id, "") for p in table.parameters]
        if inc_exp:
            vals.append(tc.expected_result)
        if inc_com:
            vals.append(tc.comment)
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r_i, column=ci, value=v)
            c.font = Font(name="Segoe UI", size=10, bold=(ci == 1))
            c.border = border
            c.alignment = Alignment(horizontal="center" if ci == 1 else "left", vertical="center", wrap_text=True)
            if r_i % 2 == 0:
                c.fill = zebra_fill

    ws.column_dimensions["A"].width = 10
    for ci in range(2, len(table.parameters) + 2):
        ws.column_dimensions[get_column_letter(ci)].width = 20
    extra_col = len(table.parameters) + 2
    if inc_exp:
        ws.column_dimensions[get_column_letter(extra_col)].width = 30
        extra_col += 1
    if inc_com:
        ws.column_dimensions[get_column_letter(extra_col)].width = 24


def _write_test_cases_summary_sheet(wb: Any, suite: TestCaseSuite, sheet_name: str) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws = wb.create_sheet(sheet_name)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    headers = ["ID", "Название", "Приоритет", "Статус", "Вид тестирования", "Теги", "Шаги", "Ожидаемый результат"]
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r_i, tc in enumerate(suite.cases, start=2):
        steps_txt = "\n".join(
            f"{i + 1}. {s.get('action', '')}" + (f" -> {s.get('expected', '')}" if s.get("expected") else "")
            for i, s in enumerate(tc.get("steps") or [])
            if any(s.get(k) for k in ("action", "data", "expected"))
        )
        vals = [
            tc.get("id", ""),
            tc.get("title", ""),
            tc.get("priority", ""),
            tc.get("status", ""),
            tc.get("test_type", ""),
            tc.get("tags", ""),
            steps_txt,
            tc.get("expected_result", ""),
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r_i, column=ci, value=v)
            c.font = Font(name="Segoe UI", size=10)
            c.border = border
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for col_l, width in [("A", 12), ("B", 34), ("C", 13), ("D", 16), ("E", 24), ("F", 20), ("G", 44), ("H", 34)]:
        ws.column_dimensions[col_l].width = width


def export_tabs_to_xlsx(tabs: list[TabModel], path: str | Path) -> None:
    # Single TestCaseSuite tab -> export in native QA Test Case Studio v2.0 format (100% compatible + _meta sheet)
    if len(tabs) == 1 and isinstance(tabs[0], TestCaseSuite):
        export_cases_to_xlsx(tabs[0].cases, str(path), all_tags=tabs[0].all_tags)
        return

    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    existing: set[str] = set()

    for tab in tabs:
        sheet_name = _safe_sheet_name(tab.title, existing)
        if isinstance(tab, DecisionTable):
            _write_decision_table_sheet(wb, tab, sheet_name, existing)
        elif isinstance(tab, EPBVATable):
            _write_ep_bva_sheet(wb, tab, sheet_name)
        elif isinstance(tab, PairwiseTable):
            _write_pairwise_sheet(wb, tab, sheet_name)
        elif isinstance(tab, TestCaseSuite):
            _write_test_cases_summary_sheet(wb, tab, sheet_name)

    wb.save(path)


# ---------------------------------------------------------------------------
# Excel (.xlsx) Auto-Detecting Import
# ---------------------------------------------------------------------------

def _cell_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and abs(val - round(val)) < 1e-9:
        return str(int(round(val)))
    return str(val).strip()


def _parse_ep_bva_sheet(ws: Any, sheet_name: str, header_row: int) -> EPBVATable:
    headers = [_cell_str(ws.cell(header_row, c).value).lower() for c in range(1, ws.max_column + 1)]
    col_name = next((i + 1 for i, h in enumerate(headers) if "название" in h or "класс" in h), 1)
    col_bounds = next((i + 1 for i, h in enumerate(headers) if "границы" in h), 2)
    col_inside = next((i + 1 for i, h in enumerate(headers) if "внутри" in h), 3)
    col_bva = next((i + 1 for i, h in enumerate(headers) if "на границах" in h or "граничн" in h), 4)
    col_type = next((i + 1 for i, h in enumerate(headers) if "тип" in h), None)
    col_exp = next((i + 1 for i, h in enumerate(headers) if "ожидаем" in h or "результат" in h), None)

    title = sheet_name if sheet_name.lower() != "sheet1" else "Импорт КЭ + ГЗ"
    table = EPBVATable(title=title, description=f"Импортировано из листа «{sheet_name}»")

    for r in range(header_row + 1, ws.max_row + 1):
        name = _cell_str(ws.cell(r, col_name).value)
        bounds = _cell_str(ws.cell(r, col_bounds).value) if col_bounds <= ws.max_column else ""
        inside = _cell_str(ws.cell(r, col_inside).value) if col_inside <= ws.max_column else ""
        bva = _cell_str(ws.cell(r, col_bva).value) if col_bva <= ws.max_column else ""
        if not any([name, bounds, inside, bva]):
            continue

        if col_type:
            t_str = _cell_str(ws.cell(r, col_type).value).lower()
            is_valid = "невал" not in t_str and "invalid" not in t_str
        else:
            low = name.lower()
            is_valid = ("валид" in low and "невалид" not in low) and not any(
                w in low for w in ("пуст", "более", "менее", "ошибк", "меньше", "больше")
            )

        exp = _cell_str(ws.cell(r, col_exp).value) if col_exp else ""
        table.add_row(name, bounds, inside, bva, is_valid=is_valid, expected_result=exp)

    return table


def _parse_decision_table_sheet(ws: Any, sheet_name: str, header_row: int) -> DecisionTable:
    title = _cell_str(ws.cell(1, 1).value) or sheet_name
    desc = _cell_str(ws.cell(2, 1).value) if header_row > 2 else ""
    table = DecisionTable(title=title, description=desc)

    rule_headers: list[tuple[int, str, bool]] = []
    for c in range(2, ws.max_column + 1):
        h = _cell_str(ws.cell(header_row, c).value)
        if h:
            is_na = "(n/a)" in h.lower()
            rule_headers.append((c, h.replace("(N/A)", "").strip(), is_na))

    section = "conditions"
    cond_rows: list[tuple[str, list[str]]] = []
    act_rows: list[tuple[str, list[str]]] = []
    comments: list[str] = [""] * len(rule_headers)

    for r in range(header_row + 1, ws.max_row + 1):
        lbl = _cell_str(ws.cell(r, 1).value)
        if not lbl:
            continue
        low = lbl.lower()
        if "условия" in low and "conditions" in low:
            section = "conditions"
            continue
        if ("результаты" in low or "действия" in low) and "actions" in low:
            section = "actions"
            continue
        if low == "комментарий":
            comments = [_cell_str(ws.cell(r, col_i).value) for col_i, _, _ in rule_headers]
            continue

        vals = [_cell_str(ws.cell(r, col_i).value) for col_i, _, _ in rule_headers]
        if section == "conditions":
            cond_rows.append((lbl, vals))
        else:
            act_rows.append((lbl, vals))

    cond_objs = []
    for cname, vals in cond_rows:
        non_dc = sorted({v for v in vals if v and v != "-"})
        is_limited = set(non_dc).issubset({"Да", "Нет"})
        c_obj = table.add_condition(cname, "limited" if is_limited else "extended", non_dc or ["Да", "Нет"])
        cond_objs.append((c_obj, vals))

    act_objs = []
    for aname, vals in act_rows:
        non_empty = {v for v in vals if v and v not in ("—", "-", "N/A")}
        is_limited = non_empty.issubset({ACTION_YES})
        a_obj = table.add_action(aname, "limited" if is_limited else "extended")
        act_objs.append((a_obj, vals))

    for idx, (_col_i, _rid, is_na) in enumerate(rule_headers):
        cmap = {c_obj.id: (vals[idx] or "Да") for c_obj, vals in cond_objs}
        amap = {
            a_obj.id: (ACTION_NO if is_na else (vals[idx] or ACTION_NO))
            for a_obj, vals in act_objs
        }
        table.add_rule(conditions=cmap, actions=amap, impossible=is_na, comment=comments[idx] if idx < len(comments) else "")

    return table


def _parse_pairwise_sheet(ws: Any, sheet_name: str, header_row: int) -> PairwiseTable:
    title = _cell_str(ws.cell(1, 1).value) if header_row > 1 else sheet_name
    table = PairwiseTable(title=title or sheet_name, description=f"Импортировано из листа «{sheet_name}»")

    headers = [_cell_str(ws.cell(header_row, c).value) for c in range(1, ws.max_column + 1)]
    id_col = next((i + 1 for i, h in enumerate(headers) if h.lower() == "id"), 1)
    exp_col = next((i + 1 for i, h in enumerate(headers) if "ожидаем" in h.lower()), None)
    com_col = next((i + 1 for i, h in enumerate(headers) if "комментар" in h.lower()), None)

    param_cols = [
        (i + 1, h)
        for i, h in enumerate(headers)
        if h and (i + 1) not in (id_col, exp_col, com_col)
    ]

    param_values: dict[int, list[str]] = {ci: [] for ci, _ in param_cols}
    raw_rows: list[tuple[str, dict[int, str], str, str]] = []

    for r in range(header_row + 1, ws.max_row + 1):
        row_vals = {ci: _cell_str(ws.cell(r, ci).value) for ci, _ in param_cols}
        if not any(row_vals.values()):
            continue
        rid = _cell_str(ws.cell(r, id_col).value) or f"PW-{len(raw_rows) + 1:02d}"
        exp = _cell_str(ws.cell(r, exp_col).value) if exp_col else ""
        com = _cell_str(ws.cell(r, com_col).value) if com_col else ""
        for ci, v in row_vals.items():
            if v and v not in param_values[ci]:
                param_values[ci].append(v)
        raw_rows.append((rid, row_vals, exp, com))

    col_to_param_id: dict[int, str] = {}
    for ci, pname in param_cols:
        p = table.add_parameter(pname, param_values[ci] or ["Значение 1"])
        col_to_param_id[ci] = p.id

    for rid, row_vals, exp, com in raw_rows:
        table.test_cases.append(
            PairwiseTestCase(
                id=rid,
                values={col_to_param_id[ci]: v for ci, v in row_vals.items()},
                expected_result=exp,
                comment=com,
            )
        )
    table.show_expected_result = bool(exp_col and any(tc.expected_result for tc in table.test_cases))
    table.show_comment = bool(com_col and any(tc.comment for tc in table.test_cases))
    return table


def _is_test_case_studio_workbook(wb: Any) -> bool:
    if META_SHEET_NAME in wb.sheetnames:
        return True
    for name in wb.sheetnames:
        ws = wb[name]
        if ws.max_row < 1:
            continue
        first_row = " ".join(_cell_str(ws.cell(1, c).value).lower() for c in range(1, min(14, ws.max_column + 1)))
        if ("тест-кейс" in first_row or "подготовка" in first_row or "шаги" in first_row) and (
            "ожидаемый результат" in first_row or "атрибуты" in first_row or "приоритет" in first_row
        ):
            return True
    return False


def import_xlsx_to_tabs(path: str | Path) -> list[TabModel]:
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    if _is_test_case_studio_workbook(wb):
        cases, meta = import_cases_from_xlsx(str(path), return_meta=True)
        all_tags = meta.get("all_tags", []) if isinstance(meta, dict) else []
        suite = TestCaseSuite(
            title=Path(path).stem or "Набор тест-кейсов",
            cases=cases,
            all_tags=all_tags,
            active_uid=cases[0]["uid"] if cases else None,
        )
        suite.collect_all_tags()
        return [suite]

    tabs: list[TabModel] = []

    for name in wb.sheetnames:
        if name.endswith("_TC") or name.lower() == "тест-кейсы":
            continue
        ws = wb[name]
        if ws.max_row < 1:
            continue

        detected_type = None
        detected_header_row = 1

        for r in range(1, min(7, ws.max_row + 1)):
            row_texts = [_cell_str(ws.cell(r, c).value).lower() for c in range(1, min(15, ws.max_column + 1))]
            joined = " ".join(row_texts)
            if "название класса" in joined or "границы класса" in joined:
                detected_type = "ep_bva"
                detected_header_row = r
                break
            if "условия / результаты" in joined or "условия и результаты" in joined:
                detected_type = "decision_table"
                detected_header_row = r
                break
            if row_texts and row_texts[0] == "id" and any(row_texts[1:]):
                detected_type = "pairwise"
                detected_header_row = r
                break

        if detected_type == "ep_bva":
            tabs.append(_parse_ep_bva_sheet(ws, name, detected_header_row))
        elif detected_type == "decision_table":
            tabs.append(_parse_decision_table_sheet(ws, name, detected_header_row))
        elif detected_type == "pairwise":
            tabs.append(_parse_pairwise_sheet(ws, name, detected_header_row))
        else:
            if ws.max_column <= 6:
                tabs.append(_parse_ep_bva_sheet(ws, name, 1))
            else:
                tabs.append(_parse_pairwise_sheet(ws, name, 1))

    return tabs
