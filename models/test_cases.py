"""
Test Case Suite model, constants (38 testing types, priorities, statuses, templates),
and Excel (.xlsx) import/export compatible with QA Test Case Studio v2.0.
"""

from __future__ import annotations

import copy
from datetime import datetime
import openpyxl
import json
import math
import os
import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HAS_OPENPYXL = True
APP_VERSION = "3.0.0"

META_SHEET_NAME = "_qa_studio_meta"

PRIORITIES = ["", "Critical", "High", "Medium", "Low"]
PRIORITY_ORDER = {"Critical": 0, "High": 1, "Medium": 2, "Low": 3, "": 4}
SEVERITIES = ["", "Blocker", "Critical", "Major", "Minor", "Trivial"]

# Классификация видов, методов, подходов и уровней тестирования (по методическому пособию QA / ISTQB)
# Формат: «Русское название (English Name)»
TEST_TYPE_GROUPS_LEFT = [
    (
        "1. По запуску кода (By Code Execution)",
        [
            "Статическое (Static)",
            "Динамическое (Dynamic)",
        ],
    ),
    (
        "2. Методы по доступу к коду (Testing Methods)",
        [
            "Чёрный ящик (Black Box)",
            "Серый ящик (Grey Box)",
            "Белый ящик (White Box)",
        ],
    ),
    (
        "3. По степени формализации (Approaches)",
        [
            "Сценарное (Scripted)",
            "Исследовательское (Exploratory)",
            "Свободное / Интуитивное (Ad-hoc)",
        ],
    ),
    (
        "4. По характеру сценариев (By Scenario Type)",
        [
            "Позитивное (Positive)",
            "Негативное (Negative)",
            "Граничные значения (Boundary Value Analysis)",
        ],
    ),
    (
        "5. По глубине проверки сборки и изменениям (Build & Change)",
        [
            "Дымовое (Smoke)",
            "Критического пути (Critical Path)",
            "Расширенное (Extended)",
            "Санитарное (Sanity)",
            "Повторное / Подтверждающее (Re-testing / Confirmation)",
            "Регрессионное (Regression)",
        ],
    ),
]

TEST_TYPE_GROUPS_RIGHT = [
    (
        "6. Функциональное тестирование (Functional)",
        [
            "Функциональное (Functional)",
            "Тестирование API (API Testing)",
        ],
    ),
    (
        "7. Нефункциональное: производительность и надёжность",
        [
            "Производительности (Performance)",
            "Нагрузочное (Load)",
            "Стресс-тестирование (Stress)",
            "Всплесковое (Spike)",
            "Надёжности и стабильности (Reliability)",
            "Восстановление после сбоев (Recovery)",
        ],
    ),
    (
        "8. Нефункциональное: совместимость и среда",
        [
            "Совместимости (Compatibility)",
            "Кроссбраузерное (Cross-Browser)",
            "Кроссплатформенное / Мобильное (Cross-Platform / Mobile)",
            "Конфигурационное (Configuration)",
            "Локализации и интернационализации (L10n / i18n)",
        ],
    ),
    (
        "9. Нефункциональное: развёртывание, безопасность, UI/UX",
        [
            "Инсталляционное (Installation)",
            "Безопасности (Security)",
            "Соответствия / Нормативное (Compliance)",
            "Удобства использования / UI/UX (Usability)",
        ],
    ),
    (
        "10. Уровни тестирования (Test Levels)",
        [
            "Модульное (Unit / Component)",
            "Интеграционное (Integration)",
            "Системное (System / E2E)",
            "Приёмочное (Acceptance / UAT)",
        ],
    ),
]

TEST_TYPE_OPTIONS = [
    item
    for _g_title, g_items in (TEST_TYPE_GROUPS_LEFT + TEST_TYPE_GROUPS_RIGHT)
    for item in g_items
]
TEST_TYPES = [""] + TEST_TYPE_OPTIONS

STATUSES = [
    "",
    "Черновик",
    "Готов к проверке",
    "Утверждён",
    "Passed",
    "Failed",
    "Blocked",
    "Skipped",
]
AUTOMATION_OPTIONS = [
    "",
    "Ручной",
    "Автоматизирован",
    "Кандидат на автоматизацию",
]

SORT_OPTIONS = [
    "Порядок добавления",
    "ID (А → Я)",
    "Приоритет (Critical → Low)",
    "Статус",
    "Название (А → Я)",
]

DEFAULT_TEMPLATES = [
    {
        "name": "Проверка UI-формы (базовый)",
        "data": {
            "priority": "High",
            "severity": "Major",
            "type": "Функциональное (Functional), Позитивное (Positive)",
            "status": "Черновик",
            "automation": "Ручной",
            "tags": "ui, form",
            "preconditions": "1. Пользователь авторизован в системе.\n2. Открыта целевая страница с формой.",
            "testData": "Валидные тестовые данные для обязательных полей.",
            "steps": [
                {"action": "Заполнить все обязательные поля валидными значениями", "expected": "Ошибок валидации не отображается"},
                {"action": "Нажать кнопку отправки формы", "expected": "Запрос отправлен (HTTP 200/201), показано сообщение об успехе"},
            ],
            "expectedResult": "Данные сохранены в системе и отображаются корректно после перезагрузки страницы.",
            "actualResult": "",
            "postconditions": "",
            "comments": "",
            "showExpected": True,
            "showActual": True,
            "showPostconditions": False,
            "showComments": False,
        },
    },
    {
        "name": "Проверка API-запроса",
        "data": {
            "priority": "High",
            "severity": "Critical",
            "type": "Тестирование API (API Testing), Серый ящик (Grey Box)",
            "status": "Черновик",
            "automation": "Кандидат на автоматизацию",
            "tags": "api, backend",
            "preconditions": "Получен валидный токен авторизации (Bearer Token).",
            "testData": "Endpoint: POST /api/v1/...\nHeaders: Authorization, Content-Type: application/json",
            "steps": [
                {"action": "Отправить запрос с валидным JSON-телом", "expected": "Статус-код 200 OK / 201 Created; структура JSON соответствует Swagger"},
                {"action": "Проверить запись в БД / повторный GET-запрос", "expected": "Сущность сохранена корректно, поля совпадают"},
            ],
            "expectedResult": "API возвращает ожидаемый статус-код и валидный payload без ошибок 5xx.",
            "actualResult": "",
            "postconditions": "",
            "comments": "",
            "showExpected": True,
            "showActual": True,
            "showPostconditions": False,
            "showComments": False,
        },
    },
]

DEFAULT_CASES = [
    {
        "uid": "sample-1",
        "id": "TC-001",
        "title": "Успешная авторизация пользователя с валидными данными",
        "project": "Личный кабинет",
        "module": "Авторизация",
        "requirement": "AUTH-101",
        "priority": "Critical",
        "severity": "Blocker",
        "type": "Дымовое (Smoke), Позитивное (Positive)",
        "status": "Утверждён",
        "environment": "Web (Chrome 130, Desktop), Stage",
        "automation": "Автоматизирован",
        "author": "Анна QA",
        "assignee": "Анна QA",
        "tags": "smoke, auth, positive",
        "preconditions": "1. Пользователь зарегистрирован и подтвердил email.\n2. Открыта страница /login.",
        "testData": "Email: user@example.com\nПароль: StrongPass123!",
        "steps": [
            {
                "action": 'Ввести валидный email в поле "Email"',
                "expected": "Поле принимает значение, ошибок валидации нет",
            },
            {
                "action": 'Ввести валидный пароль в поле "Пароль"',
                "expected": "Символы пароля маскируются точками",
            },
            {
                "action": 'Нажать кнопку "Войти"',
                "expected": "Происходит редирект на /dashboard, отображается приветствие",
            },
        ],
        "expectedResult": "Пользователь авторизован в системе, создана активная сессия.",
        "actualResult": "",
        "postconditions": "",
        "comments": "",
        "showExpected": True,
        "showActual": True,
        "showPostconditions": False,
        "showComments": False,
        "updatedAt": "2026-12-14 10:30",
    },
    {
        "uid": "sample-2",
        "id": "TC-002",
        "title": "Отображение ошибки при вводе неверного пароля",
        "project": "Личный кабинет",
        "module": "Авторизация",
        "requirement": "AUTH-102",
        "priority": "High",
        "severity": "Major",
        "type": "Негативное (Negative), Функциональное (Functional)",
        "status": "Готов к проверке",
        "environment": "Web (Chrome 130, Desktop), Stage",
        "automation": "Кандидат на автоматизацию",
        "author": "Анна QA",
        "assignee": "Иван QA",
        "tags": "auth, negative, validation",
        "preconditions": "Открыта страница входа /login.",
        "testData": "Email: user@example.com\nПароль: WrongPassword000",
        "steps": [
            {
                "action": 'Ввести зарегистрированный email в поле "Email"',
                "expected": "Email отображается в поле",
            },
            {
                "action": 'Ввести неверный пароль в поле "Пароль"',
                "expected": "Пароль введён",
            },
            {
                "action": 'Нажать кнопку "Войти"',
                "expected": 'Пользователь остаётся на /login; показано сообщение "Неверный email или пароль"',
            },
        ],
        "expectedResult": "Вход запрещён, отображено понятное сообщение об ошибке без раскрытия деталей.",
        "actualResult": "",
        "postconditions": "Нет",
        "comments": "Проверить также ограничение попыток входа (rate limit).",
        "showExpected": True,
        "showActual": True,
        "showPostconditions": True,
        "showComments": True,
        "updatedAt": "2026-12-14 10:45",
    },
]

COMPACT_COLUMNS = [
    ("id", "ID", 11),
    ("title", "Название", 30),
    ("_prep_col", "Предусловия и данные", 30),
    ("_step_num", "№", 6),
    ("_step_action", "Шаг (Действие)", 38),
    ("_step_expected", "Ожидаемый результат шага", 38),
    ("expectedResult", "Общий ожидаемый результат", 30),
    ("actualResult", "Фактический результат", 30),
    ("_attr_col", "Атрибуты", 26),
    ("_meta_col", "Детали проекта", 28),
]

PREP_FIELDS = [
    ("Предусловия", "preconditions"),
    ("Тестовые данные", "testData"),
]
RESULT_FIELDS = [
    ("Ожидаемый результат", "expectedResult"),
    ("Фактический результат", "actualResult"),
    ("Постусловия", "postconditions"),
]
ATTR_FIELDS = [
    ("Статус", "status"),
    ("Приоритет", "priority"),
    ("Серьёзность", "severity"),
    ("Вид", "type"),
    ("Автоматизация", "automation"),
]
ATTR_FIELDS_IMPORT = ATTR_FIELDS + [("Тип", "type")]
META_FIELDS = [
    ("Постусловия", "postconditions"),
    ("Проект", "project"),
    ("Модуль", "module"),
    ("Требование", "requirement"),
    ("Окружение", "environment"),
    ("Автор", "author"),
    ("Исполнитель", "assignee"),
    ("Теги", "tags"),
    ("Комментарии", "comments"),
    ("Обновлён", "updatedAt"),
]

HEADER_TO_KEY = {
    "id": "id",
    "название": "title",
    "предусловия и данные": "_prep_col",
    "№": "_step_num",
    "№ шага": "_step_num",
    "шаг (действие)": "_step_action",
    "действие (action)": "_step_action",
    "ожидаемый результат шага": "_step_expected",
    "ожидаемый результат шага (expected result)": "_step_expected",
    "общий ожидаемый результат": "expectedResult",
    "ожидаемый результат": "expectedResult",
    "фактический результат": "actualResult",
    "фактический результат (actual result)": "actualResult",
    "итог и факт. результат": "_result_block",
    "атрибуты": "_attr_col",
    "детали проекта": "_meta_col",
    "предусловия": "preconditions",
    "тестовые данные": "testData",
    "постусловия": "postconditions",
    "статус": "status",
    "приоритет": "priority",
    "серьёзность": "severity",
    "тип тестирования": "type",
    "вид тестирования": "type",
    "модуль": "module",
    "проект": "project",
    "требование / jira": "requirement",
    "окружение": "environment",
    "автоматизация": "automation",
    "автор": "author",
    "исполнитель": "assignee",
    "теги": "tags",
    "комментарии": "comments",
    "обновлён": "updatedAt",
    "шаги и ожидаемый результат": "_legacy_steps",
}


def now_formatted() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")



def increment_case_id(selected_id: str, existing_ids: list[str] | set[str] = ()) -> str:
    """Increment the trailing number of a selected test-case ID by 1, skipping
    already-existing IDs in the suite while preserving zero-padding width.
    Examples:
        TC-001 (existing: TC-001) -> TC-002
        TC-001 (existing: TC-001, TC-002) -> TC-003
        AUTH-09 -> AUTH-10
        LOGIN -> LOGIN-2
    """
    raw = str(selected_id or "").strip()
    if not raw:
        return ""
    used = {str(x).strip() for x in existing_ids if str(x).strip()}
    m = re.match(r"^(.*?)(\d+)$", raw)
    if m:
        prefix, num_str = m.group(1), m.group(2)
        width = len(num_str)
        n = int(num_str) + 1
        while True:
            cand = f"{prefix}{n:0{width}d}"
            if cand not in used:
                return cand
            n += 1
    n = 2
    while True:
        cand = f"{raw}-{n}"
        if cand not in used:
            return cand
        n += 1


def parse_csv_items(text: str) -> list:
    """Разбивает строку через запятую на список уникальных непустых значений с сохранением порядка."""
    seen = set()
    result = []
    for part in (text or "").split(","):
        cleaned = part.strip()
        if cleaned and cleaned not in seen:
            seen.add(cleaned)
            result.append(cleaned)
    return result


def compute_run_stats(cases: list) -> dict:
    """Подсчитывает статистику прогона для списка тест-кейсов."""
    total = len(cases)
    passed = sum(1 for c in cases if c.get("status") == "Passed")
    failed = sum(1 for c in cases if c.get("status") == "Failed")
    blocked = sum(1 for c in cases if c.get("status") == "Blocked")
    skipped = sum(1 for c in cases if c.get("status") == "Skipped")
    executed = passed + failed + blocked + skipped
    remaining = max(0, total - executed)
    pass_rate = int(round((passed / total) * 100)) if total else 0
    return {
        "total": total,
        "passed": passed,
        "failed": failed,
        "blocked": blocked,
        "skipped": skipped,
        "executed": executed,
        "remaining": remaining,
        "pass_rate": pass_rate,
    }


def _effective_tc_for_export(tc: dict) -> dict:
    """Возвращает копию тест-кейса, в которой скрытые поля 5-го блока очищены для видимых листов Excel."""
    eff = dict(tc)
    if not tc.get("showExpected", True):
        eff["expectedResult"] = ""
    if not tc.get("showActual", True):
        eff["actualResult"] = ""
    if not tc.get("showPostconditions", True):
        eff["postconditions"] = ""
    if not tc.get("showComments", True):
        eff["comments"] = ""
    return eff


def _build_kv_items(tc: dict, field_spec: list) -> list:
    items = []
    for label, key in field_spec:
        val = (tc.get(key) or "").strip()
        if not val:
            continue
        text = f"{label}:\n{val}" if "\n" in val else f"{label}: {val}"
        items.append((key, text))
    return items


def _parse_kv_block(text: str, field_spec: list) -> dict:
    result = {}
    if not text:
        return result
    label_to_key = {label.lower(): key for label, key in field_spec}
    labels_sorted = sorted(label_to_key.keys(), key=len, reverse=True)

    current_key = None
    buffer = []

    for line in text.splitlines():
        matched_key = None
        matched_rest = ""
        low = line.lower()
        for lbl in labels_sorted:
            prefix = lbl + ":"
            if low.startswith(prefix):
                matched_key = label_to_key[lbl]
                matched_rest = line[len(prefix):].strip()
                break

        if matched_key is not None:
            if current_key is not None:
                result[current_key] = "\n".join(buffer).strip()
            current_key = matched_key
            buffer = [matched_rest] if matched_rest else []
        else:
            if current_key is not None:
                buffer.append(line)

    if current_key is not None:
        result[current_key] = "\n".join(buffer).strip()
    return result


def _estimate_lines(text: str, col_width: int) -> int:
    if not text:
        return 1
    usable = max(8, col_width - 2)
    return sum(max(1, (len(line) // usable) + 1) for line in str(text).split("\n"))


def _distribute_spans(start_row: int, block_rows: int, count: int) -> list:
    if count <= 0:
        return []
    base = block_rows // count
    rem = block_rows % count
    spans = []
    r = start_row
    for i in range(count):
        span = base + (1 if i < rem else 0)
        spans.append((r, r + span - 1))
        r += span
    return spans


def export_cases_to_xlsx(cases: list, filepath: str, all_tags: list = None) -> None:
    """Экспортирует тест-кейсы в Excel (.xlsx) с 2 видимыми листами + скрытым служебным листом метаданных."""
    if not HAS_OPENPYXL:
        raise RuntimeError(
            "Библиотека openpyxl не установлена. Выполните: pip install openpyxl"
        )
    if not cases:
        raise ValueError("Нет тест-кейсов для экспорта.")

    wb = openpyxl.Workbook()
    try:
        header_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10, color="1E293B")
        bold_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

        priority_fills = {
            "Critical": PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
            "High": PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
            "Medium": PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid"),
            "Low": PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"),
        }
        status_fills = {
            "Passed": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
            "Утверждён": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
            "Failed": PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
            "Blocked": PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
            "Готов к проверке": PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid"),
        }

        thin_side = Side(border_style="thin", color="CBD5E1")
        case_sep_side = Side(border_style="medium", color="64748B")
        border_regular = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_body = Alignment(horizontal="left", vertical="top", wrap_text=True)
        align_center = Alignment(horizontal="center", vertical="top", wrap_text=True)

        ws1 = wb.active
        ws1.title = "Тест-кейсы"
        ws1.freeze_panes = "C2"

        ws1.row_dimensions[1].height = 30
        col_widths = {}
        col_indices = {}
        for col_idx, (key, title, width) in enumerate(COMPACT_COLUMNS, start=1):
            cell = ws1.cell(row=1, column=col_idx, value=title)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = align_header
            cell.border = border_regular
            ws1.column_dimensions[get_column_letter(col_idx)].width = width
            col_widths[key] = width
            col_indices[key] = col_idx

        def write_span_cell(col_idx: int, r0: int, r1: int, end_row: int, value, font, alignment, fill=None):
            ws1.cell(row=r0, column=col_idx, value=value)
            for r in range(r0, r1 + 1):
                c = ws1.cell(row=r, column=col_idx)
                c.font = font
                c.alignment = alignment
                if fill is not None:
                    c.fill = fill
                top_b = thin_side if r == r0 else None
                if r == r1:
                    bot_b = case_sep_side if r1 == end_row else thin_side
                else:
                    bot_b = None
                c.border = Border(left=thin_side, right=thin_side, top=top_b, bottom=bot_b)
            if r1 > r0:
                ws1.merge_cells(start_row=r0, start_column=col_idx, end_row=r1, end_column=col_idx)

        current_row = 2
        for tc_idx, raw_tc in enumerate(cases):
            tc = _effective_tc_for_export(raw_tc)
            steps = tc.get("steps") or [{"action": "", "expected": ""}]
            prep_items = _build_kv_items(tc, PREP_FIELDS)
            attr_items = _build_kv_items(tc, ATTR_FIELDS)
            meta_items = _build_kv_items(tc, META_FIELDS)

            block_rows = max(len(steps), len(prep_items), len(attr_items), len(meta_items), 1)
            start_row = current_row
            end_row = start_row + block_rows - 1
            base_fill = zebra_fill if (tc_idx % 2 == 1) else None

            stat_val = tc.get("status", "")
            prio_val = tc.get("priority", "")
            height_reqs = []

            for key in ("id", "title", "expectedResult", "actualResult"):
                val = tc.get(key, "")
                c_idx = col_indices[key]
                write_span_cell(
                    c_idx, start_row, end_row, end_row, val,
                    bold_font if key == "id" else body_font,
                    align_center if key == "id" else align_body,
                    fill=base_fill,
                )
                if val:
                    height_reqs.append((start_row, end_row, _estimate_lines(val, col_widths[key]) * 15 + 8))

            c_prep = col_indices["_prep_col"]
            if prep_items:
                for (r0, r1), (_k, txt) in zip(_distribute_spans(start_row, block_rows, len(prep_items)), prep_items):
                    write_span_cell(c_prep, r0, r1, end_row, txt, body_font, align_body, fill=base_fill)
                    height_reqs.append((r0, r1, _estimate_lines(txt, col_widths["_prep_col"]) * 15 + 8))
            else:
                write_span_cell(c_prep, start_row, end_row, end_row, "", body_font, align_body, fill=base_fill)

            c_num = col_indices["_step_num"]
            c_act = col_indices["_step_action"]
            c_exp = col_indices["_step_expected"]
            for step_idx, ((r0, r1), step) in enumerate(zip(_distribute_spans(start_row, block_rows, len(steps)), steps), start=1):
                act_txt = (step.get("action") or "").strip()
                exp_txt = (step.get("expected") or "").strip()
                write_span_cell(c_num, r0, r1, end_row, step_idx, bold_font, align_center, fill=base_fill)
                write_span_cell(c_act, r0, r1, end_row, act_txt, body_font, align_body, fill=base_fill)
                write_span_cell(c_exp, r0, r1, end_row, exp_txt, body_font, align_body, fill=base_fill)
                step_lines = max(
                    _estimate_lines(act_txt, col_widths["_step_action"]),
                    _estimate_lines(exp_txt, col_widths["_step_expected"]),
                )
                height_reqs.append((r0, r1, step_lines * 15 + 8))

            c_attr = col_indices["_attr_col"]
            if attr_items:
                for (r0, r1), (item_key, txt) in zip(_distribute_spans(start_row, block_rows, len(attr_items)), attr_items):
                    cell_fill = base_fill
                    if item_key == "status" and stat_val in status_fills:
                        cell_fill = status_fills[stat_val]
                    elif item_key == "priority" and prio_val in priority_fills:
                        cell_fill = priority_fills[prio_val]
                    write_span_cell(c_attr, r0, r1, end_row, txt, body_font, align_body, fill=cell_fill)
                    height_reqs.append((r0, r1, _estimate_lines(txt, col_widths["_attr_col"]) * 15 + 8))
            else:
                write_span_cell(c_attr, start_row, end_row, end_row, "", body_font, align_body, fill=base_fill)

            c_meta = col_indices["_meta_col"]
            if meta_items:
                for (r0, r1), (_k, txt) in zip(_distribute_spans(start_row, block_rows, len(meta_items)), meta_items):
                    write_span_cell(c_meta, r0, r1, end_row, txt, body_font, align_body, fill=base_fill)
                    height_reqs.append((r0, r1, _estimate_lines(txt, col_widths["_meta_col"]) * 15 + 8))
            else:
                write_span_cell(c_meta, start_row, end_row, end_row, "", body_font, align_body, fill=base_fill)

            row_heights = [20.0] * block_rows
            height_reqs.sort(key=lambda item: item[1] - item[0])
            for r0, r1, needed_h in height_reqs:
                i0 = r0 - start_row
                i1 = r1 - start_row
                cur_sum = sum(row_heights[i0:i1 + 1])
                if needed_h > cur_sum:
                    add_per_row = (needed_h - cur_sum) / (i1 - i0 + 1)
                    for idx in range(i0, i1 + 1):
                        row_heights[idx] += add_per_row

            for offset, h in enumerate(row_heights):
                ws1.row_dimensions[start_row + offset].height = round(min(180.0, h), 1)

            current_row = end_row + 1

        ws1.auto_filter.ref = f"A1:{get_column_letter(len(COMPACT_COLUMNS))}{max(2, current_row - 1)}"

        # --- Лист 2: Шаги детально ---
        ws2 = wb.create_sheet(title="Шаги детально")
        ws2.freeze_panes = "A2"

        headers_2 = [
            ("ID тест-кейса", 14),
            ("Название тест-кейса", 34),
            ("№ шага", 9),
            ("Шаг (Действие)", 44),
            ("Ожидаемый результат шага", 44),
            ("Общий ожидаемый результат", 30),
            ("Фактический результат", 30),
            ("Статус", 16),
            ("Приоритет", 13),
            ("Модуль", 18),
        ]

        ws2.row_dimensions[1].height = 28
        for col_idx, (title, width) in enumerate(headers_2, start=1):
            cell = ws2.cell(row=1, column=col_idx, value=title)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = align_header
            cell.border = border_regular
            ws2.column_dimensions[get_column_letter(col_idx)].width = width

        r2 = 2
        for raw_tc in cases:
            tc = _effective_tc_for_export(raw_tc)
            steps = tc.get("steps") or [{"action": "", "expected": ""}]
            for step_num, step in enumerate(steps, start=1):
                row_vals = [
                    tc.get("id", ""),
                    tc.get("title", ""),
                    step_num,
                    step.get("action", ""),
                    step.get("expected", ""),
                    tc.get("expectedResult", ""),
                    tc.get("actualResult", ""),
                    tc.get("status", ""),
                    tc.get("priority", ""),
                    tc.get("module", ""),
                ]
                max_lines = 1
                for col_idx, val in enumerate(row_vals, start=1):
                    cell = ws2.cell(row=r2, column=col_idx, value=val)
                    cell.font = bold_font if col_idx in (1, 3) else body_font
                    cell.border = border_regular
                    cell.alignment = align_center if col_idx in (1, 3, 8, 9) else align_body
                    if col_idx == 8 and val in status_fills:
                        cell.fill = status_fills[val]
                    elif col_idx == 9 and val in priority_fills:
                        cell.fill = priority_fills[val]
                    elif r2 % 2 == 1:
                        cell.fill = zebra_fill
                    if isinstance(val, str) and val:
                        max_lines = max(max_lines, _estimate_lines(val, headers_2[col_idx - 1][1]))
                ws2.row_dimensions[r2].height = max(22, min(140, max_lines * 15 + 6))
                r2 += 1

        ws2.auto_filter.ref = f"A1:{get_column_letter(len(headers_2))}{max(2, r2 - 1)}"

        # --- Служебный скрытый лист метаданных ---
        ws_meta = wb.create_sheet(title=META_SHEET_NAME)
        ws_meta.sheet_state = "veryHidden"
        meta_payload = {
            "version": APP_VERSION,
            "all_tags": list(all_tags) if all_tags else [],
            "cases_meta": [],
        }
        for raw_tc in cases:
            meta_payload["cases_meta"].append({
                "id": raw_tc.get("id", ""),
                "showExpected": bool(raw_tc.get("showExpected", True)),
                "showActual": bool(raw_tc.get("showActual", True)),
                "showPostconditions": bool(raw_tc.get("showPostconditions", bool((raw_tc.get("postconditions") or "").strip()))),
                "showComments": bool(raw_tc.get("showComments", bool((raw_tc.get("comments") or "").strip()))),
                "hiddenExpected": raw_tc.get("expectedResult", "") if not raw_tc.get("showExpected", True) else "",
                "hiddenActual": raw_tc.get("actualResult", "") if not raw_tc.get("showActual", True) else "",
                "hiddenPostconditions": raw_tc.get("postconditions", "") if not raw_tc.get("showPostconditions", True) else "",
                "hiddenComments": raw_tc.get("comments", "") if not raw_tc.get("showComments", True) else "",
            })
        payload_str = json.dumps(meta_payload, ensure_ascii=False)
        chunk_size = 30000
        for row_i, start in enumerate(range(0, len(payload_str), chunk_size), start=1):
            ws_meta.cell(row=row_i, column=1, value=payload_str[start:start + chunk_size])

        wb.save(filepath)
    finally:
        wb.close()


def _cell_str(val) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _parse_legacy_steps(text: str) -> list:
    steps = []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        cleaned = re.sub(r"^\d+\.\s*", "", line)
        if "→ Ожидание:" in cleaned:
            act, exp = cleaned.split("→ Ожидание:", 1)
            steps.append({"action": act.strip(), "expected": exp.strip()})
        else:
            steps.append({"action": cleaned, "expected": ""})
    return steps or [{"action": "", "expected": ""}]


def import_cases_from_xlsx(filepath: str, return_meta: bool = False):
    """Читает ранее сохранённый Excel-файл (.xlsx) и восстанавливает тест-кейсы (включая скрытые черновики)."""
    if not HAS_OPENPYXL:
        raise RuntimeError(
            "Библиотека openpyxl не установлена. Выполните: pip install openpyxl"
        )

    wb = openpyxl.load_workbook(filepath, data_only=True)
    try:
        ws = wb["Тест-кейсы"] if "Тест-кейсы" in wb.sheetnames else wb.active

        merged_lookup = {}
        for rng in ws.merged_cells.ranges:
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged_lookup[(r, c)] = (rng.min_row, rng.min_col, rng.max_row)

        def get_resolved_value(r: int, c: int) -> str:
            if (r, c) in merged_lookup:
                mr, mc, _ = merged_lookup[(r, c)]
                return _cell_str(ws.cell(row=mr, column=mc).value)
            return _cell_str(ws.cell(row=r, column=c).value)

        def is_merged_continuation(r: int, c: int) -> bool:
            return c is not None and (r, c) in merged_lookup and merged_lookup[(r, c)][0] != r

        col_map = {}
        for c in range(1, ws.max_column + 1):
            hdr = _cell_str(ws.cell(row=1, column=c).value).lower()
            if hdr in HEADER_TO_KEY:
                col_map[HEADER_TO_KEY[hdr]] = c

        if "id" not in col_map and "title" not in col_map:
            raise ValueError(
                "В файле не найдены столбцы «ID» или «Название». Убедитесь, что файл создан в QA Test Case Studio."
            )

        id_col = col_map.get("id")
        title_col = col_map.get("title")
        step_num_col = col_map.get("_step_num")
        action_col = col_map.get("_step_action")
        expected_step_col = col_map.get("_step_expected")
        legacy_steps_col = col_map.get("_legacy_steps")

        cases = []
        current_tc = None
        current_group_end_row = 0
        base_ts = int(datetime.now().timestamp() * 1000)

        scalar_keys = [
            "id", "title", "project", "module", "requirement", "priority", "severity",
            "type", "status", "environment", "automation", "author", "assignee", "tags",
            "preconditions", "testData", "expectedResult", "actualResult",
            "postconditions", "comments", "updatedAt",
        ]

        kv_col_specs = {
            "_prep_col": PREP_FIELDS,
            "_result_block": RESULT_FIELDS,
            "_attr_col": ATTR_FIELDS_IMPORT,
            "_meta_col": META_FIELDS,
        }

        def _consume_kv_cells(tc_obj: dict, row_idx: int):
            for col_key, spec in kv_col_specs.items():
                if col_key in col_map:
                    c = col_map[col_key]
                    if is_merged_continuation(row_idx, c):
                        continue
                    val_text = _cell_str(ws.cell(row=row_idx, column=c).value)
                    if val_text:
                        parsed = _parse_kv_block(val_text, spec)
                        for pk, pv in parsed.items():
                            if pv:
                                tc_obj[pk] = pv

        def _consume_step_cell(tc_obj: dict, row_idx: int):
            if action_col or expected_step_col:
                if (
                    (step_num_col and is_merged_continuation(row_idx, step_num_col))
                    or (action_col and is_merged_continuation(row_idx, action_col))
                    or (expected_step_col and is_merged_continuation(row_idx, expected_step_col))
                ):
                    return
                s_num = _cell_str(ws.cell(row=row_idx, column=step_num_col).value) if step_num_col else ""
                act = _cell_str(ws.cell(row=row_idx, column=action_col).value) if action_col else ""
                exp = _cell_str(ws.cell(row=row_idx, column=expected_step_col).value) if expected_step_col else ""
                if s_num or act or exp:
                    tc_obj["steps"].append({"action": act, "expected": exp})

        for r in range(2, ws.max_row + 1):
            row_has_any = any(_cell_str(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1))
            if not row_has_any:
                continue

            raw_id = _cell_str(ws.cell(row=r, column=id_col).value) if id_col else ""
            raw_title = _cell_str(ws.cell(row=r, column=title_col).value) if title_col else ""

            is_continuation = False
            if current_tc is not None:
                if r <= current_group_end_row:
                    is_continuation = True
                elif not raw_id and not raw_title:
                    is_continuation = True

            if not is_continuation:
                tc = {k: "" for k in scalar_keys}
                tc["uid"] = f"xlsx-{base_ts}-{len(cases)}"

                for k in scalar_keys:
                    if k in col_map:
                        tc[k] = get_resolved_value(r, col_map[k])

                _consume_kv_cells(tc, r)

                tc["steps"] = []
                if action_col or expected_step_col:
                    _consume_step_cell(tc, r)
                elif legacy_steps_col:
                    tc["steps"] = _parse_legacy_steps(get_resolved_value(r, legacy_steps_col))

                cases.append(tc)
                current_tc = tc

                current_group_end_row = r
                for check_col in (id_col, title_col):
                    if check_col and (r, check_col) in merged_lookup:
                        current_group_end_row = max(current_group_end_row, merged_lookup[(r, check_col)][2])
            else:
                _consume_kv_cells(current_tc, r)
                _consume_step_cell(current_tc, r)

        for tc in cases:
            if not tc["steps"]:
                tc["steps"] = [{"action": "", "expected": ""}]
            tc["showExpected"] = True
            tc["showActual"] = True
            tc["showPostconditions"] = bool((tc.get("postconditions") or "").strip())
            tc["showComments"] = bool((tc.get("comments") or "").strip())

        extra_tags = []
        if META_SHEET_NAME in wb.sheetnames:
            try:
                ws_meta = wb[META_SHEET_NAME]
                chunks = []
                for mr in range(1, ws_meta.max_row + 1):
                    v = ws_meta.cell(row=mr, column=1).value
                    if v:
                        chunks.append(str(v))
                if chunks:
                    meta_obj = json.loads("".join(chunks))
                    extra_tags = meta_obj.get("all_tags") or []
                    c_meta = meta_obj.get("cases_meta") or []
                    for idx, tc in enumerate(cases):
                        if idx < len(c_meta):
                            cm = c_meta[idx]
                            if not cm.get("id") or cm.get("id") == tc.get("id"):
                                tc["showExpected"] = bool(cm.get("showExpected", True))
                                tc["showActual"] = bool(cm.get("showActual", True))
                                tc["showPostconditions"] = bool(cm.get("showPostconditions", tc["showPostconditions"]))
                                tc["showComments"] = bool(cm.get("showComments", tc["showComments"]))
                                if not tc["showExpected"] and cm.get("hiddenExpected"):
                                    tc["expectedResult"] = cm["hiddenExpected"]
                                if not tc["showActual"] and cm.get("hiddenActual"):
                                    tc["actualResult"] = cm["hiddenActual"]
                                if not tc["showPostconditions"] and cm.get("hiddenPostconditions"):
                                    tc["postconditions"] = cm["hiddenPostconditions"]
                                if not tc["showComments"] and cm.get("hiddenComments"):
                                    tc["comments"] = cm["hiddenComments"]
            except Exception:
                pass

        if not cases:
            raise ValueError("В Excel-файле не найдено ни одного тест-кейса.")

        if return_meta:
            return cases, {"all_tags": extra_tags}
        return cases
    finally:
        wb.close()

@dataclass
class TestCaseSuite:
    """TabModel representing a collection of test cases with shared tags and active selection."""

    title: str = "Набор тест-кейсов"
    description: str = ""
    cases: list[dict[str, Any]] = field(default_factory=list)
    all_tags: list[str] = field(default_factory=list)
    active_uid: str | None = None

    def collect_all_tags(self) -> list[str]:
        tags = list(self.all_tags)
        for tc in self.cases:
            for t in parse_csv_items(tc.get("tags", "")):
                if t not in tags:
                    tags.append(t)
        self.all_tags = tags
        return tags

    def get_run_stats(self) -> dict[str, Any]:
        return compute_run_stats(self.cases)

    def to_dict(self) -> dict[str, Any]:
        return {
            "tab_type": "test_cases",
            "title": self.title,
            "description": self.description,
            "cases": copy.deepcopy(self.cases),
            "all_tags": list(self.all_tags),
            "active_uid": self.active_uid,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "TestCaseSuite":
        raw_cases = data.get("cases", [])
        cases = copy.deepcopy(raw_cases) if isinstance(raw_cases, list) else []
        for tc in cases:
            if isinstance(tc, dict) and not tc.get("uid"):
                tc["uid"] = f"tc_{uuid.uuid4().hex[:8]}"
        raw_tags = data.get("all_tags", [])
        tags = [str(t).strip() for t in raw_tags if str(t).strip()] if isinstance(raw_tags, list) else []
        suite = cls(
            title=str(data.get("title") or "Набор тест-кейсов"),
            description=str(data.get("description") or ""),
            cases=cases,
            all_tags=tags,
            active_uid=data.get("active_uid"),
        )
        suite.collect_all_tags()
        return suite
