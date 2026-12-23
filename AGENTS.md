# QAFrame — Инструкции для AI-агентов (T3 Code / Claude Code / Codex)

## О проекте
**QAFrame** — десктопное Windows-приложение для QA-инженеров (Python 3 + Tkinter + openpyxl + PyInstaller + Inno Setup) с вкладками в стиле Chrome.

4 рабочие области:
1. `models/decision_table.py` + `ui/decision_tab.py` — Таблица принятия решений (Decision Table)
2. `models/ep_bva.py` + `ui/ep_bva_tab.py` — Классы эквивалентности + Граничные значения (EP + BVA)
3. `models/pairwise.py` + `ui/pairwise_tab.py` — Попарное тестирование (Pairwise / All-Pairs)
4. `models/test_cases.py` + `ui/test_cases_tab.py` — Написание тест-кейсов (Test Case Studio)

Общая оболочка: `ui/app.py`, `ui/chrome_tabs.py`, `ui/new_tab_view.py`, `ui/theme.py`, `models/workspace_io.py`.

## Обязательные правила проекта
- **Пустые новые вкладки:** все 4 области при создании через «Новая вкладка» открываются полностью пустыми (без демо-данных; шаблоны только в меню «Шаблоны ▾»).
- **Адаптивная вёрстка:** для панелей инструментов использовать `FlexWrapBar` из `ui/theme.py`; боковые панели на узких окнах складываются вертикально.
- **Горячие клавиши на RU и EN:** `Ctrl+S` (сохранить без диалога), `Ctrl+Shift+S` (сохранить как), `Ctrl+Z` / `Ctrl+Y` (`Ctrl+Shift+Z`), `Ctrl+Wheel` / `Ctrl + (+/-/0)` (зум) должны проверяться по `keycode`, чтобы работать на обеих раскладках.
- **Эталонный файл (`FileReferenceTracker`):** при открытии одного файла в нескольких вкладках первая сохранённая вкладка становится эталоном; остальные копии при сохранении открывают «Сохранить как…» и не перезаписывают эталон.
- **Кодировки Windows-скриптов:** `.bat` — строго ASCII + CRLF; `.ps1` и `.iss` — UTF-8 с BOM + CRLF.
- **Проверка перед завершением задачи:** обязательно запускать:
  ```bash
  python -m unittest discover -s tests -v
  ```
