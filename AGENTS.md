# QAFrame — Инструкции для AI-агентов (T3 Code / Claude Code / Codex)

<<<<<<< HEAD
## 0. Главное правило работы (строго обязательно)
Перед выполнением **любого** изменения файлов агент обязан согласовывать каждый шаг с пользователем:
- Никогда не редактировать код молча и не объединять несколько крупных этапов в один шаг.
- Формат предложения каждого шага:
  1. Кратко описать, что именно делается на этом шаге.
  2. Перечислить конкретные файлы, которые будут затронуты.
  3. Объяснить ожидаемый результат и способ проверки.
  4. Остановиться и ждать подтверждения пользователя («ок», «делаем», «да»).
- Только после подтверждения выполнить ровно один согласованный шаг, прогнать проверки/тесты и снова остановиться перед следующим шагом.

## 1. О проекте
**QAFrame (v3.0.0)** — десктопное Windows-приложение на русском языке для QA-инженеров (Python 3.10+ / Tkinter / `openpyxl` / PyInstaller / Inno Setup) с интерфейсом и отсоединяемыми вкладками в стиле Google Chrome.

Подробные спецификации и дорожная карта: [`docs/ROADMAP_AND_SPECS.md`](docs/ROADMAP_AND_SPECS.md).

### Структура проекта
- `main.py` — точка входа.
- `ui/app.py` — главное окно `QAStudioApp`, Chrome-шапка, навигация, зум, Undo/Redo, прямое сохранение (`Ctrl+S`), переименование файла по заголовку набора, защита эталонного файла.
- `ui/chrome_tabs.py` — панель вкладок в стиле Chrome (перетаскивание, дублирование, открепление в отдельное окно).
- `ui/new_tab_view.py` — адаптивный стартовый экран выбора рабочей области (4 → 2 → 1 колонка).
- `ui/theme.py` — палитра `CHROME`, `FlexWrapBar`, `make_pill_button`, `center_window_on_parent`, `scaled_pt`.
- `models/workspace_io.py` — сохранение/восстановление сессии (`%LOCALAPPDATA%\QAFrame\session.json`), пользовательских настроек (`settings.json`), `FileReferenceTracker` (эталон файлов) и `sanitize_filename_stem`.
- **4 рабочие области:**
  1. `models/decision_table.py` + `ui/decision_tab.py` — Таблица принятия решений (Decision Table).
  2. `models/ep_bva.py` + `ui/ep_bva_tab.py` — Классы эквивалентности + Граничные значения (EP + BVA).
  3. `models/pairwise.py` + `ui/pairwise_tab.py` — Попарное тестирование (Pairwise / All-Pairs).
  4. `models/test_cases.py` + `ui/test_cases_tab.py` — Написание тест-кейсов (Test Case Studio).
- `tests/test_all.py` — модульные тесты (`unittest`).
- `INSTALL.bat` / `install_and_build.ps1` / `quick_install.bat` / `quick_install.ps1` / `installer/QAStudio.iss` — автосборка `QAFrame.exe` и установщика `QAFrame_Setup.exe`.

=======
## 1. О проекте
**QAFrame (v3.0.0)** — десктопное Windows-приложение на русском языке для QA-инженеров (Python 3.10+ / Tkinter / `openpyxl` / PyInstaller / Inno Setup) с интерфейсом и отсоединяемыми вкладками в стиле Google Chrome.

Подробные спецификации и дорожная карта: [`docs/ROADMAP_AND_SPECS.md`](docs/ROADMAP_AND_SPECS.md).

### Структура проекта
- `main.py` — точка входа.
- `ui/app.py` — главное окно `QAStudioApp`, Chrome-шапка, навигация, зум, Undo/Redo, прямое сохранение (`Ctrl+S`), переименование файла по заголовку набора, защита эталонного файла.
- `ui/chrome_tabs.py` — панель вкладок в стиле Chrome (перетаскивание, дублирование, открепление в отдельное окно).
- `ui/new_tab_view.py` — адаптивный стартовый экран выбора рабочей области (4 → 2 → 1 колонка).
- `ui/theme.py` — палитра `CHROME`, `FlexWrapBar`, `make_pill_button`, `center_window_on_parent`, `scaled_pt`.
- `models/workspace_io.py` — сохранение/восстановление сессии (`%LOCALAPPDATA%\QAFrame\session.json`), пользовательских настроек (`settings.json`), `FileReferenceTracker` (эталон файлов) и `sanitize_filename_stem`.
- **4 рабочие области:**
  1. `models/decision_table.py` + `ui/decision_tab.py` — Таблица принятия решений (Decision Table).
  2. `models/ep_bva.py` + `ui/ep_bva_tab.py` — Классы эквивалентности + Граничные значения (EP + BVA).
  3. `models/pairwise.py` + `ui/pairwise_tab.py` — Попарное тестирование (Pairwise / All-Pairs).
  4. `models/test_cases.py` + `ui/test_cases_tab.py` — Написание тест-кейсов (Test Case Studio).
- `tests/test_all.py` — модульные тесты (`unittest`).
- `INSTALL.bat` / `install_and_build.ps1` / `quick_install.bat` / `quick_install.ps1` / `installer/QAStudio.iss` — автосборка `QAFrame.exe` и установщика `QAFrame_Setup.exe`.

>>>>>>> 5f04e938a092a6d542bf7cff40b953fec771cfaa
## 2. Незыблемые правила и инварианты
1. **Пустые новые вкладки:** все 4 рабочие области при создании через «Новая вкладка» открываются **полностью пустыми** (никаких демо-строк; готовые примеры находятся только в меню «Шаблоны ▾»).
2. **Брендинг и пути:** приложение называется `QAFrame`, exe — `QAFrame.exe`, инсталлятор — `QAFrame_Setup.exe`, данные пользователя хранятся в `%LOCALAPPDATA%\QAFrame` (сохраняя `session.json` и `settings.json` при обновлениях).
3. **Адаптивность (100%, 50% и 25% экрана):**
   - Для панелей инструментов использовать `FlexWrapBar` из `ui/theme.py`.
   - Ни одна подпись и кнопка не должны обрезаться на 50% (~960px) и 25% (~480px) экрана.
   - В `ui/test_cases_tab.py` при узком экране (`< 940px`) `PanedWindow` складывается вертикально с достаточной высотой списка тест-кейсов (`minsize=330`, ~45% высоты окна), чтобы таблица кейсов оставалась видимой.
4. **Горячие клавиши на RU и EN раскладках:** проверять по `keycode` (`Ctrl+S` — прямое сохранение без диалога, `Ctrl+Shift+S` — сохранить как, `Ctrl+Z` / `Ctrl+Y` / `Ctrl+Shift+Z` — Undo/Redo, `Ctrl+Wheel` / `Ctrl + (+/-/0)` — масштаб).
5. **Эталонный файл (`FileReferenceTracker`) и авто-переименование:**
   - Первая вкладка, сохранившая файл, становится его эталоном; другие вкладки с тем же путём при `Ctrl+S` открывают «Сохранить как…».
   - Изменение поля «Название файла / набора» в редакторе тест-кейсов обновляет заголовок вкладки и при `Ctrl+S` автоматически переименовывает привязанный файл на диске.
6. **Подсистема тегов в тест-кейсах (строго по ТЗ):**
   - 3 состояния: `all_tags` (закреплённые теги вкладки, отображаются в фильтре слева и сохраняются в скрытом листе `_meta`), `pending_tags` (добавленные, но не сохранённые в кейсе), `selected_tags` (отмеченные у текущего кейса).
   - Переключение на другой кейс или «＋ Новый» без сохранения **обязательно сбрасывает `pending_tags`** (несохранённые теги не должны попадать в `all_tags` и фильтр).
   - При сохранении кейса текст из поля ввода тега автопоглощается, а `pending_tags` и `selected_tags` закрепляются в `all_tags`.
7. **ID тест-кейса:** выпадающий `ttk.Combobox` (`state="normal"`) подгружает существующие ID набора; при выборе ID из списка число автоматически увеличивается на `+1` через `increment_case_id()` (с пропуском занятых ID и сохранением нулей), но пользователь всегда может отредактировать ID вручную.
8. **Защита Tkinter от зависаний:**
   - При программном обновлении `Treeview` использовать флаг `_syncing_tree`, чтобы не вызывать рекурсивный `<<TreeviewSelect>>`.
   - В `AutoGrowText.adjust_height()` сохранять защиту `_adjusting`.
   - Все модальные окна центрировать через `center_window_on_parent()`.
9. **Кодировки Windows-скриптов:**
   - Все `.bat` — строго **ASCII + CRLF**.
   - Все `.ps1` и `.iss` — строго **UTF-8 с BOM + CRLF**.

## 3. Команды проверки и сборки
<<<<<<< HEAD
Перед завершением любой задачи агент обязан выполнить единую проверку:
```powershell
python scripts\check_all.py
```
(или `.\check.bat` — проверяет синтаксис всех `.py`, кодировки `.bat`/`.ps1`/`.iss` и запускает все тесты из `tests/`).

Отдельные команды проверки:
=======
Перед завершением любой задачи агент обязан выполнить:
>>>>>>> 5f04e938a092a6d542bf7cff40b953fec771cfaa
```powershell
python -m py_compile main.py models\*.py ui\*.py tests\*.py
python -m unittest discover -s tests -v
```
Быстрый запуск из исходников:
```powershell
python main.py
```
Локальная сборка `.exe` на Windows (после проверки тестов):
```powershell
.\quick_install.bat
```
## 4. Обновление установщика и релизной сборки
- При добавлении новых зависимостей обязательно обновляй `requirements.txt` и проверяй, что `install_and_build.ps1` / `quick_install.ps1` их устанавливают.
- При добавлении новых папок с ресурсами (кроме `assets/`) добавляй их в `--add-data` в `install_and_build.ps1` и `quick_install.ps1`.
- При повышении версии приложения синхронно обновляй номер версии в `installer/QAStudio.iss` (`MyAppVersion`), `install_and_build.ps1`, `quick_install.ps1` и заголовках UI.
- После крупных релизных изменений напоминай пользователю пересобрать `.exe` через `quick_install.bat` (или полный установщик `QAFrame_Setup.exe` через `INSTALL.bat`).