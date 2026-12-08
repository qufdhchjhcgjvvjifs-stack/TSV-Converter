# TSV-Converter — Code Navigation Map
*Для LLM-агентов: полная карта проекта для быстрой навигации и понимания архитектуры*

> **Путь проекта:** `E:\GIT\TSV-Converter\`  
> **Актуализировано:** 2026-12-08 (по фактическому состоянию кода)  
> **Для кого:** Другие LLM-агенты, которым нужно ориентироваться в коде

---

## 1. PROJECT OVERVIEW

TSV-Converter — десктопное приложение (PySide6/Qt6 + xlsxwriter + openpyxl) для конвертации TSV/CSV файлов в Excel (XLSX) или CSV с расширенной обработкой данных.

**Ключевой функционал:**
- Пакетная конвертация с поддержкой drag-and-drop
- Выбор и переупорядочивание столбцов вывода («Столбцы вывода», только для 1 файла)
- Фильтрация и независимое разделение по значениям столбцов: отдельно на файлы и отдельно на листы; оба измерения могут работать одновременно («файлы × листы»)
- Multi-раскладка / multi-ограничения из Excel-шаблона (кнопки «...» рядом с комбобоксами): каждая пара «столбец = значение» → свой файл/лист + корзина «Все остальное»; для фильтра — И-логика по нескольким столбцам
- Автоматическое разбиение листов по лимиту Excel (лист >1 000 000 строк данных → части `_2`, `_3`, ...)
- Прогноз разделения перед конвертацией (план файлов/листов/частей в журнале) и асинхронный подсчёт строк в UI
- CSV-вывод со всеми режимами разделения (листы материализуются в отдельные файлы), сводные таблицы для CSV — отдельным файлом
- Генерация сводных таблиц с настраиваемой агрегацией и предпросмотром
- Асинхронная обработка (фоновые потоки) для отзывчивости UI
- Светлая/тёмная темы с нативным рендерингом виджетов (без QSS)
- Постоянные настройки через QSettings

---

## 2. FILE MAP

| Файл | Строк | Ключевые классы | Назначение |
|-------|-------|-----------------|------------|
| `main.py` | 1500 | `TSVConverterApp` | Точка входа, маршрутизация сигналов GUI ↔ бизнес-логика, QSettings, оркестрация конвертации, фоновые задачи прогноза (подсчёт строк, распределение сплитов), HTML-отчёт |
| `gui.py` | 4512 | `StylePalette`, `StyledCheckBox`, `StyledButton` (+Primary/Secondary/Danger), `FileListWidget`, `LogTextEdit`, `LoadingOverlay`, `LoadingWorker`, `UniqueValuesWorker*`, `SettingsDialog`, `CheckBoxListWidget`, `CheckBoxListDelegate`, `ColumnCheckBoxListWidget`, `ExcelValuesWorker`, `ColumnValuesDialog`, `ColumnSelectionDialog`, `PivotSettingsDialog`, `PivotPreviewDialog`, `TSVPreviewDialog`, `MainWindow` | Весь UI, кастомные виджеты, диалоги, темы, обёртки для фоновых задач |
| `converter.py` | 3131 | `ConversionConfig`, `ProgressData`, `ProgressTracker`, `FileUtilities`, `TSVToExcelConverter`, `PivotTableProcessor` | Движок конвертации, бизнес-логика, утилиты работы с файлами, сводные таблицы |
| `TSV_Converter.spec` | — | — | Сборка PyInstaller в один EXE; исключены numpy/pandas/matplotlib/pillow и др. |

---

## 3. CLASS HIERARCHY

```
QMainWindow
└── MainWindow                        (gui.py:3129)

QDialog
├── SettingsDialog                   (gui.py:885)
├── ColumnValuesDialog               (gui.py:1256)
├── ColumnSelectionDialog            (gui.py:1579)
├── PivotSettingsDialog              (gui.py:1772)
├── PivotPreviewDialog               (gui.py:2212)
└── TSVPreviewDialog                 (gui.py:2659)

QWidget
├── StylePalette                     (gui.py:80)        [static utility]
├── StyledCheckBox                  (gui.py:205)
├── LoadingOverlay                  (gui.py:631)
├── FileListWidget                  (gui.py:352)
└── LogTextEdit                     (gui.py:403)

QPushButton
└── StyledButton                    (gui.py:308)
    ├── PrimaryButton               (gui.py:330)
    ├── SecondaryButton             (gui.py:338)
    └── DangerButton                (gui.py:345)

QListWidget
├── CheckBoxListWidget              (gui.py:1022)
└── ColumnCheckBoxListWidget        (gui.py:1205)

QThread
├── TSVToExcelConverter             (converter.py:484)
├── LoadingWorker                   (gui.py:753)
├── UniqueValuesWorker              (gui.py:784)
└── ExcelValuesWorker               (gui.py:1242)

QStyledItemDelegate
└── CheckBoxListDelegate            (gui.py:1064)

QObject
└── UniqueValuesWorkerSignals       (gui.py:777)

dataclass
├── ConversionConfig                (converter.py:27)
└── ProgressData                    (converter.py:54)
```

### Зависимости между классами
- `TSVConverterApp` (main.py) → `MainWindow`, `TSVToExcelConverter`, `FileUtilities`, `ConversionConfig`, `ColumnValuesDialog`, `PivotSettingsDialog`, `TSVPreviewDialog`, `LoadingWorker`
- `MainWindow` → все кастомные виджеты в gui.py, `ConversionConfig`, `FileUtilities`, `LoadingWorker`
- `TSVToExcelConverter` → `ConversionConfig`, `ProgressData`, `ProgressTracker`, `FileUtilities`, `PivotTableProcessor`, `xlsxwriter`
- `PivotTableProcessor` → `FileUtilities`
- `ColumnValuesDialog` → `UniqueValuesWorker`, `ExcelValuesWorker` (импорт значений из .xlsx)

---

## 4. SIGNAL ARCHITECTURE

### Пользовательские сигналы

| Класс | Сигнал | Сигнатура | Назначение |
|-------|--------|-----------|------------|
| `MainWindow` (gui.py:3136-3146) | `conversion_started` | `Signal(object)` (ConversionConfig) | Запуск конвертации |
| | `conversion_stopped` | `Signal()` | Остановка конвертации |
| | `files_added` | `Signal(object)` (list of paths) | Файлы добавлены в список |
| | `preview_requested` | `Signal()` | Предпросмотр файла |
| | `pivot_settings_requested` | `Signal()` | Диалог сводной таблицы |
| | `open_converted_file_requested` | `Signal()` | Открыть конвертированный файл |
| | `delete_converted_file_requested` | `Signal()` | Удалить конвертированный файл |
| | `export_report_requested` | `Signal()` | Экспорт отчёта |
| | `settings_saved` | `Signal(dict)` | Настройки сохранены |
| | `columns_changed` | `Signal()` | Изменён выбор столбцов |
| | `advanced_filters_changed` | `Signal(str)` | Изменены multi-ограничения/раскладка из Excel (`"filter"` / `"files"` / `"sheets"`) |
| `FileListWidget` (gui.py:357) | `files_dropped` | `Signal(object)` (list of paths) | Drag-and-drop файлов |
| `TSVToExcelConverter` (converter.py:496-501) | `update_progress` | `Signal(int)` | Прогресс (0-100%), оставлен для совместимости |
| | `progress_data` | `Signal(object)` (ProgressData) | Детальные метрики прогресса |
| | `log_message` | `Signal(str, QColor)` | Сообщение лога из конвертера |
| | `finished_signal` | `Signal()` | Конвертация завершена |
| | `stopped_signal` | `Signal()` | Конвертация остановлена |
| | `error` | `Signal(str)` | Ошибка конвертации |
| `LoadingWorker` (gui.py:759-760) | `finished` | `Signal(object)` | Фоновая задача завершена |
| | `error` | `Signal(str)` | Ошибка фоновой задачи |
| `UniqueValuesWorkerSignals` (gui.py:780-781) | `finished` | `Signal(object)` (set) | Уникальные значения загружены |
| | `error` | `Signal(str)` | Ошибка загрузки значений |

### Ключевые соединения сигналов (main.py `_connect_signals`)

```
MainWindow.conversion_started        → TSVConverterApp._start_conversion
MainWindow.conversion_stopped        → TSVConverterApp._stop_conversion
MainWindow.files_added               → TSVConverterApp._on_files_added
MainWindow.preview_requested         → TSVConverterApp._preview_file
MainWindow.pivot_settings_requested  → TSVConverterApp._show_pivot_settings
MainWindow.open_converted_file_requested → TSVConverterApp._open_converted_file
MainWindow.delete_converted_file_requested → TSVConverterApp._delete_converted_file
MainWindow.export_report_requested   → TSVConverterApp._export_report
MainWindow.settings_saved            → TSVConverterApp._on_settings_saved
MainWindow.columns_changed           → TSVConverterApp._on_columns_changed
MainWindow.advanced_filters_changed  → TSVConverterApp._on_advanced_filters_changed
<комбо>.currentIndexChanged          → TSVConverterApp._on_{file_split,split,filter}_column_selected

TSVToExcelConverter.progress_data    → MainWindow.update_progress_details (+ progress_bar.setValue)
TSVToExcelConverter.log_message      → TSVConverterApp._log_message
TSVToExcelConverter.finished_signal  → TSVConverterApp._on_conversion_finished
TSVToExcelConverter.stopped_signal   → TSVConverterApp._on_conversion_stopped
TSVToExcelConverter.error            → TSVConverterApp._on_conversion_error
```

---

## 5. UI WIDGET MAP

| Виджет | Файл:Строка | Базовый класс | Роль |
|--------|-------------|---------------|------|
| `StylePalette` | gui.py:80 | object | Централизованное хранение цветов темы |
| `StyledCheckBox` | gui.py:205 | QCheckBox | Кастомный чекбокс с ручной отрисовкой для совместимости с темами |
| `StyledButton` | gui.py:308 | QPushButton | Базовая стилизованная кнопка |
| `PrimaryButton` | gui.py:330 | StyledButton | Основная кнопка действия (напр., «Начать конвертацию») |
| `SecondaryButton` | gui.py:338 | StyledButton | Вторичная кнопка действия |
| `DangerButton` | gui.py:345 | StyledButton | Опасная кнопка (удалить/закрыть) |
| `FileListWidget` | gui.py:352 | QListWidget | Список файлов с поддержкой drag-and-drop |
| `LogTextEdit` | gui.py:403 | QTextEdit | Отображение лога с автоскроллом и цветами темы |
| `LoadingOverlay` | gui.py:631 | QWidget | Анимированный оверлей загрузки со спиннером |
| `LoadingWorker` | gui.py:753 | QThread | Универсальный исполнитель фоновых задач |
| `UniqueValuesWorkerSignals` | gui.py:777 | QObject | Контейнер сигналов для UniqueValuesWorker |
| `UniqueValuesWorker` | gui.py:784 | QThread | Асинхронная загрузка уникальных значений столбца |
| `SettingsDialog` | gui.py:885 | QDialog | Настройки приложения (тема, пути, поведение) |
| `CheckBoxListWidget` | gui.py:1022 | QListWidget | Список с чекбоксами, хранит состояние в `_check_states` |
| `CheckBoxListDelegate` | gui.py:1064 | QStyledItemDelegate | Кастомная отрисовка чекбоксов в списках |
| `ColumnCheckBoxListWidget` | gui.py:1205 | QListWidget | Список чекбоксов для выбора столбцов с drag-drop |
| `ExcelValuesWorker` | gui.py:1242 | QThread | Фоновое чтение значений из .xlsx для импорта в диалог |
| `ColumnValuesDialog` | gui.py:1256 | QDialog | Выбор значений столбца (split/filter), поиск, импорт из Excel |
| `ColumnSelectionDialog` | gui.py:1579 | QDialog | Настройка столбцов вывода и их порядка |
| `PivotSettingsDialog` | gui.py:1772 | QDialog | Настройка сводной таблицы (вкл. собственные фильтры значений) |
| `PivotPreviewDialog` | gui.py:2212 | QDialog | Предпросмотр сводной таблицы, экспорт в Excel |
| `TSVPreviewDialog` | gui.py:2659 | QDialog | Предпросмотр TSV/CSV: пагинация (по 100 строк) + поиск по столбцам |
| `MainWindow` | gui.py:3129 | QMainWindow | Главное окно приложения |

## 6. DATA FLOW (Вход → Выход)

### Шаг за шагом

1. **Ввод файлов**
   - Пользователь добавляет TSV/CSV через `FileListWidget` (drag-drop или кнопка «Добавить файлы»)
   - Сигнал `FileListWidget.files_dropped` → `MainWindow._add_files()`
   - `LoadingWorker` запускает `_process_files_operation` в фоне:
     - Определяет кодировку (`FileUtilities.get_encoding`)
     - Определяет разделитель (`FileUtilities.get_delimiter`)
     - Считает строки (`FileUtilities.count_rows`)
     - Извлекает заголовки из первого файла
   - Заголовки заполняют `file_split_column_combo`, `split_column_combo`, `filter_column_combo`, активируют `ColumnSelectionDialog` и кнопки «...»
   - Счётчик «Строк: N» в панели управления обновляется инкрементально

2. **Конфигурация**
   - Пользователь задаёт формат вывода (XLSX/CSV), папку, стили (шрифты, цвет шапки, границы)
   - Опционально настраивает:
     - «Разделить на файлы по столбцу» — вывод по уникальным значениям в отдельные файлы
     - «Разделить на листы по столбцу» — вывод по уникальным значениям в листы
     - Оба измерения одновременно → «файлы × листы» (программа предупреждает в логе)
     - Multi-шаблоны из Excel через кнопки «...» (см. раздел 7)
     - Фильтр по столбцу — фильтрация строк по выбранным значениям
     - Столбцы вывода через диалог «Столбцы вывода» (только 1 файл)
     - Сводную таблицу через диалог «Сводная таблица»
   - Метка «Строк: N» пересчитывается асинхронно с учётом всех фильтров/сплитов/дедупликации (`TSVConverterApp._update_total_rows` → `_count_rows_task` в фоне)

3. **Запуск конвертации**
   - Кнопка «Начать конвертацию» → `MainWindow.conversion_started` передаёт `ConversionConfig`
   - `TSVConverterApp` создаёт `TSVToExcelConverter` (QThread) с конфигом
   - `TSVToExcelConverter.start()` начинает фоновую обработку

4. **Фоновая обработка (TSVToExcelConverter.run())**
   - Подсчёт строк во всех файлах с учётом filter/split/выбора столбцов (`_count_total_rows`)
   - Инициализация `ProgressTracker` для метрик
   - Для каждого файла `_convert_file()`:
     - Чтение с определённой кодировкой/разделителем
     - XLSX: `_convert_to_xlsx` → без сплита `_convert_without_split`, по листам `_convert_with_split`, по файлам `_convert_with_split_to_files`, «файлы × листы» `_convert_with_split_to_files_and_sheets`, multi-цели `_convert_with_multi_targets` (приоритет над одиночными сплитами)
     - CSV: `_convert_to_csv` → `_write_single_csv` / `_write_split_csv` / `_write_multi_target_csv`; разделение на листы материализуется в отдельные файлы
     - Пайплайн строки: multi-ограничения (И) → одиночный фильтр → определение сплит-значений → проекция на выбранные столбцы (`_project_row`) → дедупликация по хешу blake2b (`_dedup_key`)
     - Листы, превышающие лимит Excel, автоматически разбиваются на части (`plan_sheet_parts`, суффиксы `_2`, `_3`, ...)
   - Сводная таблица: `PivotTableProcessor.create_pivot_data()`; для XLSX — лист «Сводная таблица» в книге, для CSV — отдельный CSV-файл (`_create_csv_pivot`)
   - Итоговая сводка таймингов в лог (`_log_timing_summary`)

5. **Вывод**
   - Прогресс: progress bar + панель деталей (файл, операция, строки, время, ETA, скорость)
   - Прогноз разделения (файлы/листы/части) печатается в лог до конвертации
   - Сообщения лога выводятся в `LogTextEdit`
   - По завершении: кнопки «Открыть файл» и «Удалить файл» активируются (`generated_files` может содержать много файлов)
   - Авто-открытие через `QDesktopServices.openUrl()` если настроено
   - Авто-удаление удаляет исходные файлы если настроено

## 7. MULTI-ШАБЛОНЫ ИЗ EXCEL (кнопки «...»)

### Обзор
Три кнопки «...» рядом с комбобоксами «Разделить на файлы по столбцу», «Разделить на листы по столбцу» и «Фильтр по столбцу» загружают пары «столбец = значение» из .xlsx-файла (формат шаблона — `DOC/excel_template_ru.md`, чтение — `FileUtilities.read_excel_constraints`, converter.py:243).

### Семантика по измерениям
- **filter** (`_adv_filter_map`): И-ограничения строк — условия по разным столбцам объединяются через И, значения одного столбца через ИЛИ. Работают вместе с одиночным фильтром из комбобокса. Не «сбрасывают» ничего.
- **files** (`_adv_file_split_map`) / **sheets** (`_adv_sheet_split_map`): multi-раскладка — union целей, каждая строка попадает во все подходящие цели; строки вне целей → корзина `REST_BUCKET_NAME = "Все остальное"` (converter.py:758). Ничего не отфильтровывают.
- При загрузке шаблона одного измерения комбобокс **другого** измерения сбрасывается в «Не разделять...» (gui.py:4229-4235); при активных обоих измерениях итог — «файлы × листы» с предупреждением в логе (`_warn_if_combined_split`).
- Одиночный сплит из комбобокса при активных multi-целях того же измерения игнорируется (multi имеет приоритет; см. `_count_rows_task` в main.py:273-284 и `_resolve_split_targets` в converter.py:761).

### UI-механика
- Триггер: `_choose_advanced_constraints(dimension)` (gui.py:4139), доступно только при 1 файле.
- Активный шаблон помечается текстом кнопки `...•` и HTML-подсказкой с текущими целями (`_update_options_buttons`, gui.py:4104).
- Повторное нажатие при активном шаблоне: диалог «Заменить / Очистить / Отмена».
- Неизвестные столбцы из шаблона предупреждаются и отбрасываются; хранилища чистятся от исчезнувших столбцов (`_prune_advanced_maps`).
- Изменение эмитит `advanced_filters_changed(dimension)` → пересчёт «Строк: N», обновление фильтров сводной таблицы и прогноза распределения (`_count_split_distribution_task` в main.py:452 печатает план «Прогноз разделения» в лог).

---

## 8. COLUMN SELECTION DEEP DIVE («Столбцы вывода»)

### Обзор фичи
Позволяет пользователю выбрать, какие столбцы попадут в выходной файл, и изменить порядок их отображения. Доступно только когда загружен **ровно 1 файл** (отключено для нескольких файлов).

### Реализация

1. **Триггер**: `MainWindow.columns_btn` (gui.py:3424) → открывает `ColumnSelectionDialog`
2. **Диалог**: `ColumnSelectionDialog` (gui.py:1579)
   - Использует `ColumnCheckBoxListWidget` (gui.py:1205) для чекбоксов с drag-drop переупорядочиванием
   - Столбцы отображаются в порядке текущего выбора, ненужные добавляются в конец
   - Функционал: поиск, «Выбрать все», «Снять все», «Сбросить порядок»
3. **Хранение состояния**: Выбранные столбцы в `MainWindow._selected_output_columns` (список имён столбцов)
4. **Интеграция с конвертацией**:
   - Выбранные столбцы передаются в `ConversionConfig.selected_columns` (только при 1 файле)
   - `TSVToExcelConverter._get_output_columns()` (converter.py:798):
     - Сопоставляет имена столбцов с индексами заголовков
     - Возвращает отфильтрованные заголовки и индексы вывода
     - Пишет предупреждение в лог, если выбранные столбцы не найдены в файле
   - `TSVToExcelConverter._project_row()` (converter.py:840): возвращает только выбранные столбцы для каждой строки
5. **Дедупликация**: автоматически включается, когда выбранные столбцы составляют меньше всех заголовков (`_should_deduplicate_rows`, converter.py:855):
   - Ключи дедупликации — хеш blake2b (16 байт) значений выбранных столбцов (`_dedup_key`, converter.py:845), компактный вместо хранения полных строк
   - При сплитах дедупликация ведётся **отдельно на каждое назначение** (`seen_rows_by_destination`)
   - Отслеживается счётчиком `TSVToExcelConverter.duplicates_removed`

### Важные ограничения
- Активируется только при `file_list.count() == 1`
- Комбо-боксы split/filter и кнопки «...» показывают только выбранные столбцы вывода при загрузке 1 файла (`_get_active_output_columns`, gui.py:3803)
- При нескольких файлах все эти функции блокируются (`_update_split_filter_state`, gui.py:3882)

### Технические детали хранения состояния чекбоксов
`ColumnCheckBoxListWidget` хранит состояние чекбокса в кастомной роли item data:
- Роль: `Qt.ItemDataRole.UserRole.value + 1` (константа `_CHECK_STATE_ROLE`)
- Чтение: `item.data(_CHECK_STATE_ROLE)` → `Qt.CheckState`
- Запись: `item.setData(_CHECK_STATE_ROLE, state)`
- **Почему не `item.checkState()`**: флаг `ItemIsUserCheckable` удалён для предотвращения конфликтов с кастомным `CheckBoxListDelegate`, поэтому нативный `checkState()` всегда возвращает `Unchecked`

## 9. WORKER PATTERN (Асинхронные операции)

### Реализации воркеров

1. **LoadingWorker** (gui.py:753)
   - Универсальная обёртка QThread для любого вызываемого объекта
   - Использование: подсчёт строк, добавление файлов, загрузка значений столбцов, сборка превью сводной таблицы, прогноз распределения сплитов
   - Сигналы: `finished` (возвращает результат вызова), `error` (возвращает строку ошибки)

2. **UniqueValuesWorker** (gui.py:784)
   - Специализированный QThread для загрузки уникальных значений столбца
   - Использует отдельный класс `UniqueValuesWorkerSignals` (gui.py:777) для избежания проблем владения сигналами
   - Обрабатывает несколько файлов, применяет опциональный фильтр, возвращает множество уникальных значений
   - Используется в `ColumnValuesDialog` для асинхронной загрузки значений

3. **ExcelValuesWorker** (gui.py:1242)
   - Читает значения из .xlsx в фоне (`FileUtilities.read_excel_values`) для кнопки импорта в `ColumnValuesDialog`

4. **TSVToExcelConverter** (converter.py:484)
   - Основной поток конвертации (наследует QThread)
   - Длительная задача: обрабатывает все входные файлы, пишет вывод
   - Отправляет детальный прогресс через сигнал `progress_data` (ProgressData)
   - Флаг остановки проверяется каждые `STOP_CHECK_INTERVAL` (2000) строк

5. **ProgressTracker** (converter.py:118)
   - Не поток; вычисляет метрики прогресса:
     - Процент завершения, затраченное время, ETA, строк в секунду
     - Дросселирование обновлений до 0.1 секунды
   - Используется `TSVToExcelConverter` для генерации ProgressData

6. **Фоновые задачи прогноза в main.py** (через `LoadingWorker`)
   - `_count_rows_task` (main.py:198): точный пересчёт «Строк: N» с учётом фильтров, сплитов, дедупликации
   - `_count_split_distribution_task` (main.py:452): распределение строк по целям сплитов → план «Прогноз разделения» в лог (файлы, листы, части по лимиту Excel)

### Жизненный цикл воркеров
- `TSVConverterApp` хранит ссылки на активные воркеры в списке `_active_workers` (main.py:48), чтобы предотвратить сборку мусора работающих потоков (избегает ошибок «QThread: Destroyed»)
- Воркеры очищаются от завершившихся при запуске нового
- Оверлеи загрузки (`LoadingOverlay`) показываются во время выполнения воркера

---

## 10. СИСТЕМА НАСТРОЕК И СОХРАНЕНИЯ

### Постоянное хранение (QSettings)
- Расположение: Реестр (Windows) через `QSettings("TSVConverter", "App")`
- Управляется в `TSVConverterApp` (main.py:35, 91-127)

| Ключ | Тип | По умолчанию | Описание |
|------|-----|---------------|----------|
| `theme` | str | `"Светлая"` | `"Светлая"` или `"Тёмная"` |
| `default_path` | str | `""` | Папка вывода по умолчанию |
| `auto_open` | str (`"true"`/`"false"`) | `"false"` | Авто-открытие файла после конвертации |
| `auto_delete` | str (`"true"`/`"false"`) | `"false"` | Авто-удаление исходных файлов после конвертации |
| `ram_threshold` | str | `"500000"` | Порог строк для режима `constant_memory` |

### Состояние сессии (не сохраняется)
Хранится в переменных экземпляра `MainWindow` (с префиксом `_`):
- `_settings`: Dict с текущими настройками приложения (синхронизировано с QSettings)
- `_filter_values`: `Dict[str, List[str]]` → имя столбца → выбранные значения фильтра
- `_file_split_values`: `Dict[str, List[str]]` → столбец разделения на файлы → выбранные значения
- `_sheet_split_values`: `Dict[str, List[str]]` → столбец разделения на листы → выбранные значения
- `_adv_filter_map` / `_adv_file_split_map` / `_adv_sheet_split_map`: multi-ограничения/раскладка из Excel по измерениям
- `_pivot_settings`: `Optional[Dict]` → конфигурация сводной таблицы
- `_available_headers`: `List[str]` → заголовки из загруженного файла(ов)
- `_selected_output_columns`: `List[str]` → выбранные столбцы вывода

### Применение темы
- Используется нативная модификация `QPalette` вместо QSS для кросс-платформенной согласованности
- `StylePalette` (gui.py:80) предоставляет карты цветов для светлой/тёмной тем
- `apply_native_style()` (gui.py:121) рекурсивно применяет палитру ко всем дочерним виджетам
- Кастомная отрисовка чекбоксов (`StyledCheckBox`, `CheckBoxListDelegate`) необходима, так как Windows 11 переопределяет стандартные стили QSS чекбоксов

## 11. ГЕНЕРАЦИЯ СВОДНОЙ ТАБЛИЦЫ

### Конфигурация
1. Кнопка «Сводная таблица» → `PivotSettingsDialog` (gui.py:1772)
2. Настройка:
   - Фильтры: собственные фильтры значений сводной (`filter_values_map`) + используются текущие настройки фильтра главного окна
   - Строки: столбцы для группировки в строках
   - Столбцы: столбцы для группировки в столбцах
   - Значения: столбцы для агрегации с методом (`Сумма`/`Среднее`/`Количество`/`Максимум`/`Минимум`)
   - Опция удаления дубликатов (`remove_duplicates`)
3. Настройки хранятся в `MainWindow._pivot_settings`; при изменении фильтра главного окна синхронизируются (`_update_pivot_settings_filter` в main.py)

### Генерация
1. Во время конвертации: `TSVToExcelConverter` использует `PivotTableProcessor` (converter.py:2808)
2. `PivotTableProcessor.create_pivot_data()` (converter.py:2816):
   - Читает входной файл, извлекает индексы строк/столбцов/значений
   - Применяет одиночный фильтр, multi-ограничения (И) и собственные фильтры сводной (`settings["filter_values_map"]`)
   - Дедупликация если настроено
   - Агрегирует значения онлайн (сумма, количество, макс, мин; среднее = сумма/количество) по группе строка+столбец
   - Возвращает вложенный dict: `{row_key: {col_key: {metric_key: aggregated_value}}}`
3. `PivotTableProcessor.write_pivot_table()` (converter.py:3025):
   - Пишет на лист «Сводная таблица» книги XLSX
   - Форматирует заголовки цветом шапки, значения выравнивает по правому краю
   - Авто-ширина столбцов до 15
4. Для CSV-вывода: `_create_csv_pivot` (converter.py:1483) пишет сводную в отдельный CSV-файл

### Предпросмотр
- `PivotPreviewDialog` (gui.py:2212) генерирует данные сводной таблицы асинхронно через `LoadingWorker`
- Отображает в `QTableWidget` с возможностью копирования в буфер и экспорта в Excel

---

## 12. KNOWN GOTCHAS (Точки путаницы для LLM)

1. **Паттерны хранения состояния**:
   - Многие переменные состояния используют защищённый префикс `_` в `MainWindow`, но доступаются напрямую из `main.py` (напр., `self.window._settings`)
   - Состояние сессии не сохраняется в QSettings: выбор столбцов, значения фильтров, сплиты и multi-шаблоны теряются при перезапуске

2. **Сборка мусора воркеров**:
   - Необходимо хранить ссылки на активные воркеры (напр., `self._active_workers` в main.py), чтобы предотвратить ошибки уничтожения QThread
   - Воркеры не привязываются к главному окну, чтобы избежать проблем с потоками

3. **Ограничения одного файла**:
   - Сплиты, фильтр, multi-шаблоны «...» и выбор столбцов доступны только при ровно 1 загруженном файле (`_update_split_filter_state`)
   - При 1 файле комбо-боксы показывают только выбранные столбцы вывода (`_get_active_output_columns`)
   - `ConversionConfig.advanced_filters/file_split_targets/sheet_split_targets` заполняются только при 1 файле (gui.py:4346-4350)

4. **Двойная дедупликация и «Остальные»**:
   - Автоматически включается, когда выбор столбцов исключает колонки; ключ — blake2b-хеш значений выбранных столбцов; при сплитах — отдельно на каждое назначение (файл, лист)
   - Одиночный сплит пишет невыбранные значения в корзину `"Остальные"`, multi-раскладка из Excel — в `"Все остальное"` (`REST_BUCKET_NAME`) — метки разные, не смешивать

5. **Приоритет режимов разделения**:
   - Multi-цели «...» того же измерения имеют приоритет над одиночным комбобоксом (он игнорируется)
   - Загрузка multi-шаблона сбрасывает комбо другого измерения; при активных обоих измерениях итог «файлы × листы» с предупреждением
   - CSV не поддерживает листы: измерение «листы» материализуется в отдельные файлы (прогноз учитывает это: `sheet_split_reported_as_files`)

6. **Режимы xlsxwriter**:
   - Режим `constant_memory` (+ `use_zip64`) используется, когда общее число строк >= `ram_threshold` (по умолчанию 500k)
   - Обычный режим (временные файлы на диске) быстрее для малых наборов данных
   - `in_memory: True` явно избегается из-за медленного сжатия при закрытии

7. **Лимит листа Excel**:
   - `MAX_EXCEL_ROWS = 1_000_000` строк данных на лист (запас под жёсткий `EXCEL_ROWS_LIMIT = 1_048_576` и заголовок)
   - Превышение → автоматическое разбиение на части: лист `X`, `X_2`, `X_3`, ... (`plan_sheet_parts`, `sheet_part_name`); прогноз в логе считает физические листы через `plan_sheet_parts`

8. **Рендеринг темы**:
   - Кастомная отрисовка чекбоксов (`StyledCheckBox`, `CheckBoxListDelegate`) необходима, потому что Windows 11 переопределяет стандартные стили QSS чекбоксов
   - Нативная палитра используется вместо QSS для согласованной темизации (QSS допустим только для точечных локальных эффектов)

9. **Хранение в FileListWidget**:
   - Количество строк на файл хранится в user data `QListWidgetItem` (`Qt.UserRole`) для инкрементального пересчёта общего числа строк
   - Drag-and-drop принимает только файлы `.tsv`, `.csv`, `.txt`

10. **Именование сигналов**:
    - `TSVToExcelConverter` использует `finished_signal` (не `finished`), чтобы избежать конфликта со встроенным сигналом QThread
    - `update_progress` оставлен для совместимости; UI использует `progress_data`

11. **Расчёт «Строк: N» и прогноз**:
    - Логика фильтрации/дедупликации продублирована в `main.py` (прогнозы, static methods) и `converter.py` (движок) — при изменении правил фильтрации менять **оба** места
    - Расчёты выполняются в фоне и перезапускаются при каждом изменении фильтров/столбцов

12. **Зависимость converter.py от PySide6**:
    - Движок наследует QThread и эмитит Qt-сигналы — отделить логику от фреймворка без рефакторинга нельзя

---

## 13. БЫСТРАЯ НАВИГАЦИЯ ДЛЯ ЗАДАЧ

| Задача | Где искать |
|--------|------------|
| Изменить внешний вид кнопок | `StyledButton`, `PrimaryButton`, `SecondaryButton`, `DangerButton` (gui.py:308-350) |
| Изменить тему / цвета | `StylePalette` (gui.py:80), `apply_native_style()` (gui.py:121) |
| Исправить чекбоксы / списки с галочками | `CheckBoxListWidget` (gui.py:1022), `CheckBoxListDelegate` (gui.py:1064), `ColumnCheckBoxListWidget` (gui.py:1205) |
| Изменить логику выбора столбцов | `ColumnSelectionDialog` (gui.py:1579), `MainWindow._show_column_selection` (gui.py:3979) |
| Исправить split/filter | `ColumnValuesDialog` (gui.py:1256), `MainWindow._update_column_combos` (gui.py:3728), `TSVConverterApp._on_split_dimension_selected` (main.py:860) |
| Изменить multi-шаблоны из Excel | `MainWindow._choose_advanced_constraints` (gui.py:4139), `FileUtilities.read_excel_constraints` (converter.py:243), `TSVToExcelConverter._convert_with_multi_targets` (converter.py:2462) |
| Изменить логику конвертации | `TSVToExcelConverter.run()` (converter.py:642), `_convert_file()` (converter.py:1099) |
| Изменить XLSX-вывод/сплиты | `_convert_without_split` (2733), `_convert_with_split` (1972), `_convert_with_split_to_files` (2049), `_convert_with_split_to_files_and_sheets` (2246), `_convert_with_multi_targets` (2462) |
| Изменить CSV-вывод | `_convert_to_csv` (1145), `_write_single_csv` (1249), `_write_split_csv` (1285), `_write_multi_target_csv` (1380), `_create_csv_pivot` (1483) |
| Изменить разбиение листов по лимиту | `plan_sheet_parts` / `sheet_part_name` / `_log_sheet_parts` (converter.py:526-564) |
| Изменить прогноз/подсчёт строк | `TSVConverterApp._update_total_rows` / `_count_rows_task` / `_count_split_distribution_task` (main.py:141-650) |
| Изменить сводные таблицы | `PivotTableProcessor` (converter.py:2808), `PivotSettingsDialog` (gui.py:1772), `PivotPreviewDialog` (gui.py:2212) |
| Изменить предпросмотр TSV | `TSVPreviewDialog` (gui.py:2659) |
| Добавить новый диалог | Следовать паттерну существующих QDialog в gui.py |
| Изменить HTML-отчёт | `TSVConverterApp._export_report` (main.py:1362) |
| Исправить drag-and-drop | `FileListWidget` (gui.py:352), `dragEnterEvent`/`dropEvent` |
| Добавить новый воркер | Следовать паттерну `LoadingWorker` (gui.py:753) или `UniqueValuesWorker` (gui.py:784) |
| Изменить постоянные настройки | `TSVConverterApp` (main.py:35), `_load_settings` (main.py:91), `_save_settings` (main.py:113) |
| Изменить критерии дедупликации | `_should_deduplicate_rows` / `_dedup_key` (converter.py:845-866) и дубликаты в `main.py:_count_rows_task` |