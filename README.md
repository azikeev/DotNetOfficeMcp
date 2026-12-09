# OfficeDotNetMCP

MCP-сервер на .NET 10 для взаимодействия агентов с компонентами Microsoft Office. План разработки — [TODO.md](TODO.md).

## Текущее состояние

- Этап 1: каркас MCP-сервера (транспорт stdio, Generic Host, логи в stderr). Доступен диагностический инструмент `ping`.
- Этап 2: инфраструктура Office — STA-диспетчер COM, lifecycle-менеджер Excel (attach к работающему экземпляру через ROT или запуск), единая модель ошибок, валидация путей.
- Этап 3: инструменты Excel в двух режимах — файловый (`excel_file_*`, Open XML, работает без установленного Excel) и живой (`excel_live_*`, COM, открытые книги в реальном времени).
- Этап 3.1: формулы и аудит — вычисление выражений, пересчёт, карта формул, трассировка зависимостей, поиск ошибок, именованные диапазоны, goal seek, fill, dynamic arrays.
- Этап 3.2: структура книги и листа — листы (удаление/переименование/перемещение/копирование), вставка/удаление строк и столбцов, слияние ячеек, высота/ширина и скрытие строк/столбцов/листов, freeze panes (live).
- Этап 3.3: данные — поиск/замена (по значениям и формулам), копирование и специальная вставка (all/values/formulas/formats, транспонирование), очистка диапазона; сортировка, автофильтр и удаление дубликатов (live).
- Этап 3.4: оформление — числовые форматы, шрифт/заливка/границы/выравнивание, условное форматирование (сравнение значений, цветовые шкалы, data bars), проверка ввода и выпадающие списки.
- Этап 3.5: объекты — таблицы (ListObjects), комментарии, гиперссылки (оба режима); диаграммы с экспортом в картинку, вставка изображений и сводные таблицы (live).
- Этап 3.6: метаданные — встроенные свойства книги (заголовок, автор, организация…) и пользовательские свойства (оба режима). **Excel MVP завершён: 96 инструментов Excel + ping = 97.**

Опциональная переменная окружения `OFFICEMCP_ALLOWED_DIRS` — список разрешённых каталогов через `;` (пусто = без ограничений).

## Инструменты

### Файловый режим — .xlsx на диске, Excel не требуется

| Инструмент | Описание |
|---|---|
| `excel_file_create_workbook` | Создать книгу (листы + стартовые данные); ошибка, если файл существует |
| `excel_file_list_sheets` | Список листов книги |
| `excel_file_add_sheet` | Добавить лист (позиция опциональна) |
| `excel_file_read_range` | Значения и формулы диапазона (A1-нотация; без диапазона — used range) |
| `excel_file_write_range` | Записать прямоугольный блок значений от ячейки A1 |
| `excel_file_get_used_range` | Used range листа (null для пустого) |
| `excel_file_get_formulas` | Карта формул листа/книги: адрес, текст, кэшированное значение (без пересчёта) |
| `excel_file_list_names` | Именованные диапазоны книги (имя, ссылка, область видимости) |
| `excel_file_define_name` | Определить/переопределить имя (книга или лист) |
| `excel_file_delete_name` | Удалить имя |
| `excel_file_delete_sheet` | Удалить лист (нельзя последний; ссылки на него дадут #REF!) |
| `excel_file_rename_sheet` | Переименовать лист; ссылки в формулах и именах переписываются |
| `excel_file_move_sheet` | Переместить лист на позицию (1-based) |
| `excel_file_copy_sheet` | Копировать лист под новым именем (без рисунков/гиперссылок/таблиц и лист-локальных имён) |
| `excel_file_insert_rows` / `excel_file_insert_columns` | Вставить строки/столбцы со сдвигом (ссылки в формулах **не** корректируются — использовать live) |
| `excel_file_delete_rows` / `excel_file_delete_columns` | Удалить строки/столбцы со сдвигом (ссылки **не** корректируются) |
| `excel_file_merge_cells` / `excel_file_unmerge_cells` | Слить/разъединить диапазон (merge хранит только top-left значение) |
| `excel_file_set_rows` / `excel_file_set_columns` | Высота строк / ширина столбцов и скрытие |
| `excel_file_set_sheet_visibility` | Скрыть/показать лист (последний видимый скрыть нельзя) |
| `excel_file_find` | Поиск текста по значениям/формулам (`lookIn`, `matchCase`, `matchEntireCell`); до 1000 совпадений |
| `excel_file_replace` | Замена текста; `=...` становится формулой; `lookIn` formulas (по умолчанию)/values |
| `excel_file_copy_range` | Копировать диапазон (значения/формулы/форматы); ссылки **не** сдвигаются, слияния не копируются |
| `excel_file_paste_special` | Специальная вставка: all/values/formulas/formats + транспонирование |
| `excel_file_clear_range` | Очистка: contents (по умолчанию)/formats/all |
| `excel_file_set_number_format` | Числовой формат диапазона кодом Excel ('0.00', '#,##0', '0%', 'yyyy-mm-dd'…); до 100000 ячеек |
| `excel_file_set_format` | Шрифт/заливка/границы/выравнивание диапазона; меняются только переданные атрибуты; цвета '#RRGGBB' |
| `excel_file_set_conditional_format` | Условное форматирование: cell_is (оператор + bold/цвета), color_scale (2–3 цвета), data_bar, clear |
| `excel_file_set_data_validation` | Проверка ввода: list (список/диапазон), whole/decimal/text_length/date/time, custom, clear; error/input сообщения |
| `excel_file_create_table` | Создать таблицу (ListObject) из диапазона: `hasHeader`, стиль TableStyle{Light/Medium/Dark}N; без заголовков вставляет строку Column1..N |
| `excel_file_list_tables` | Таблицы книги: лист, имя, диапазон, столбцы, стиль |
| `excel_file_add_table_row` | Добавить строку в таблицу (длина `values` = числу столбцов) |
| `excel_file_set_comment` | Комментарий к ячейке (автор задаётся при создании; пустой текст — удаление) |
| `excel_file_get_comments` | Комментарии книги/листа: ячейка, автор, текст |
| `excel_file_set_hyperlink` | Гиперссылка: внешний `url` или внутренний `#Лист!A1`, `display`/`tooltip`; пустой url — удаление |
| `excel_file_get_properties` | Метаданные книги: title/subject/author/keywords/description/category/company/manager, created/modified (ISO 8601 UTC), пользовательские свойства |
| `excel_file_set_properties` | Обновить метаданные: меняются только переданные поля, пустая строка очищает; `custom` — имя → строка/число/булево (null удаляет); даты read-only |

### Живой режим — открытые книги в Excel (требуется установленный Excel)

| Инструмент | Описание |
|---|---|
| `excel_live_list_workbooks` | Открытые книги и их листы (пусто, если Excel не запущен) |
| `excel_live_open_workbook` | Открыть книгу с диска в Excel или подключиться к уже открытой |
| `excel_live_read_range` | Живые значения и формулы (текущее пересчитанное состояние) |
| `excel_live_write_range` | Запись значений: пользователь сразу видит изменения, формулы пересчитываются |
| `excel_live_save` | Сохранить книгу на диск |
| `excel_live_close_workbook` | Закрыть книгу (`saveChanges=false` по умолчанию) |
| `excel_live_evaluate` | Вычислить выражение против текущих данных без изменения ячеек (скаляр, ошибка или массив) |
| `excel_live_recalculate` | Пересчёт: диапазон/лист/книга/приложение, `fullRebuild`, режим auto/manual |
| `excel_live_get_formulas` | Карта формул с текущими значениями и spill-диапазонами dynamic arrays |
| `excel_live_trace_dependencies` | Precedents/dependents ячейки (прямые или все уровни), детект циклических ссылок |
| `excel_live_find_errors` | Все ячейки с ошибками (`#DIV/0!`, `#REF!`…) с текстами формул |
| `excel_live_fill_range` | AutoFill (fill down/right) со сдвигом ссылок |
| `excel_live_goal_seek` | Подбор параметра: целевое значение формулы через изменение ячейки |
| `excel_live_list_names` | Именованные диапазоны книги |
| `excel_live_define_name` | Определить/переопределить имя (книга или лист) |
| `excel_live_delete_name` | Удалить имя |
| `excel_live_delete_sheet` | Удалить лист без диалога (нельзя последний; Excel правит ссылки на #REF!) |
| `excel_live_rename_sheet` | Переименовать лист; Excel обновляет все ссылки автоматически |
| `excel_live_move_sheet` | Переместить лист на позицию (1-based) |
| `excel_live_copy_sheet` | Полное копирование листа под новым именем (значения, формулы, форматы, объекты) |
| `excel_live_insert_rows` / `excel_live_insert_columns` | Вставить строки/столбцы; Excel корректирует ссылки, имена и форматы |
| `excel_live_delete_rows` / `excel_live_delete_columns` | Удалить строки/столбцы; Excel корректирует ссылки |
| `excel_live_merge_cells` / `excel_live_unmerge_cells` | Слить/разъединить диапазон без диалога (merge хранит только top-left) |
| `excel_live_set_rows` / `excel_live_set_columns` | Высота строк / ширина столбцов и скрытие |
| `excel_live_set_sheet_visibility` | Скрыть/показать лист (последний видимый скрыть нельзя) |
| `excel_live_freeze_panes` | Закрепить области выше/левее ячейки (`B2` — строка 1 и столбец A; `A1` — разморозка) |
| `excel_live_find` | Поиск текста по значениям/формулам (`Range.Find/FindNext`); до 1000 совпадений |
| `excel_live_replace` | Замена текста; `=...` становится формулой; Excel пересчитывает |
| `excel_live_copy_range` | Копировать диапазон; Excel корректирует ссылки и копирует слияния |
| `excel_live_paste_special` | Специальная вставка: all/values/formulas/formats + транспонирование |
| `excel_live_clear_range` | Очистка: contents (по умолчанию)/formats/all |
| `excel_live_sort` | Сортировка строк диапазона по одному/нескольким ключам (`keys`, `hasHeader`) |
| `excel_live_filter` | Автофильтр: критерии (`column`, `criteria1/2`, `op`), dropdowns или `clear` |
| `excel_live_remove_duplicates` | Удалить дубликаты строк по столбцам (`columns`, `hasHeader`) |
| `excel_live_set_number_format` | Числовой формат диапазона кодом Excel; без лимита ячеек (можно целые столбцы) |
| `excel_live_set_format` | Шрифт/заливка/границы/выравнивание диапазона; меняются только переданные атрибуты; цвета '#RRGGBB' |
| `excel_live_set_conditional_format` | Условное форматирование: cell_is (оператор + bold/цвета), color_scale (2–3 цвета), data_bar, clear |
| `excel_live_set_data_validation` | Проверка ввода: list (список/диапазон), whole/decimal/text_length/date/time, custom, clear; error/input сообщения |
| `excel_live_create_table` | Создать таблицу (ListObject) из диапазона: `hasHeader`, стиль; имена столбцов ASCII (Column1..N) независимо от локали |
| `excel_live_list_tables` | Таблицы книги: лист, имя, диапазон, столбцы, стиль |
| `excel_live_add_table_row` | Добавить строку в таблицу (через ListRow; totals row учитывается) |
| `excel_live_set_comment` | Комментарий к ячейке (автор при создании; пустой текст — удаление) |
| `excel_live_get_comments` | Комментарии книги/листа: ячейка, автор, текст |
| `excel_live_set_hyperlink` | Гиперссылка: внешний `url` или внутренний `#Лист!A1`, `display`/`tooltip`; пустой url — удаление |
| `excel_live_create_chart` | Диаграмма из диапазона: column/column_stacked/bar/line/line_markers/pie/area/scatter, `title`, размещение |
| `excel_live_list_charts` | Диаграммы книги: лист, имя, тип, число серий, позиция |
| `excel_live_export_chart` | Экспорт диаграммы в картинку (png/jpg/gif; ошибка, если файл существует) |
| `excel_live_insert_image` | Вставить изображение (png/jpg/jpeg/gif/bmp) от ячейки; ширина/высота опциональны |
| `excel_live_create_pivot` | Сводная таблица: rows/columns/filters/values (sum/count/average/min/max) из диапазона с заголовками |
| `excel_live_refresh_pivot` | Обновить сводную по имени или все на листе |
| `excel_live_get_properties` | Метаданные открытой книги: встроенные и пользовательские свойства (единая модель с файловым режимом) |
| `excel_live_set_properties` | Обновить метаданные открытой книги; настройка Excel «удалять личные данные при сохранении» может отбрасывать запись |

Соглашения: строки, начинающиеся с `=`, записываются как формулы в обоих режимах. Формулы наружу — всегда в английском варианте (`.Formula`/`.Formula2`, имена функций по-английски, разделитель — запятая), независимо от локали Excel. Значения ячеек: число, строка, булево или null. Если файл заблокирован открытым Excel, файловые инструменты записи возвращают ошибку с подсказкой использовать `excel_live_*`.

## Сборка и запуск

```powershell
dotnet build
dotnet run
```

Сервер общается по JSON-RPC через stdin/stdout (stdout — только протокол, логи — в stderr).

### Выбор приложений: `--apps`

Один exe может работать как несколько отдельных MCP-серверов: флаг `--apps` выбирает, какие группы инструментов зарегистрированы (через запятую, без пробелов). По умолчанию — `excel`. Неизвестное имя приложения — ошибка при старте. Каждое приложение подключается в клиенте отдельной записью, чтобы агент получал только нужный ему набор инструментов (Word/PowerPoint/почта появятся на следующих этапах).

### Фильтрация инструментов: `--tools` / `--exclude-tools`

Доступный набор инструментов настраивается через конфигурацию сервера:

- `--tools` — разрешающий список: зарегистрируются только инструменты, чьи имена совпали с шаблонами. Пусто/не задано — все.
- `--exclude-tools` — запрещающий список: совпавшие инструменты исключаются. **Запрет приоритетнее разрешения.**

Значения — шаблоны через запятую, без пробелов; `*` — любое число любых символов, регистр не важен. Примеры: `--tools excel_file_*,ping` (файловый режим + ping), `--exclude-tools excel_live_*` (только файловый режим), `--exclude-tools *pivot*,*chart*`.

Источники конфигурации (позднейшие переопределяют ранние):

1. `appsettings.json` рядом с exe:
   ```json
   { "apps": "excel", "tools": "excel_file_*,ping", "exclude-tools": "*chart*" }
   ```
2. Переменные окружения `DOTNET_apps`, `DOTNET_tools`, `DOTNET_exclude-tools`.
3. Аргументы командной строки `--apps`, `--tools`, `--exclude-tools`.

`ping` фильтруется наравне с остальными инструментами. Если фильтры не оставили ни одного инструмента или имя приложения неизвестно — понятная ошибка в stderr и ненулевой код выхода; шаблон, не совпавший ни с одним инструментом, — предупреждение в stderr. В строке запуска в stderr видно итог: `apps: excel; tools: N`.

## Подключение к MCP-клиенту

Пример конфигурации (`mcp.json` / Claude Desktop) — запись на приложение:

```json
{
  "servers": {
    "office-excel": {
      "type": "stdio",
      "command": "D:\\Projects\\C#\\OfficeDotNetMCP\\bin\\Debug\\net10.0-windows\\OfficeDotNetMCP.exe",
      "args": ["--apps", "excel"]
    }
  }
}
```
