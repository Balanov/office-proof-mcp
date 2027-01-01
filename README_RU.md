# office-proof-mcp

Локальный MCP-сервер, который создаёт, читает, редактирует и **доказывает** файлы Microsoft Word (`.docx`), Excel (`.xlsx`) и PowerPoint (`.pptx`). Инструменты чтения возвращают только запрошенный срез (абзац, таблицу, один слайд, диапазон ячеек, формулы), инструменты записи возвращают короткие квитанции, а `office_verify` выполняет детерминированные проверки — пересчёт формул, вёрстку, согласованность колоды с книгой, целостность пакета и sha256 артефакта — и запечатывает результат хеш-цепочкой доказательств. **`proven` работает fail-closed**: каждая блокирующая проверка должна быть `passed`; `skipped` у блокирующей проверки (например, формулы без опционального бэкенда) даёт `proven: false`.

- Python >= 3.10, MIT, без телеметрии, без сетевых вызовов, установка Microsoft Office не требуется.
- 18 инструментов по JSON-RPC 2.0: построчный stdio и Streamable HTTP POST (JSON или SSE, без сессий).
- Работает с Claude Code, Codex и любым MCP-клиентом, поддерживающим `tools/list` и `tools/call`.
- [English](README.md) | Русский

## Попробовать онлайн

[![Balanov/office-proof-mcp MCP server](https://glama.ai/mcp/servers/Balanov/office-proof-mcp/badges/score.svg)](https://glama.ai/mcp/servers/Balanov/office-proof-mcp)

В [листинге Glama](https://glama.ai/mcp/servers/Balanov/office-proof-mcp) видны инструменты и оценка качества, а сервер можно проверить онлайн через MCP Inspector до установки.

## Установка

```bash
python -m pip install "office-proof-mcp[formulas]"
```

Опциональный extra `formulas` включает пересчёт формул Excel для `office_verify` и запись кешированных значений. Без него проверка формул в книгах с формулами возвращает `skipped`, а `proven` равен `false`; книги без формул всё равно проходят. Из клона репозитория: `python -m pip install -e ".[formulas]"`.

Требуется Python 3.10+ (CI гоняет 3.10 и 3.13 на Ubuntu, Windows и macOS). Числа бенчмарка ниже измерены на Python 3.14.7 под Windows 11.

## Настройка MCP-клиентов

Claude Code (`.mcp.json` в проекте):

```json
{
  "mcpServers": {
    "office-proof": {
      "command": "office-proof-mcp",
      "args": ["stdio"]
    }
  }
}
```

Codex (`~/.codex/config.toml`):

```toml
[mcp_servers.office-proof]
command = "office-proof-mcp"
args = ["stdio"]
```

Без консольного скрипта: `python -m office_proof_mcp stdio`.

Опциональный Streamable HTTP (только POST, ответ JSON или SSE, без сессий, по умолчанию слушает `127.0.0.1`):

```bash
office-proof-mcp http --host 127.0.0.1 --port 8765 --path /mcp
```

Переменные окружения:

| Переменная | Назначение |
|---|---|
| `OFFICE_PROOF_HOST`, `OFFICE_PROOF_PORT`, `OFFICE_PROOF_PATH` | Значения по умолчанию для HTTP-транспорта (`127.0.0.1`, `8765`, `/mcp`). |
| `OFFICE_PROOF_EVIDENCE_KEY` или `MCP_ATTEST_KEY` | HMAC-подпись записей доказательств. Если не задано, записи связаны хеш-цепочкой, но `evidence.signed` равен `false`. |
| `OFFICE_PROOF_HTTP_LOG=1` | Писать HTTP-лог в stderr (по умолчанию выключено). |

Поддержка протокола: `initialize` для `2025-06-18` и `2025-11-25`, плюс stateless-вызовы `2026-07-28` к `tools/list` и `tools/call` без `initialize`. Ошибки инструментов — это MCP-результаты с `isError: true`; неизвестный метод — JSON-RPC `-32601`; неизвестный инструмент — `-32602`. `tools/list` не импортирует `docx`, `openpyxl`, `pptx` и `formulas`.

## Инструменты

| Инструмент | Аргументы | Что делает |
|---|---|---|
| `docx_outline` | `path` | Превью абзацев (до 120 символов) и размеры таблиц. |
| `docx_find` | `path`, `term`, `match_case?`, `limit?` | Абзацы или ячейки таблиц с искомым термином; возвращает только совпадения с полным текстом. |
| `docx_paragraph` | `path`, `index` | Полный текст и стиль одного абзаца тела (индекс с 0). |
| `docx_table` | `path`, `index?` | Одна таблица как строки строк (с 0, по умолчанию 0). |
| `docx_create` | `path`, `content[]`, `title?`, `author?` | Создать `.docx` из блоков `heading`, `paragraph`, `bullets`, `table`, `page_break`. Возвращает квитанцию. |
| `docx_replace` | `path`, `index?`, `find?`, `replace?`, `text?` | Заменить абзац целиком (index + text) или подстроку (find + replace, можно ограничить index); падает, если ничего не найдено. Возвращает квитанцию. |
| `xlsx_sheets` | `path` | Имена листов и размеры использованного диапазона, без содержимого ячеек. |
| `xlsx_range` | `path`, `sheet`, `range?`, `include_formulas?` | Один прямоугольный диапазон как компактная сетка значений. |
| `xlsx_find` | `path`, `term`, `sheet?`, `match_case?`, `limit?` | Ячейки, чьё значение или формула содержит термин. |
| `xlsx_formulas` | `path`, `sheet?` | Каждая ячейка с формулой: лист, координата, текст формулы и кешированное значение. |
| `xlsx_create` | `path`, `sheets[]`, `properties?` | Создать `.xlsx` из листов и строк; формулы пересчитываются и кешируются, когда доступен бэкенд `formulas`. Возвращает квитанцию. |
| `xlsx_set_cells` | `path`, `sheet`, `cells[]` | Задать значения или формулы в одном листе (пересчёт и кеш с бэкендом, когда он доступен). Возвращает квитанцию. |
| `xlsx_rename_sheet` | `path`, `old_name`, `new_name` | Переименовать лист, сохранив ячейки и ссылки. Возвращает квитанцию. |
| `pptx_outline` | `path` | Заголовки слайдов, число фигур и размеры таблиц. |
| `pptx_slide` | `path`, `index` (с 1), `include_notes?` | Текст и таблицы одного слайда. |
| `pptx_create` | `path`, `slides[]`, `title?`, `author?` | Создать `.pptx` из описаний title/bullets/table/notes. Возвращает квитанцию. |
| `pptx_add_slide` | `path`, `title?`, `bullets?`, `table?`, `notes?` | Добавить слайд в конец. Возвращает квитанцию. |
| `office_verify` | `path`, `source?`, `references?`, `expected_sha256?` | Fail-closed проверка с хеш-цепочкой доказательств. |

## Демо-транскрипт (реальный запуск stdio)

Ниже — вывод живой сессии `office-proof-mcp stdio`. Пути сокращены до `demo/`, массив `evidence.records` опущен для краткости; все значения приведены дословно.

```text
→ initialize {"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{...}}
← {"protocolVersion":"2025-06-18","capabilities":{"tools":{"listChanged":false}},
   "serverInfo":{"name":"office-proof-mcp","version":"0.1.2","title":"office-proof-mcp"}, ...}
→ tools/list
← 18 tools: docx_outline, docx_find, docx_paragraph, docx_table, docx_create, docx_replace,
  xlsx_sheets, xlsx_range, xlsx_find, xlsx_formulas, xlsx_create, xlsx_set_cells,
  xlsx_rename_sheet, pptx_outline, pptx_slide, pptx_create, pptx_add_slide, office_verify

→ tools/call xlsx_create {"path":"demo/source.xlsx","sheets":[{"name":"Summary",
   "rows":[["Metric","Value"],["Revenue",120],["Profit",{"formula":"=B2-40"}]]}]}
← {"ok":true,"path":"demo/source.xlsx","sheets":["Summary"],"rows":3,"formula_cells":1,
   "cached_values_written":1,"uncached":[],
   "sha256":"73f1051345bcb3ac942fa1572c9055d222dd24dd1a557c50b212a350527e9a23"}

→ tools/call pptx_create {"path":"demo/deck.pptx","title":"Demo deck","slides":[
   {"title":"Numbers","bullets":["Revenue 120"],
    "table":{"rows":[["Metric","Value"],["Revenue","120"]],"header":true}}]}
← {"ok":true,"path":"demo/deck.pptx","format":"pptx","slides":1,
   "sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96"}

→ tools/call office_verify {"path":"demo/deck.pptx","source":"demo/source.xlsx"}
← {"proven":true,"format":"pptx",
   "artifact":{"path":"demo/deck.pptx",
               "sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96", ...},
   "checks":[
     {"id":"formulas","status":"skipped","blocking":false,
      "reason":"formula recomputation applies only to .xlsx workbooks"},
     {"id":"layout","status":"passed","blocking":true,
      "reason":"no layout findings in 1 slide(s)"},
     {"id":"consistency","status":"passed","blocking":true,
      "reason":"1 value(s) matched the source workbook across 1 comparison(s)",
      "evidence":{"comparisons":[{"slide":1,"shape":"Table","row":2,"column":2,
        "cell":"Summary!B2","deck_text":"120","deck_value":120.0,
        "workbook_value":120,"match":true}], ...}},
     {"id":"integrity","status":"passed","blocking":true,
      "reason":"package opens; 36 XML part(s) parsed; no external links, macros or embedded secrets"},
     {"id":"artifact","status":"passed","blocking":true,
      "reason":"sha256 recorded; artifact matches the verified bytes"}],
   "evidence":{"genesis":"0000000000000000000000000000000000000000000000000000000000000000",
     "head":"30d9f5a646bd64ca5dd7be7c02e93921e341a4db49cf86a471fd0e95880923f5",
     "signed":false, "report_digest":"...", "records":[ ... 5 chained records ... ]}}

→ tools/call pptx_add_slide {"path":"demo/deck.pptx","title":"Added after proof","bullets":["changed"]}
← {"ok":true,"path":"demo/deck.pptx","slides":2,"index":2,
   "sha256":"9a3ddbbf59ab128df10f8dcc853c53a83dbb9fdaab9fc185fcb62f8ed4d057d7"}

→ tools/call office_verify {"path":"demo/deck.pptx","source":"demo/source.xlsx",
   "expected_sha256":"6864ef1aaf8ce5c117fd102d1d08cb79ef2597465b0341b2dd02eee5d482ef96"}
← {"proven":false,"format":"pptx",
   "artifact":{"path":"demo/deck.pptx",
               "sha256":"9a3ddbbf59ab128df10f8dcc853c53a83dbb9fdaab9fc185fcb62f8ed4d057d7", ...},
   "checks":[
     {"id":"formulas","status":"skipped","blocking":false, ...},
     {"id":"layout","status":"passed","blocking":true,"reason":"no layout findings in 2 slide(s)"},
     {"id":"consistency","status":"passed","blocking":true, ...},
     {"id":"integrity","status":"passed","blocking":true,
      "reason":"package opens; 38 XML part(s) parsed; no external links, macros or embedded secrets"},
     {"id":"artifact","status":"failed","blocking":true,
      "reason":"sha256 does not match expected_sha256",
      "evidence":{"matches_expected":false, ...}}],
   "evidence":{"head":"7e9ed3d42e92fb17d3e3ede05fc55b688adec7c24f6574e7782c297450154b11", ...}}
```

Вторая проверка по-прежнему проходит по вёрстке, согласованности и целостности — единственным изменением был добавленный слайд — но дайджест артефакта больше не совпадает, поэтому `proven` равен `false`.

## Модель проверки

`office_verify` возвращает `{proven, format, path, artifact:{path, sha256, size_bytes}, checks:[...], evidence:{genesis, head, signed, report_digest, records}}`.

| Проверка | Применимость | Блокирующая | Что проверяет |
|---|---|---|---|
| `formulas` | `.xlsx` | да | Пересчитывает каждую ячейку с формулой через бэкенд `formulas` и сравнивает с кешированным значением. Отсутствующий кеш — провал; расхождение кеша и значения — провал. Бэкенд недоступен → `skipped`, никогда не `passed`. Книги без единой формулы проходят и без бэкенда. |
| `layout` | `.docx`, `.pptx` | да для docx/pptx; `skipped` для xlsx | PPTX: фигуры за пределами слайда, пустые контентные плейсхолдеры (дата/футер/номер слайда исключены), оценка переполнения текста в фигурах и ячейках таблиц, шрифты, не объявленные в теме/презентации. DOCX: рисунки за пределами страницы, оценка переполнения текстовых боксов, шрифты, не объявленные в fontTable/теме. |
| `consistency` | `.pptx` при переданном `source` | да | С `references`: сравнивает указанную фигуру/ячейку таблицы с ячейкой книги (`Sheet!B2`). Без `references`: сравнивает строки таблиц «метка/значение» со строкой книги, у которой совпала метка слева; неоднозначные или отсутствующие метки дают провал; таблица без сравнений даёт провал. `source` для не-pptx файлов даёт провал. |
| `integrity` | все | да | ZIP-пакет открывается, все XML-части парсятся, ошибки CRC, наличие обязательных частей, внешние ссылки, макросы и строки, похожие на секреты. |
| `artifact` | все | да | sha256 до и после проверки, стабильность во время проверки и совпадение с `expected_sha256`, если он передан. |

`proven` = `all(check.status == "passed" for check in checks if check.blocking)`. Доказательства — по одной записи на проверку, связанной от `GENESIS` через `mcp_attest.receipts` (`canonical`, `chain_hash`, `sign`): каждая запись содержит `prev`, `body`, `hash` и опциональную `sig`, если задан `OFFICE_PROOF_EVIDENCE_KEY` или `MCP_ATTEST_KEY`. `report_digest` связывает отчёт проверок и артефакта с цепочкой. Для строк таблиц «метка/значение» в поле `cell` указывается ячейка значения (справа от метки).

## Сравнение head-to-head

Записанные числа лежат в [`bench/head_to_head.json`](bench/head_to_head.json); пересобрать: `python bench/head_to_head.py --out bench/head_to_head.json`. Конкуренты установлены в изолированные виртуальные окружения:

| Конкурент | Версия | Инструментов в `tools/list` |
|---|---|---|
| `office-word-mcp-server` | 1.1.11 | 54 |
| `office-powerpoint-mcp-server` | 2.0.7 (mcp 1.30.0; требует `mcp<2`) | 37 |
| `excel-mcp-server` | 2.6.2 | 46 |

Окружение: Python 3.14.7, Windows-11-10.0.28020-SP0. Все вызовы ниже сделаны по реальному MCP stdio на одних и тех же сгенерированных файлах корпуса.

### Ось A — токены на эквивалентное чтение

Метрика: токены `tiktoken` `o200k_base` по всем текстовым блокам результатов инструментов, необходимых для выполнения задачи, включая обязательные вызовы обнаружения/открытия у конкурента. Корпус: small = DOCX на 40 абзацев с 4 абзацами `zephyr` и таблицей 5x4, PPTX на 3 слайда (целевой слайд 2), XLSX на 40 строк (11 ячеек с формулами); large = DOCX на 700 абзацев с 6 абзацами `zephyr`, PPTX на 40 слайдов (целевой слайд 25), XLSX на 2000 строк (251 ячейка с формулами на листах `Data` и `Summary`).

| Задача | Размер | office-proof-mcp | Путь конкурента | Токены конкурента | Конкурент ÷ наши |
|---|---|---|---|---|---|
| Найти абзацы с `zephyr` (`docx_find`) | small | 130 | Word `find_text_in_document` | 220 | 1.69× |
| | large | 188 | Word `find_text_in_document` | 310 | 1.65× |
| Первая таблица (`docx_table`) | small | 159 | Word `get_document_text` | 835 | 5.25× |
| | large | 159 | Word `get_document_text` | 12 065 | 75.88× |
| Целевой слайд (`pptx_slide`) | small | 32 | PowerPoint `open_presentation` → `extract_slide_text` | 164 (63 + 101) | 5.125× |
| | large | 32 | PowerPoint `open_presentation` → `extract_slide_text` | 164 (63 + 101) | 5.125× |
| Все ячейки с формулами (`xlsx_formulas`) | small | 298 | Excel `describe_workbook` → `read_range(mode="formulas")` | 978 (54 + 894 + 30) | 3.28× |
| | large | 7 259 | Excel `describe_workbook` → `read_range(mode="formulas")` | 46 265 (55 + 38 084 + 8 095 + 31) | 6.37× |

| Конкурент | Агрегат small | Агрегат large | Цель на large | Цель достигнута |
|---|---|---|---|---|
| `office-word-mcp-server` 1.1.11 | 3.65× | **35.66×** | ≥ 5× | да |
| `office-powerpoint-mcp-server` 2.0.7 | 5.125× | **5.125×** | ≥ 5× | да |
| `excel-mcp-server` 2.6.2 | 3.28× | **6.37×** | ≥ 5× | да |

Как считаются эквивалентность и токены:

- Word find/table и слайд PowerPoint: в выводе должны присутствовать все уникальные маркеры эталонного ответа (а `docx_find` должен сообщить ожидаемое число вхождений). Excel: исходный вывод должен восстанавливать точное множество `(sheet, cell, formula)` — у нас из JSON-списка `formulas`, у конкурента из каждой пары `range` + `values` с помощью `openpyxl.utils.cell.range_boundaries` (сетка не печатает координаты, но позиции ячеек определяются диапазоном).
- Задача учитывается, только если обе стороны прошли проверку эквивалентности. Все четыре задачи учтены на обоих размерах; ни одна не исключена.
- У Word нет отдельного инструмента чтения таблиц, поэтому ближайший — `get_document_text` (возвращает весь документ вместе с ячейками таблиц и не требует вызова обнаружения). В PowerPoint `open_presentation` нужен для получения `presentation_id`, а в Excel `describe_workbook` нужен для обнаружения имён листов; оба вывода включены в токены конкурента. `read_range` листался через `next_range`, пока лист не исчерпан.
- Честные оговорки: не каждая отдельная задача достигает 5× (поиск в Word — 1.65×; Excel на маленькой книге — 3.28×), и агрегат на маленьких документах у Word и Excel ниже 5×. PowerPoint проходит цель 5× совсем немного (5.125×). Большой агрегат Word определяется задачей чтения таблицы, где единственный путь конкурента выгружает весь документ.

### Ось B — обнаружение дефектов

13 дефектных фикстур в семи группах и 8 чистых фикстур; каждая проверяется через MCP `office_verify` на заново собранном корпусе (`bench/corpus.py`). Дефектная фикстура считается обнаруженной, только если `proven` равен `false` **и** ожидаемая проверка имеет статус `failed`. Чистая фикстура считается ложной тревогой, если `proven` не `true`.

| Группа фикстур | Дефектов | Обнаружено | Ожидаемая проверка | Чистых | Ложных тревог |
|---|---|---|---|---|---|
| Неверный кеш формулы (один и два листа) | 2 | 2 | `formulas` | — | — |
| Переполнение текста PPTX (перенос и неразрывная строка) | 2 | 2 | `layout` | — | — |
| Фигура за пределами слайда (отрицательный left, ниже низа) | 2 | 2 | `layout` | — | — |
| Пустой контентный плейсхолдер | 1 | 1 | `layout` | — | — |
| Необъявленный шрифт (PPTX и DOCX) | 2 | 2 | `layout` | — | — |
| Расхождение колоды с источником (таблица меток и явная ссылка) | 2 | 2 | `consistency` | — | — |
| Подмена после проверки (XLSX и PPTX) | 2 | 2 | `artifact` | — | — |
| Чистые фикстуры DOCX / XLSX / PPTX | — | — | — | 8 | 0 |
| **Итого** | **13** | **13 (100%)** | | **8** | **0 (0%)** |

В каждом отчёте было 5 записей доказательств, связанных хеш-цепочкой (`evidence.records`). Порог: обнаружение ≥ 90% (факт 100%), ложные тревоги ≤ 10% (факт 0%).

Скан конкурентов: имена и описания из `tools/list` искались по шаблону `verify|validat|proof|audit|checksum|sha256|overflow|integrity`. Ни у одного конкурента нет fail-closed проверки файла целиком, поэтому никто не добавлен в знаменатель доли обнаружения:

| Конкурент | Совпавшие инструменты | Классификация |
|---|---|---|
| Word | `validate_document_footnotes`, `add_footnote_robust` | валидатор только сносок; помощник вставки сносок с проверкой входа |
| PowerPoint | `manage_text` | помощник форматирования/валидации текстовых прогонов |
| Excel | `trace_formula`, `describe_sheet`, `add_data_validation` | помощник аудита формул (без доказательства файла и хеша); читатель метаданных листа; добавление правил валидации данных |

### Ось C — запись на свежих копиях

Каждая задача выполнялась на своей свежей копии фикстуры, собранной через `python-docx`, `openpyxl` и `python-pptx`; успех проверяется чтением сохранённого файла этими же библиотеками, а не нашими читателями.

| Задача | office-proof-mcp | Результат | Ближайший путь конкурента | Результат |
|---|---|---|---|---|
| Excel: задать `D2` = `=B2*C2` | `xlsx_set_cells` (1 вызов) | pass | Excel `write_range` в `D2` с `[["=B2*C2"]]` (1 вызов) | pass |
| Word: заменить абзац с индексом 3 на `Replaced paragraph text.` | `docx_replace` (1 вызов) | pass | Word `get_paragraph_text_from_document` → `search_and_replace` (2 вызова) | pass |
| PowerPoint: добавить слайд с таблицей 2x2 | `pptx_add_slide` (1 вызов) | pass | PowerPoint `open_presentation` → `add_slide` → `add_table` → `save_presentation` (4 вызова) | pass |
| Excel: переименовать лист `Data` → `Renamed`, сохранив `A1` | `xlsx_rename_sheet` (1 вызов) | pass | Excel `rename_sheet` (1 вызов) | pass |

Счёт: office-proof-mcp **4/4**; `office-word-mcp-server` 1/1; `office-powerpoint-mcp-server` 1/1; `excel-mcp-server` 2/2. Запись в Excel равна по числу вызовов; Word и PowerPoint требуют меньше вызовов у нас. Ось C измеряет, приземлилась ли правка; только `office_verify` (ось B) добавляет доказательство после записи.

## Чего сервер не делает

- Не создаёт, не запускает и не подписывает макросы VBA; макросы в существующих файлах только попадают в отчёт проверки целостности.
- Не рендерит и не экспортирует PDF/картинки, никогда не запускает Microsoft Office.
- Не является DLP, системой классификации или редактирования секретов; скан секретов в `integrity` — это best-effort проверка пакета.
- Нет пагинации DOCX и постранично точной вёрстки: `layout` для DOCX покрывает только рисунки за пределами страницы, оценку переполнения текстовых боксов и необъявленные шрифты.
- Нет проверки вёрстки диаграмм и визуальных пересечений; переполнение текста оценивается по размеру шрифта и ширине символов, а не по реальным метрикам шрифта.
- Согласованность поддерживает только явные `references` или таблицы «метка/значение», чьи метки строк находятся в книге-источнике (метка слева, значение в ячейке справа); неоднозначные или отсутствующие метки дают fail-closed.
- Без бэкенда `formulas` пересчёта нет: проверка формул возвращает `skipped`, а `proven` равен `false` для книг с формулами.

## Безопасность

- Только локальные пути: `resolve_local_path` отвергает пустые значения, URL (`://`) и NUL-байты; раскрывает `~` и разрешает относительные пути от рабочего каталога процесса сервера.
- Нет сетевых вызовов, телеметрии, автоматизации Office и исполнения макросов.
- Запись идёт через временный файл-сосед и `os.replace` (`atomic_save`); при ошибке временный файл удаляется, поэтому неудачная запись не оставляет полузаписанную цель.
- Доказательства связаны хеш-цепочкой от `GENESIS` (SHA-256 по каноническому JSON через `mcp-attest`). Задайте `OFFICE_PROOF_EVIDENCE_KEY` или `MCP_ATTEST_KEY`, чтобы добавить HMAC-подписи (`evidence.signed: true`). Без ключа цепочка защищает только от случайных правок; кто угодно может пересчитать новую цепочку, поэтому используйте ключ, когда доказательства покидают машину.
- HTTP-транспорт по умолчанию слушает `127.0.0.1`, принимает только POST, ограничивает тело 4 МиБ и не имеет сессий и аутентификации. Не выставляйте его в недоверенные сети.
- Входные файлы парсятся в процессе библиотеками `python-docx`, `openpyxl`, `python-pptx` и опционально `formulas`; относитесь к недоверенным файлам Office с той же осторожностью, что и к любому недоверенному входу этих библиотек.

## Тесты, CI и воспроизведение

- `python -m unittest discover -s tests -v` — 45 тестов: инъекция кеша OOXML, инструменты чтения и правки docx/xlsx/pptx, проверки layout/consistency/integrity, проверки формул, fail-closed верификация и проверка квитанций доказательств, версии протокола/ошибки/ленивые импорты, stdio и HTTP транспорты, помощники бенчмарка.
- `python bench/head_to_head.py --out bench/head_to_head.json` — полный трёхосевой бенчмарк. Нужен `tiktoken` (`python -m pip install -e ".[bench]"`); три конкурента ставятся в изолированные окружения `.venv-incumbents/<slug>` при первом запуске (бенчмарк автоматически ставит `mcp<2` для PowerPoint, если свежая установка не стартует).
- `python bench/head_to_head.py --defects-only --check` — только ось B, без конкурентов и `tiktoken`; выходит с ненулевым кодом, если пороги обнаружения или ложных тревог не выполнены. CI гоняет это и юнит-тесты на Ubuntu, Windows и macOS с Python 3.10 и 3.13 (см. `.github/workflows/ci.yml`).

## Лицензия

MIT — см. [LICENSE](LICENSE).
