# Финальная приёмка (T8): повтор шага 5 на объединённом инструменте

Проверка выполнена на тех же 11 книгах finished job (`КП-1…КП-10`, `ЛСУ_НОВ`)
в объединённом репозитории: сохранённый вывод макроса → `project/anonymised-project.json`
→ Structural-Scheme (`src/core.js`, `src/placement.js`) → генератор ТКП (`tkp/`).
Все ответы владельца D1–D9 приняты и отражены в файлах проекта (формулировки решений — в git-истории).

Команды приёмки (все зелёные):

```sh
python3 acceptance/tools/verify_acceptance.py
node --test tests/placement-match.test.js
node --test tests/acceptance.test.js
node --test tests/project-file.test.js
python3 tools/import_macro_dump.py --check
python3 tools/build_catalog.py --check
python3 tkp/work_lines.py
PYTHONPATH=tkp python -m unittest tkp/tests/test_project_tkp.py tkp/tests/test_catalog.py tkp/tests/test_work_lines.py
npm test
```

| Объект сравнения (шаг 5) | ТЗ / «как построено» | Объединённый инструмент | Расхождение и причина |
|---|---|---|---|
| Число шкафов | ТЗ Табл. А.1 + 4.11: 114 (+5 ШС = 119) | `project/cabinets = 25`, `tkp.G10 = 25`, `scheme.autoCabs = 11` групп, JS `placement` по 11 книгам = **25/25**; `D21 == used_cabinets` на всех 11 | **D8 (решено):** поставляем только 25 шкафов АСУ ТП; 27 ШУСО, 9 ШПР, 59 ШЧРП и пр. в объём не входят. **B09/D8** |
| Позиций на шкаф | §3.2: 25 шкафов, `КП-1` 92/98/37 | `placement.total_items = 1539`; **1 539/1 539 позиций item-by-item** совпадают с `macro_dump.json` в `src/placement.js` (11/11 книг, 200/200 реек); `КП-1` первая `PS.4/24 / cab 1 / rail 1 / F1 / 1125.00 мм` | Расхождений нет. 12 непустых строк кэша `1!D23:D56` (`23–26, 41–46, 48, 56`) вне `defRows`: в `placement` их нет, в `specification` они хранятся с `cabinet = null` и `status = derived`. **B10** |
| Строк спецификации | кэш `1!D23:D56` = 206 строк / 4 408 шт. / 20 артикулов | `project.specification` = **206 / 4 408 / 20**; `КП-1` = 19 строк / 775 шт.; `PROJECT-TKP PASS: 206 rows / 4408 qty / 20 articles` | Расхождений с кэшем нет. ТКП читает единый файл проекта через `read_project` (`-p`), а не пустые листы 1–17 шаблона. Отправленного ТКП нет — его создание и есть задача (D1). **B13/D1** |
| Модули УСО | ТЗ Табл. 4.11 (DI 32 / DO 32 / AI 16 / AO 8): DI 129, DO 44, AI 179, AO 122 + ЗИП | BOM/placement: `KDI.8DC24 = 491`, `KDO.8SR = 165`, `DIO.64.CLD = 76`, `AIO.1.16/2 = 178`, `AIO.1.00/2 = 297`, `AIO.1.16/0 = 1`; `G14=3205`, `G15=1064`, `G12=2257`, `G13=759` | Платформа АРКС400 (реле по 8 каналов + 20 % резерв + разнесение барьеров), пересчёт разрешён ТЗ §4.1.14.2. **B07** |
| HART-мультиплексоры / ЦП | ТЗ 4.11: 92 HART-мультиплексора, 22 ЦП | `TREI S240HC-0 = 92`, `АРКС400.P410 = 22` в `specification` и `placement` | **Совпадение 92/92 и 22/22** — якорь сверки, расхождений нет |
| Конвертеры интерфейсов | ТЗ §4.1.13.2 (с. 22) запрещает преобразователи в шкафах ПТК | `tDS-718 CR = 92 шт.` (`1!D48`, по одному на мультиплексор) | **D7 (решено):** это согласованное расхождение с ТЗ; 92 сохранены, раскладка и спецификация не пересчитываются. **B12/D7** |
| Коммутаторы / Ethernet | `AF8 = 79` (КП-1), всего 322 линка | `links[L1].count = 322`; `D38 = 0` (`YN-SI2700AE RM`) в 11 книгах | Коммутатор не учтён в finished job; 322 считают интерфейсы `AF:AJ` и входят в `G16 = 920`. **B11, D5** |
| Работы ТКП | `Сводная спецификация!G21:G25` | Агентом из проекта (D5): `G10=25`, `G12=2257`, `G13=759`, `G14=3205`, `G15=1064`, `G16=920` (322 + 598 Ethernet), `G18=1` → `G21=15 361 639,88`, `G22=18 775 337,63`, `G23=1 400 000`, `G24=5 250 000,00`, `G25=300 000`, итого **41 086 977,50** (`WORK-LINES PASS`) | Пустые входы шаблона заполнены драйверами из файла проекта; `G16` — все цифровые сигналы по всем 25 шкафам (D4/D5), HART 1386 — аналоговый, отдельно. **B04/B05/D5** |
| Вибромониторинг | ТЗ А.2: **598** каналов | Нет поля в IO, но `links[L4]` = `Ethernet`, `status = stated`, 598; включены в `G16 = 920` | **D4 (решено):** идут по Ethernet; отдельного шкафа ШВМ нет (D8). **B06/D4** |
| Частотно-импульсные входы | ТЗ Табл. Д.1 №6: весы, расходомеры, плотномеры (импульсы) | `AC8 = AD8 = 0` во всех 11 книгах; новых сигналов нет | **D9 (решено):** приборы относятся к системе мониторинга, которую мы не поставляем. **B08/D9** |
| Система кодирования / теги | ТЗ §4.1.13.4, §4.3.2.3 (KKS у Заказчика) | Поля `tag` и `tag_pattern` удалены; `row_id` answer key | **D2 (решено):** для ТКП по АСУ ТП система кодирования не нужна. **B01/D2** |
| Атрибуты ГОСТ и Exi | ГОСТ Р 59795-2021 §8.1.2/§8.2.2; взрывозоны не выявлены | Все пробелы (`null`) помечены `assumed` с источником и пометкой `D3 допущение`; `Exi = false` `assumed` | **D3 (решено):** в этом ТЗ информации нет, делать допущения; `ask_customer` в answer key не используется. **B03/B08/D3** |
| Каталоги `Service` × `PriceBook_PLC` | Внешний join по артикулу | `project/catalog.json`: 95 / 75, точный join 36 общих, **59 только Service**, **39 только PriceBook**, **34/35 расхождений описаний**, **27 артикулов с `` ` ``**; `owner_decisions` фиксируют канонические `25 000 тегов` и `320 000` | **D6 (решено):** `PriceBook_PLC` и `Service` правит только владелец, исходники не менялись; `АРКС400.AIO.3.12/0.CLU2` остаётся без цены (`ask_customer`) до добавления владельцем. **B15/D6** |
| Полнота сигналов и происхождение | 9 819 строк answer key; каждый вход со `status`/`source` | 115 классов, 9 819 = 8 899 физических с резервом + 920 цифровых; sha256 `9f66e0ef1eb124b463ca7ad098c00b1f3c46f257ecffcfc3d9592b0c82450fa5`; `core.normalizeState`/`serializeState` round-trip без потерь | Расхождений нет; происхождение сохранено на каждом значении |

Итог: открытых вопросов нет (все D1–D9 с ответами владельца).
Все измеримые расхождения шага 5 либо устранены (1 539/1 539 позиций, 206/4 408 строк,
92/92 и 22/22 якоря, 5 строк работ по `G16 = 920`), либо зафиксированы как
согласованные решения владельца (25 шкафов D8, `tDS-718 CR` D7, каталожные
различия и неизвестная цена D6). Gate-команда T8:
`node --test tests/acceptance.test.js && python3 acceptance/tools/verify_acceptance.py`
→ `ACCEPTANCE PASS …` и `ALL ACCEPTANCE FIXTURES PASS`.

---

## Продолжение (T9–T12): ТЗ → входы, Excel, реестр сигналов, Word ТКП

На тех же 11 книгах finished job и `acceptance/data/tz_text.txt` (`TZ-ANON-001`, стр. 34/47/54)
добавлены четыре сквозных гейта; архитектурные решения A1–A4 зафиксированы в
git-истории, открытых вопросов нет.

```sh
python3 tools/extract_tz.py --check
python3 tools/write_positions.py --check
python3 tools/build_signal_map.py --check
python3 tools/build_tkp_full.py --check
```

| Шаг | Вход → выход | Приёмка | Ограничение / решение |
|---|---|---|---|
| T9 | `tz_text.txt` → `acceptance/data/tz_extraction.json` (11 пар, 12 итогов А.2, 5 якорей) | `TZ-EXTRACT PASS … 0 mismatches`; 9 819 строк answer key, 25 шкафов, `G16=920`, 92 HART mux / 22 CPU | A1: детерминированное извлечение проверяемых таблиц; поименные строки сигналов не выдумываются (D2/D3) |
| T10 | `io_inputs.json` + `placement.json` → 11 IO-листов + 11 листов расположения | `EXCEL-WRITE PASS … D21=25; 1539/1539 items match saved macro output; KP-1 92/98/37` | A2: `openpyxl`, без Windows COM, исходные `.xlsm` не перезаписываются; фигуры VBA не генерируются |
| T11 | `signals_answer_key.csv` + `placement.json` → `project/signal_map.json` | `SIGNAL-MAP PASS: 9819/9819 rows; 8899 physical -> family placement; 920 digital -> Ethernet (D4/D5); channel=null; 5248 relay channels >= 5176 DI/DO with reserve` | A3: привязка по семейству модуля; номера клемм не выдумываются (`channel=null`) |
| T12 | `project/anonymised-project.json` + `placement.json` → `ТКП_полный.docx` | `TKP-FULL PASS: docx; Num=TZ-ANON-001; 206 spec rows; 25 cabinets / 200 rails / 1539 items; G16=920; total 41086977.50` | A4/D6: база `tkp/generate_tkp.py -p`, закладки и Приложение 3; `PriceBook_PLC`/`Service` и цены новых артикулов за владельцем |

Все четыре команды входят в корневой `.github/workflows/merged-ci.yml` (job `acceptance-t9-t12`).

---

## Продолжение (T13–T16): исходный PDF, настоящие .xlsm, раскладка реек, VBA-модуль

Добавлено к приёмке E.11–E.13; решения A5–A7 зафиксированы в git-истории.

```sh
python3 tools/anonymise_tz.py --check
python3 tools/fill_books.py --check
python3 tools/build_tkp_full.py --check
python3 tkp/tools/sync_assets.py --check
```

| Шаг | Вход → выход | Приёмка | Решение |
|---|---|---|---|
| T13 | `АСУ_ТП.pdf` (55 с.) → `acceptance/data/tz_text.txt` (стр. 34/47/54) | `TZ-ANON PASS … 7883 байт, байт-в-байт == tz_text.txt; TZ-ANON-001` | A5: `pypdf==7.4.2`, T9 воспроизводим из исходного PDF |
| T14 | 11 исходных `.xlsm` + `placement.json` → `project/filled/*.xlsm` | `BOOK-FILL PASS: 11 books; 1539/1539 items item-by-item vs macro_dump; D21=25; 25 cabinets; 200 rails; «1»/«Service»/vbaProject.bin unchanged` | A6: `openpyxl(keep_vba=True)`, исходники не перезаписываются |
| T15 | `placement.json` → таблица «Раскладка по рейкам» в Word | `TKP-FULL PASS … 25 cabinets / 200 rails / 1539 items / 189209 mm used …` | A4: 200 строк из `placement[].rails`, фигуры VBA не выдумываются |
| T16 | `tkp/Module1.bas` → встроенный модуль `Gen_TKP.xlsm` (`vbaProject.bin`) | `python3 tkp/tools/sync_assets.py --check` → «Assets are in sync."; Module1.bas 30 253 байт / 629 строк, UTF-8 | A7: модуль лежит в репозитории текстом; sync_assets (синхронизация + `--check`, покрытие — `tkp/tests/test_sync_assets.py`) держит встроенный VBA равным `Module1.bas` и исключает потерю кириллицы при сохранении; проверка в наборе тестов tkp |

---

## Продолжение (T17–T19): полный реестр сигналов, сводка в UI, одна команда

Добавлено к приёмке E.14–E.16; решения A8–A9 зафиксированы в git-истории.

```sh
python3 tools/write_signal_register.py --check
npm run build:all && npm test
python3 tools/verify_all.py
```

| Шаг | Вход → выход | Приёмка | Решение |
|---|---|---|---|
| T17 | `signals_answer_key.csv` + `signal_map.json` → `project/signal-register.xlsx` | `SIGNAL-REGISTER PASS: 9819 rows × 79 cols; 206199 statuses (assumed 161713 / stated 44486 / ask_customer 0); 8899 physical / 920 Ethernet; channel=null; no tag coding` | A8: все 21 атрибут ГОСТ со `status`/`source` + привязка, без тегов и выдуманных клемм |
| T18 | `project/anonymised-project.json` → вкладка «Сводка проекта» в `index.html` | `TZ-ANON-001`, 25 / 1539 / 9819 / 115 / 920 / `2257/759/3205/1064/920`; `npm test` 140/140 | A9: только чтение `state.sections`/`mergedSummary`, v1 и геометрия не меняются |
| T19 | все фикстуры → 15 гейтов | `VERIFY-ALL PASS: 15/15 gates (T1–T29)` | Одна локальная команда; в CI джобы `python` (verify_all, 15 гейтов), `node`, `coverage`, `audit` |

---

## Продолжение (T20–T22): реестр в книгах, позиции в Word, приёмка загруженного ТЗ

Добавлено к приёмке E.17–E.19; решения A10–A11 зафиксированы в git-истории.

```sh
python3 tools/fill_books.py --check
python3 tools/build_tkp_full.py --check
python3 tools/ingest_tz.py && python3 tools/ingest_tz.py --check
python3 tools/verify_all.py
```

| Шаг | Вход → выход | Приёмка | Решение |
|---|---|---|---|
| T20 | 11 `.xlsm` + `signals_answer_key.csv` + `signal_map.json` → `project/filled/*.xlsm` с листом «1 реестр сигналов» | `BOOK-FILL PASS: 11 books; 1539/1539 items item-by-item vs macro_dump; D21=25; 9819/9819 signal rows; 25 cabinets; 200 rails; «1»/«Service»/vbaProject.bin unchanged` | A10: поименный IO list в каждой книге по КП, исходники не меняются |
| T21 | `placement.json` → таблица «Позиции модулей» в Word | `TKP-FULL PASS … 1539 items / 189209 mm used; 5248 relay channels; G16=920; total 41086977.50` | A10: 1 539 строк / 5 248 каналов item-by-item |
| T22 | загруженный PDF ТЗ → `acceptance/data/tz_ingest_report.json` | `TZ-INGEST PASS: АСУ_ТП.pdf (55 с.); страницы {'47': 47, '34': 34, '54': 54}; 11 пар / 12 итогов / 5 якорей; 0 mismatches с проектом` | A11: страницы ищутся по маркерам, расхождения фиксируются в JSON, а не подменяются числами |
| T19 | все фикстуры → 15 гейтов | `VERIFY-ALL PASS: 15/15 gates (T1–T29)` | Одна локальная команда; в CI джоб `python` (verify_all, 15 гейтов) |

---

## Продолжение (T23–T25): сигнал-структура в Word, шкафы в UI, синхронизация из PDF

Добавлено к приёмке E.19–E.21; решения A11–A12 зафиксированы в git-истории.

```sh
python3 tools/build_tkp_full.py --check
npm run build:all && npm test
python3 tools/ingest_tz.py --sync
python3 tools/verify_all.py
```

| Шаг | Вход → выход | Приёмка | Решение |
|---|---|---|---|
| T23 | `signal_classes` → таблица «Структура сигналов» в Word | `TKP-FULL PASS … 115 signal classes / 9819 rows; 5248 relay channels; G16=920; total 41086977.50` | A12: 115 строк с ГОСТ-разделом, резервом, статусом и источником |
| T24 | `project/anonymised-project.json` → таблица 25 шкафов в UI | `data-testid="merged-cabinets"` 25 строк, `KP-1-C1 … 752`; `npm test` 140/140 | A12: только чтение `state.sections`, `src/core.js` не меняется |
| T25 | загруженный PDF → `tz_text.txt` + `tz_extraction.json` | `TZ-SYNC … (7883 байт)`; `TZ-ANON PASS …`, `TZ-EXTRACT PASS …`, 0 mismatches | A11: `--sync` пишет входы только при `status=matched` |
| T19 | все фикстуры → 15 гейтов | `VERIFY-ALL PASS: 15/15 gates (T1–T29)` | Одна локальная команда; в CI джоб `python` (verify_all, 15 гейтов) |
