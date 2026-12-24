# AGENTS.md — с чего начать агенту

Конфигуратор раскладки модулей АРКС400: `Module1.bas` (Excel VBA) читает
листы «1» и «Service», раскладывает железо шкафов по DIN-рейкам и рисует
схему на листе «1 расположение». Язык репозитория — русский: код, сообщения,
документация, коммиты.

## Порядок чтения

1. `README.md` — контракт листов, алгоритм, ошибки. Начни с карты «С нуля»
   в начале; дальше читай точечно, разделами задачи, не целиком.
2. Задача про укладку → `tools/plan-spec.py`; про разбор чисел →
   `tools/parse-spec.py`. Это исполняемые зеркала алгоритма (канон
   поведения), а не тесты VBA.
3. `Module1.bas` — только нужные процедуры (карта процедур — в README, индекс
   даст `iconv -f cp1251 -t utf-8 Module1.bas | grep -nE "^(Private|Public) (Sub|Function)"`),
   не файл целиком.

## Ловушки

* `Module1.bas` — Windows-1251 + CRLF. `grep`/`cat` дадут кашу вместо имён;
  читать: `iconv -f cp1251 -t utf-8 Module1.bas`. Править — только с
  сохранением cp1251 + CRLF (побайтовый патч либо экспорт/импорт через
  VBE); чистоту кодировки и окончаний строк проверяет `tools/vba-lint.py`
  (E01/E02). UTF-8-копию файла рядом не создавать — это молчаливое
  дублирование, которое обязательно разойдётся с оригиналом.
* `Example.xlsm` — бинарник, не открывать и не править вслепую: его
  значения, лист Service и `Module1` внутри (`vbaProject.bin`) сверяет
  `tools/check-example.py`. Книга правится в Excel; единственное исключение —
  код: `python3 tools/check-example.py --sync` кладёт в книгу `Module1.bas`
  без Excel (листы и значения не меняются, кэш компиляции сбрасывается).
* Правило зеркал: меняешь `Module1.bas` — тем же коммитом обнови
  `tools/*-spec.py`, `tools/domain-spec.py` (SPEC-модель строк) и
  `README.md`; иначе `tools/domain-spec.py` упадёт. Механические фрагменты
      README («Запасные ширины», диапазон `defRows`) перегенерирует
      `python3 tools/domain-spec.py --sync` — строго идемпотентен; заодно
      `--sync` обновляет книгу (вызывает `tools/check-example.py --sync`,
      в `Example.xlsm` меняется только `vbaProject.bin`). Отдельно книгу
      обновляет `python3 tools/check-example.py --sync` — иначе упадёт
      `tools/check-example.py` (`Module1` в `Example.xlsm` отстанет).

## Перед push

    python3 tools/check-all.py --quiet

Те же шаги, что в CI; полный вывод — без `--quiet`. Локально можно
включить хук: `git config core.hooksPath io-vba/.githooks`. CI падает только на
ошибках `E*` линтера, но предупреждения `W*` держим нулём.

## Что править

| Задача | Файлы |
|---|---|
| Укладка: рейки, шкафы, планировщик | `Module1.bas` (`TryPlaceGroupInCab`, `TryPlanBlocks`, `SearchBlocks`, `TryPlacePartialSplit`) + `tools/plan-spec.py` + README «Алгоритм» |
| Строка 47 (мультиплексор, 0 каналов), пул аналоговых каналов | `Module1.bas` (`ЭтоМультиплексор`, `РаспределитьАналоговыеБарьеры`, `РаспределитьМультиплексоры`, `УпорядочитьАналоговуюГруппу`) + SPEC в `tools/domain-spec.py` + README «Алгоритм» и таблицы ошибок/предупреждений; `tools/plan-spec.py` не трогать — планировщику важен только порядок элементов в `items`. Строка 48 удалена — не возвращать |
| Разбор чисел из текста | `ЧислоИзТекста`, `ИзвлечьЧисло`, `ТестРазбораЧисел` + `tools/parse-spec.py` + README «Разбор чисел» |
| Новая ошибка / предупреждение | `Module1.bas` + таблицы «Ошибки» / «Предупреждения» в README |
| Константы: `PLAN_*`, `MAX_*`, `defRows`; доменная модель строк | `Module1.bas` + зеркала + SPEC в `tools/domain-spec.py` + README — сверит `domain-spec.py` (`--check`; `--test` — симуляция проходов 1–4) |
| Новый инструмент в `tools/` | сам инструмент + `STEPS` в `tools/check-all.py` + шаг CI + раздел «Проверки» README + вывод в UTF-8 последними строками |
| CI, actions, хуки | `../.github/workflows/merged-ci.yml` (джоб `io-vba`), `.githooks/pre-commit` |
| Пример книги | `Example.xlsm` правится в Excel + «Значения примера» в README (сверит `check-example.py`); код `Module1` в книге обновляет `python3 tools/check-example.py --sync` |
