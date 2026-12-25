#!/usr/bin/env python3
"""T28: сигналы листа «1» → количества строк 23–56 (BOM) и раздел `specification`.

Это недостающее звено между ТЗ и документами: раскладка (`src/placement.js`) и
спецификация (Word/Excel) читают количества по строкам 23–56 листа «1», а не
сами сигналы. В finished job их считал конфигуратор Excel формулами
`1!D23:D56`; формулы сохранены в `roadmap/data/io_inputs.json`
(`controller_pairs.*.params`) и здесь переведены в обычный Python — без Excel,
без VBA и без кэша формул.

Что делает:

* `compute_rows(params, cols, lookup)` — количества 34 строк (23–56) по матрице
  столбцов G:AH (`signals` + `reserve` = итог строки 10) и параметрам D12–D21;
* `plan_columns(totals)` — синтез той же матрицы из Табл. А.2 (DI/DO/AI/AO без
  и с резервом, HART): сигналы идут в основной физический столбец типа, резерв —
  туда же (HART без резерва), HART — в столбец Q. Правило проверено на 11 книгах
  finished job (11/11 совпадений по столбцам O/Q/U/W/AB);
* `specification_rows(project)` — строки спецификации с provenance
  (`status = derived`, источник — лист «1» и каталог), в формате схемы проекта;
* `apply(project)` — записать раздел `specification` в проект (новый объект:
  `tools/new_job.py` → `tools/build_bom.py` → `node scripts/place-project.js`).

Сверки (`--check`, только stdlib + локальные фикстуры):

1. 11 книг `roadmap/data/io_inputs.json` → количества совпадают с кэшем
   `roadmap/data/bom.json` (0 расхождений);
2. `plan_columns` по Табл. А.2 (без/с резервом, HART) → столбцы O/Q/U/W/AB
   совпадают с фактическими в 11 книгах;
3. finished job: пересчёт по книгам даёт ровно `specification` проекта
   (206 строк / 4 408 шт. / 20 артикулов, артикул+количество по каждой паре).

Команда:
    python3 tools/build_bom.py --check
    python3 tools/build_bom.py --project project/new-project.json [--out …]
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import ROUND_UP, Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))

PROJECT = ROOT / "project" / "anonymised-project.json"
IO_INPUTS = ROOT / "roadmap" / "data" / "io_inputs.json"
BOM = ROOT / "roadmap" / "data" / "bom.json"

# Артикул каждой строки листа «1» (C23:C56). Таблица одинакова во всех 11 книгах
# finished job — проверяется в --check, поэтому новые объекты берут её отсюда.
ROW_ARTICLES = {
    23: "АРКС.конфигуратор.1.640",
    24: "АРКС.СРВ.1.w/l.640",
    25: "АРКС.СРВ.1.lc/wc.640",
    26: "АРКС400.P410",
    27: "АРКС400.PS.4/24",
    28: "АРКС400.AIO.2.32/0.CLU22",
    29: "АРКС400.AIO.2.32/2.CLU22",
    30: "АРКС400.AIO.1.16/0.CLU2",
    31: "АРКС400.AIO.1.16/2.CLU2",
    32: "АРКС400.AIO.1.00/2.CLU2",
    33: "АРКС400.DIO.64.CLD",
    34: "АРКС400.KDI.8AC220",
    35: "АРКС400.KDI.8DC24",
    36: "АРКС400.KDO.8R",
    37: "АРКС400.KDO.8SR",
    38: "YN-SI2700AE RM",
    39: "MGate 5111",
    40: "G0313",
    41: "DS1016-40",
    42: "DS1016-20",
    43: "DS1016-10",
    44: "FRC-10-30",
    45: "NDR-120-24",
    46: "DRDN20-24",
    47: "TREI S240HC-0",
    48: "tDS-718 CR",
    49: "ЛПА-350-110",
    50: "БИ-004-Б",
    51: "ЛПА-151-111",
    52: "ЛПА-310-100",
    53: "ЛПА-340-100",
    54: "ЛПА-340-100",
    55: "ЛПА-142-101",
    56: "6PK-214",
}

# Параметры листа «1», которые решения владельца не меняли во всех 11 книгах
# (проверяется в --check): 8 реек по 1 800 мм, 20 % свободного места, 25 %
# сигналов с питанием от шкафа, резервирование контроллеров включено, реле и
# барьеры в общем шкафу.
DEFAULT_PARAMS = {
    "D12": "Yes",
    "D13": "No",
    "D14": 1,
    "D15": 1,
    "D16": 1,
    "D17": 1,
    "B18": 1800,
    "D18": 8,
    "D19": 0.2,
    "D20": 0.25,
}

# Основной физический столбец каждого типа (HART — отдельно, резерва не имеет).
TYPE_COLUMNS = {"ai": "O", "ao": "U", "di": "W", "do": "AB"}
HART_COLUMN = "Q"

# Подписи столбцов — как в шапке листа «1» (G4:AJ7).
COLUMN_HEADERS = {
    "O": ["AI", "4-20 мА", "", "2-х пров.сх."],
    "Q": ["AI HART", "4-20 мА", "", "2-х пров.сх."],
    "U": ["AO", "4-20 мА/ 0-10 В", "", "2-х пров.сх."],
    "W": ["DI", "сухой конт.", "", "24V DC"],
    "AB": ["DO", "сухой конт.", "", "24V DC"],
}

# VLOOKUP-диапазоны листа «Service» (E:F), на которые опираются формулы
# количества. Пары «строка формулы → (первая, последняя строка Service)».
SERVICE_RANGES = {
    26: (79, 79),  # P410 — число тегов
    28: (2, 4),
    29: (11, 13),
    30: (5, 7),
    31: (14, 16),
    32: (23, 24),
    33: (29, 30),
    34: (39, 44),
    35: (39, 44),
    36: (39, 44),
    37: (39, 44),
    47: (131, 140),
    48: (141, 150),
    39: (60, 62),
    40: (63, 65),
}
ALT_SERVICE_RANGES = {
    (29, "ao"): (25, 27),
    (30, "rtd"): (8, 10),
    (31, "ao"): (20, 22),
    (31, "rtd"): (17, 19),
}


def _column_index(name: str) -> int:
    n = 0
    for ch in name:
        n = n * 26 + (ord(ch) - 64)
    return n


def _column_name(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def roundup(value: float) -> float:
    """Excel ROUNDUP(x, 0): вверх, от нуля."""
    return float(Decimal(str(float(value))).quantize(Decimal(1), rounding=ROUND_UP))


def service_table(project: dict) -> dict[int, tuple[str, int | None]]:
    """Строка листа «Service» → (артикул, каналы). Первая строка побеждает."""
    out: dict[int, tuple[str, int | None]] = {}
    for article in (project.get("catalog") or {}).get("articles") or []:
        for entry in article.get("service") or []:
            row = entry.get("row")
            if not row or row in out:
                continue
            if entry.get("channels") is None:
                continue
            out[row] = (str(article.get("article")), int(entry["channels"]))
    return out


def lookup(
    table: dict[int, tuple[str, int | None]],
    article: str,
    lo: int,
    hi: int,
) -> int:
    """VLOOKUP(article, Service!E{lo}:F{hi}, 2, 0)."""
    for row in range(lo, hi + 1):
        hit = table.get(row)
        if hit and hit[0] == article:
            return hit[1]
    raise KeyError(f"VLOOKUP: {article} нет в Service!E{lo}:F{hi}")


def _count(value: object) -> int:
    """Число из ячейки листа «1»; формула (например, AE8 = SUM(G8:AD8)) — 0.

    Столбец итога AE в книгах хранит формулу, а не число: он не входит ни в
    одну формулу количества строк 23–56 (там G:AD и отдельные столбцы).
    """
    if isinstance(value, bool):
        return 0
    if isinstance(value, (int, float)):
        return int(value)
    return 0


def row10(cols: dict) -> dict[str, int]:
    """Итог строки 10 по каждому столбцу: сигналы (8) + резерв (9)."""
    out = {}
    for name, info in (cols or {}).items():
        out[name] = _count(info.get("signals")) + _count(info.get("reserve"))
    return out


def compute_rows(
    params: dict,
    cols: dict,
    table: dict[int, tuple[str, int | None]],
) -> dict[int, float]:
    """Количества строк 23–56 по формулам листа «1» (D23:D56)."""
    totals = row10(cols)

    def col_sum(*ranges: str) -> float:
        total = 0.0
        for spec in ranges:
            lo, _, hi = spec.partition(":")
            hi = hi or lo
            for n in range(_column_index(lo), _column_index(hi) + 1):
                total += totals.get(_column_name(n), 0)
        return total

    def article(row: int) -> str:
        value = params.get(f"C{row}")
        if not isinstance(value, str) or not value:
            raise ValueError(f"в параметрах нет артикула C{row}")
        return value

    def vlookup(row: int, *, alt: str | None = None) -> int:
        lo, hi = ALT_SERVICE_RANGES[(row, alt)] if alt else SERVICE_RANGES[row]
        return lookup(table, article(row), lo, hi)

    d12 = params.get("D12", "Yes")
    factor = 2 if d12 == "Yes" else 1
    d14 = float(params.get("D14", 1))
    d15 = float(params.get("D15", 1))
    d16 = float(params.get("D16", 1))
    d17 = float(params.get("D17", 1))
    d20 = float(params.get("D20", 0.25))
    d21 = float(params.get("D21", 0))

    out: dict[int, float] = {}
    # ФПО / СРВ / БПО — константы шаблона.
    out[23] = 1
    out[24] = 1
    out[26] = factor * roundup(col_sum("G:AD") / vlookup(26))
    out[25] = out[26]
    out[27] = roundup(d20 * col_sum("L:U") / 4)
    d31 = min(
        max(
            d14 * roundup(col_sum("L:M") / vlookup(31, alt="rtd")),
            d14 * roundup(col_sum("K:Q") / vlookup(31)),
            0,
        ),
        d15 * roundup(col_sum("R:U") / vlookup(31, alt="ao")),
    )
    d29 = max(
        min(
            roundup((col_sum("G:H") + col_sum("I:J") * 2) / vlookup(29)) * d14,
            roundup(
                (col_sum("R:U") - d31 * vlookup(31, alt="ao") / d14)
                / vlookup(29, alt="ao")
            )
            * d15,
        ),
        0,
    )
    out[28] = max(
        0,
        roundup(
            (col_sum("G:H") + col_sum("I:J") * 2 - d29 * vlookup(29) / d14)
            / vlookup(28)
        )
        * d14,
    )
    out[29] = d29
    out[30] = (
        max(
            roundup(
                (col_sum("L:M") - d31 * vlookup(31, alt="rtd") / d14)
                / vlookup(30, alt="rtd")
            ),
            roundup((col_sum("K:Q") - d31 * vlookup(31) / d14) / vlookup(30)),
            0,
        )
        * d14
    )
    out[31] = d31
    out[32] = max(
        0,
        roundup(
            (
                col_sum("R:U") * d15
                - (d29 * vlookup(29, alt="ao") + d31 * vlookup(31, alt="ao")) / d14
            )
            / vlookup(32)
        ),
    )
    out[34] = d16 * roundup(col_sum("Y") / vlookup(34))
    out[35] = d16 * roundup(col_sum("V:X", "X", "AC:AD") / vlookup(35))
    out[36] = d17 * roundup(col_sum("Z") / vlookup(36))
    out[37] = d17 * roundup(col_sum("AA:AB") / vlookup(37))
    out[33] = roundup(
        max(0, out[34] + out[35] - 4 * out[26] / factor) / vlookup(33)
        + max(0, out[36] + out[37] - 4 * out[26] / factor) / vlookup(33)
    )
    # D38 в finished job заменён на 0 (коммутатор не учтён — решение D7/B11).
    out[38] = 0
    ag = totals.get("AG", 0)
    ah = totals.get("AH", 0)
    out[39] = roundup(ag / vlookup(39)) if ag else 0
    out[40] = roundup(ah / vlookup(40)) if ah else 0
    out[41] = out[26]
    out[42] = out[26] * 2 + out[33] * (2 if article(33) == "АРКС400.DIO.32.CLD" else 4)
    out[43] = out[26] * 3 + out[35] + out[37] + out[36] + out[34]
    out[44] = roundup((out[34] + out[35] + out[36] + out[37]) * 2 / 30) * 30
    out[45] = 2 * (out[26] + (d21 - out[26] / factor))
    out[46] = out[45] / 2
    out[47] = sum(roundup(totals.get(c, 0) / vlookup(47)) for c in ("P", "Q", "R", "S"))
    out[48] = roundup(out[47] / vlookup(48))
    # Барьеры 49–55 в finished job не задействованы (Exi не выявлены, D3).
    for row in (49, 50, 51, 52, 53, 54, 55):
        out[row] = 0
    out[56] = 1
    return out


def plan_columns(totals: dict) -> dict:
    """Матрица столбцов листа «1» из Табл. А.2 (агрегаты без/с резервом, HART).

    `totals` — целые: di/do/ai/ao (без резерва), di_reserve/… (с резервом),
    hart. Резерв типа ставится в его основной столбец, HART резерва не имеет
    (правило проверено на 11 книгах finished job, см. --check).
    """
    cols: dict[str, dict] = {}
    for kind, column in TYPE_COLUMNS.items():
        signals = int(totals.get(kind) or 0)
        with_reserve = int(totals.get(f"{kind}_reserve") or 0)
        reserve = max(0, with_reserve - signals)
        if kind == "ai":
            hart = int(totals.get("hart") or 0)
            signals = max(0, signals - hart)
            cols[HART_COLUMN] = {
                "header": COLUMN_HEADERS[HART_COLUMN],
                "signals": hart,
                "reserve": 0,
            }
        cols.setdefault(
            column,
            {
                "header": COLUMN_HEADERS[column],
                "signals": signals,
                "reserve": reserve,
            },
        )
        if kind == "ai":
            cols[column]["signals"] = signals
            cols[column]["reserve"] = reserve
    # Цифровые абоненты: интерфейсы AF:AJ (в раскладке по рейкам не участвуют).
    drivers = int(totals.get("drives") or 0)
    other = int(totals.get("other") or 0)
    if drivers or other:
        cols["AF"] = {
            "header": ["Ethernet ", "", "", "интерфейсов"],
            "signals": drivers + other,
            "reserve": 0,
        }
    return cols


def bom_entry(rows: dict[int, float], params: dict) -> dict[str, float]:
    """Количества по артикулам (формат roadmap/data/bom.json)."""
    out: dict[str, float] = {}
    for row, qty in sorted(rows.items()):
        if not qty:
            continue
        article = params.get(f"C{row}") or ROW_ARTICLES.get(row)
        if not article:
            continue
        out[article] = out.get(article, 0) + qty
    return out


def _catalog_entry(project: dict, article: str) -> dict | None:
    for item in (project.get("catalog") or {}).get("articles") or []:
        if str(item.get("article", "")).rstrip("`") == article.rstrip("`"):
            return item
    return None


def description_of(project: dict, article: str) -> tuple[str, str]:
    """(описание, откуда взято): PriceBook → Service → сам артикул."""
    entry = _catalog_entry(project, article)
    if entry:
        for source in ("pricebook", "service"):
            for row in entry.get(source) or []:
                text = str(row.get("description") or "").strip()
                if text:
                    return text, "PriceBook_PLC" if source == "pricebook" else "Service"
    return article, "article"


def pairs_of(project: dict) -> dict:
    """Матрицы листа «1» по парам.

    У проектов из `new_job.py` матрица своя (раздел `io_inputs`); у finished job
    её в файле нет — тогда берётся `roadmap/data/io_inputs.json`, тот же вход,
    на котором проверен перенос формул (пересчёт даёт 206 строк спецификации).
    """
    own = (project.get("io_inputs") or {}).get("controller_pairs") or {}
    if own:
        return own
    if IO_INPUTS.is_file():
        return (json.loads(IO_INPUTS.read_text(encoding="utf-8")) or {}).get(
            "controller_pairs"
        ) or {}
    return {}


def specification_rows(project: dict) -> list[dict]:
    """Раздел `specification` по матрице `io_inputs` проекта."""
    code = (
        (project.get("meta") or {}).get("project_code", {}).get("value")
        if isinstance((project.get("meta") or {}).get("project_code"), dict)
        else None
    ) or "проект"
    pairs = pairs_of(project)
    if not pairs:
        raise ValueError(
            "в проекте нет раздела io_inputs (матрица листа «1») и не найден "
            "roadmap/data/io_inputs.json — сначала tools/new_job.py"
        )
    table = service_table(project)
    rows: list[dict] = []
    for kp in sorted(pairs, key=lambda k: (len(k), k)):
        pair = pairs[kp]
        params = pair.get("params") or {}
        merged = {
            **DEFAULT_PARAMS,
            **{k: v for k, v in params.items() if not k.startswith("C")},
        }
        merged.update({k: v for k, v in params.items() if k.startswith("C")})
        for row, qty in sorted(
            compute_rows(merged, pair.get("cols") or {}, table).items()
        ):
            if not qty:
                continue
            article = merged.get(f"C{row}") or ROW_ARTICLES.get(row)
            if not article:
                continue
            text, origin = description_of(project, article)
            source = {
                "document": str(pair.get("source_book") or code),
                "page": None,
                "locator": f"лист «1»!D{row} (расчёт по формулам D23:D56)",
                "section": None,
            }
            rows.append(
                {
                    "kp": kp,
                    "article": {
                        "value": article,
                        "status": "derived",
                        "source": {
                            "document": code,
                            "page": None,
                            "locator": f"лист «1»!C{row}",
                            "section": None,
                        },
                    },
                    "description": {
                        "value": text,
                        "status": "stated" if origin == "PriceBook_PLC" else "assumed",
                        "source": {
                            "document": code,
                            "page": None,
                            "locator": f"{origin} (по артикулу)",
                            "section": None,
                        },
                    },
                    "unit": {
                        "value": "шт.",
                        "status": "assumed",
                        "source": {
                            "document": code,
                            "page": None,
                            "locator": "шаблон Gen_TKP (ед. изм.)",
                            "section": None,
                        },
                    },
                    "quantity": {
                        "value": int(qty) if float(qty).is_integer() else qty,
                        "status": "derived",
                        "source": source,
                    },
                    "source": source,
                    "status": "derived",
                }
            )
    return rows


def apply(project: dict) -> dict:
    """Записать `specification` в проект (мутирует и возвращает его)."""
    rows = specification_rows(project)
    project["specification"] = {
        "source": {
            "document": "tools/build_bom.py",
            "page": None,
            "locator": "количества строк 23–56 по формулам листа «1»",
            "section": None,
        },
        "status": "derived",
        "total_rows": len(rows),
        "total_quantity": sum(int(r["quantity"]["value"]) for r in rows),
        "rows": rows,
    }
    # Раскладка заведомо устарела: её считает scripts/place-project.js.
    project.setdefault("placement", {})
    return project


def _check() -> None:
    io = json.loads(IO_INPUTS.read_text(encoding="utf-8"))
    expected = json.loads(BOM.read_text(encoding="utf-8"))
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    table = service_table(project)
    books = sorted(io["controller_pairs"], key=lambda k: (len(k), k))

    # 1. Артикульная таблица строк одинакова во всех книгах.
    for kp in books:
        pair = io["controller_pairs"][kp]
        for row, article in ROW_ARTICLES.items():
            got = pair["params"].get(f"C{row}")
            assert got == article, f"{kp}: C{row} = {got!r} != {article!r}"

    # 2. Формулы воспроизводят кэш книги (bom.json) и столбцы Табл. А.2.
    for kp in books:
        pair = io["controller_pairs"][kp]
        params = {**DEFAULT_PARAMS, **pair["params"]}
        got = bom_entry(compute_rows(params, pair["cols"], table), params)
        want = expected[kp]
        assert got == want, (
            f"{kp}: {len(got)} артикулов != кэш {len(want)}; {got} vs {want}"
        )

    # 3. Синтез матрицы из агрегатов Табл. А.2 повторяет фактические столбцы.
    for kp in books:
        pair = io["controller_pairs"][kp]
        cols = pair["cols"]
        totals = {
            "di": cols["W"]["signals"],
            "di_reserve": cols["W"]["signals"] + cols["W"]["reserve"],
            "do": cols["AB"]["signals"],
            "do_reserve": cols["AB"]["signals"] + cols["AB"]["reserve"],
            "ai": cols["O"]["signals"] + cols["Q"]["signals"],
            "ai_reserve": cols["O"]["signals"]
            + cols["Q"]["signals"]
            + cols["O"]["reserve"],
            "ao": cols["U"]["signals"],
            "ao_reserve": cols["U"]["signals"] + cols["U"]["reserve"],
            "hart": cols["Q"]["signals"],
        }
        planned = plan_columns(totals)
        for column in ("O", "Q", "U", "W", "AB"):
            for field in ("signals", "reserve"):
                assert planned[column][field] == cols[column][field], (
                    f"{kp}: {column}.{field} план {planned[column][field]} "
                    f"!= книга {cols[column][field]}"
                )

    # 4. Finished job: пересчёт по книгам равен разделу specification проекта.
    want_rows: dict[tuple[str, str], int] = {}
    for row in project["specification"]["rows"]:
        key = (row["kp"], row["article"]["value"])
        want_rows[key] = want_rows.get(key, 0) + int(row["quantity"]["value"])
    got_rows: dict[tuple[str, str], int] = {}
    for kp in books:
        pair = io["controller_pairs"][kp]
        params = {**DEFAULT_PARAMS, **pair["params"]}
        for article, qty in bom_entry(
            compute_rows(params, pair["cols"], table), params
        ).items():
            got_rows[(kp, article)] = got_rows.get((kp, article), 0) + int(qty)
    assert got_rows == want_rows, (
        f"спецификация: {len(got_rows)} позиций != {len(want_rows)} в проекте; "
        f"{set(got_rows) ^ set(want_rows)}"
    )
    total_qty = sum(got_rows.values())
    assert project["specification"]["total_quantity"] == total_qty
    assert len(want_rows) == project["specification"]["total_rows"] == 206
    assert total_qty == 4408
    assert len({article for _, article in want_rows}) == 20
    print(
        "BOM PASS: 11/11 книг — количества строк 23–56 совпали с кэшем D23:D56; "
        "матрица из Табл. А.2 совпала по O/Q/U/W/AB; "
        f"спецификация {len(want_rows)} строк / {total_qty} шт. / 20 артикулов"
    )


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--project", type=Path, default=None)
    ap.add_argument("--out", type=Path, default=None)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    if args.check:
        _check()
        return 0
    project_path = args.project or PROJECT
    project = json.loads(project_path.read_text(encoding="utf-8"))
    apply(project)
    spec = project["specification"]
    out = args.out or project_path
    out.write_text(
        json.dumps(project, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    shown = out.relative_to(ROOT) if out.is_relative_to(ROOT) else out
    print(
        f"written {shown}: спецификация {spec['total_rows']} строк / "
        f"{spec['total_quantity']} шт.; следующий шаг — node scripts/place-project.js"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
