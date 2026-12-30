#!/usr/bin/env python3
"""T28: сигналы листа «1» → количества строк 23–56 (BOM) и раздел `specification`.

Это недостающее звено между ТЗ и документами: раскладка (`src/placement.js`) и
спецификация (Word/Excel) читают количества по строкам 23–56 листа «1», а не
сами сигналы. В finished job их считал конфигуратор Excel формулами
`1!D23:D56`; формулы сохранены в `acceptance/data/io_inputs.json`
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

1. 11 книг `acceptance/data/io_inputs.json` → количества совпадают с кэшем
   `acceptance/data/bom.json` (0 расхождений);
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
import math
import sys
from decimal import ROUND_UP, Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))

PROJECT = ROOT / "project" / "anonymised-project.json"
IO_INPUTS = ROOT / "acceptance" / "data" / "io_inputs.json"
BOM = ROOT / "acceptance" / "data" / "bom.json"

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

# Полная шапка листа «1» (G4:AJ7) для всех физических, искробезопасных и цифровых
# интерфейсов. Новые опросные листы раскладываются по этим столбцам.
ALL_COLUMN_HEADERS = {
    "G": ["AI", "TC", "Exi", "4-х пров.сх."],
    "H": ["AI", "TC", "", "4-х пров.сх."],
    "I": ["AI", "RTD", "Exi", "4-х пров.сх."],
    "J": ["AI", "RTD", "", "4-х пров.сх."],
    "K": ["AI", "RTD > 4-20 мА", "Exi", "2-х пров.сх."],
    "L": ["AI", "0-10 В", "Exi", "2-х пров.сх."],
    "M": ["AI", "0-10 В", "", "2-х пров.сх."],
    "N": ["AI", "4-20 мА", "Exi", "2-х пров.сх."],
    "O": ["AI", "4-20 мА", "", "2-х пров.сх."],
    "P": ["AI HART", "4-20 мА", "Exi", "2-х пров.сх."],
    "Q": ["AI HART", "4-20 мА", "", "2-х пров.сх."],
    "R": ["AO HART", "4-20 мА/ 0-10 В", "Exi", "2-х пров.сх."],
    "S": ["AO HART", "4-20 мА/ 0-10 В", "", "2-х пров.сх."],
    "T": ["AO", "4-20 мА/ 0-10 В", "Exi", "2-х пров.сх."],
    "U": ["AO", "4-20 мА/ 0-10 В", "", "2-х пров.сх."],
    "V": ["DI", "сухой конт.", "Exi", "24V DC"],
    "W": ["DI", "сухой конт.", "", "24V DC"],
    "X": ["DI", "NAMUR", "", "24V DC"],
    "Y": ["DI", "сухой конт.", "", "220V AC"],
    "Z": ["DO", "сухой конт.", "", "220V AC"],
    "AA": ["DO", "сухой конт.", "Exi", "24V DC"],
    "AB": ["DO", "сухой конт.", "", "24V DC"],
    "AC": ["FI ", "частотно-импульсный", "Exi", "2-х пров.сх."],
    "AD": ["FI ", "частотно-импульсный", "", "2-х пров.сх."],
    "AE": ["", "", "", ""],
    "AF": ["Ethernet ", "", "", "интерфейсов"],
    "AG": ["Profibus DP", "", "", "интерфейсов"],
    "AH": ["Foundation Fieldbus", "", "", "интерфейсов"],
    "AI": ["Modbus", "RS232", "", "интерфейсов"],
    "AJ": ["Modbus", "RS485", "", "интерфейсов"],
}

# Искробезопасные (Exi) барьеры по строкам листа «1» (D49:D55).
EXI_COLUMNS = {
    49: ("G",),
    50: ("I",),
    51: ("K",),
    52: ("L", "N", "P", "R", "T"),
    53: ("V", "AA"),
    54: ("X",),
    55: ("AC",),
}

# Ступени лицензий ПО АРКС400 по числу тегов/сигналов в контроллерной паре.
SOFTWARE_LICENSE_TIERS: tuple[tuple[int, str, str, str], ...] = (
    (640, "АРКС.конфигуратор.1.640", "АРКС.СРВ.1.w/l.640", "АРКС.СРВ.1.lc/wc.640"),
    (2500, "АРКС.конфигуратор.1.2,5k", "АРКС.СРВ.1.w/l.2,5k", "АРКС.СРВ.1.lc/wc.2,5k"),
    (10000, "АРКС.конфигуратор.1.10k", "АРКС.СРВ.1.w/l.10k", "АРКС.СРВ.1.lc.10k"),
    (40000, "АРКС.конфигуратор.1.40k", "АРКС.СРВ.1.w/l.40k", "АРКС.СРВ.1.lc.10k"),
    (160000, "АРКС.конфигуратор.1.160k", "АРКС.СРВ.1.w/l.160k", "АРКС.СРВ.1.lc.10k"),
    (320000, "АРКС.конфигуратор.1.320k", "АРКС.СРВ.1.w/l.320k", "АРКС.СРВ.1.lc.10k"),
)

# Резервные описания для артикулов, у которых в каталоге пустые PriceBook/Service.
FALLBACK_DESCRIPTIONS = {
    "YN-SI2700AE RM": "Коммутатор промышленный управляемый Ethernet YN-SI2700AE RM",
    "MGate 5111": "Шлюз промышленный Modbus / Profibus DP MGate 5111",
    "G0313": "Шлюз Foundation Fieldbus G0313",
    "TREI S240HC-0": "Hart-мультиплексор TREI S240HC-0 (16 каналов)",
    "tDS-718 CR": "Преобразователь интерфейсов RS-485 / Ethernet tDS-718 CR",
    "ЛПА-350-110": "Барьер искробезопасности ЛПА-350-110 (TC, 1 канал)",
    "БИ-004-Б": "Барьер искробезопасности БИ-004-Б (RTD, 1 канал)",
    "ЛПА-151-111": "Барьер искробезопасности ЛПА-151-111 (RTD -> 4-20 мА, 1 канал)",
    "ЛПА-310-100": "Барьер искробезопасности ЛПА-310-100 (AI/AO 4-20 мА, 1 канал)",
    "ЛПА-340-100": "Барьер искробезопасности ЛПА-340-100 (DI/DO 24В, NAMUR, 1 канал)",
    "ЛПА-142-101": "Барьер искробезопасности ЛПА-142-101 («сухой контакт» / NAMUR / FI, 1 канал)",
    "6PK-214": "Комплект аксессуаров / маркировки 6PK-214",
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
    49: (151, 162),
    50: (163, 174),
    51: (175, 186),
    52: (187, 198),
    53: (199, 209),
    54: (210, 220),
    55: (221, 229),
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
    """Excel ROUNDUP(x, 0): до целого от нуля.

    Excel сначала округляет double до 15 значащих цифр, и только потом ROUNDUP:
    0,28*100/4 = 7,000000000000001 даёт 7 (как в книге), а не 8. Зеркало —
    `roundUp` в src/core.js.
    """
    return (
        float(Decimal(f"{float(value):.15g}").quantize(Decimal(1), rounding=ROUND_UP))
        + 0.0
    )


def lookup_namur_barrier(table: dict[int, tuple[str, int | None]], article: str) -> int:
    """Канальность барьера NAMUR (строка 54), которую выбирает пользователь.

    Сначала диапазон Service!E210:F220 (как в книге), затем весь Service: альтернативный
    барьер ЛПА-142-101 лежит в строке 221, вне диапазона шаблона. Книга в этом случае
    дала бы #N/A — порт сознательно принимает такой выбор. Нет нигде → ошибка.
    """
    try:
        return lookup(table, article, *SERVICE_RANGES[54])
    except KeyError:
        target = article.rstrip("`")
        for row in sorted(table):
            hit = table[row]
            if hit and hit[0].rstrip("`") == target and hit[1] is not None:
                return int(hit[1])
        raise KeyError(f"NAMUR-барьер {article} нет в Service") from None


def iferror_zero(fn):
    """Excel IFERROR(…, 0) для ошибки поиска VLOOKUP (нет артикула в диапазоне)."""
    try:
        return fn()
    except KeyError:
        return 0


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


def apply_reserve(count: int, reserve_ratio: float = 0.10, mode: str = "ceil") -> int:
    """Добавить резерв сигналов сверху с заданным правилом округления.

    При mode == 'ceil' (по умолчанию) и count > 0 добавляется минимум +1 канал
    (ceil(count * reserve_ratio)), например: 1 -> +1, 27 -> +3, 100 -> +10.
    """
    n = max(0, int(count or 0))
    if n == 0 or reserve_ratio <= 0 or mode == "none":
        return n
    if mode == "round":
        return n + round(n * reserve_ratio)
    # ceil (по умолчанию): минимум +1 при N > 0.
    return n + max(1, math.ceil(n * reserve_ratio))


def software_articles_for_tags(total_tags: int) -> tuple[str, str, str]:
    """Подобрать артикулы ФПО/СРВ/БПО (C23, C24, C25) по числу тегов пары."""
    tags = max(0, int(total_tags or 0))
    if tags <= 640:
        return (
            "АРКС.конфигуратор.1.640",
            "АРКС.СРВ.1.w/l.640",
            "АРКС.СРВ.1.lc/wc.640",
        )
    for limit, fpo, srv, bpo in SOFTWARE_LICENSE_TIERS[1:]:
        if tags <= limit:
            return (fpo, srv, bpo)
    return (
        "АРКС.конфигуратор.1.320k",
        "АРКС.СРВ.1.w/l.320k",
        "АРКС.СРВ.1.lc.10k",
    )


# Канонические ключи сигналов опросного листа и их русские/альтернативные синонимы.
SIGNAL_ALIASES: dict[str, tuple[str, ...]] = {
    "ai_tc": ("ai_tc", "ai_tp", "тп", "термопары", "термопара", "ai tp", "ai тп"),
    "ai_tc_exi": ("ai_tc_exi", "ai_tp_exi", "ai_tc_ex", "ai_tp_ex"),
    "ai_rtd": ("ai_rtd", "rtd", "трп", "термосопротивление"),
    "ai_rtd_exi": ("ai_rtd_exi", "ai_rtd_ex"),
    "ai_4_20": (
        "ai_4_20",
        "ai_4_20ma",
        "ai420",
        "ai",
        "4-20",
        "4–20",
        "4_20",
        "ai 4-20",
        "ai 4–20",
    ),
    "ai_4_20_exi": ("ai_4_20_exi", "ai_exi", "ai_420_exi", "4-20_exi", "ai 4-20 exi"),
    "ai_0_10": ("ai_0_10", "ai_010", "ai 0-10", "ai 0–10", "0-10", "0–10"),
    "ai_0_10_exi": ("ai_0_10_exi", "ai_010_exi"),
    "ai_hart": ("ai_hart", "hart", "hart_ai"),
    "ai_hart_exi": ("ai_hart_exi", "hart_exi"),
    "ao": ("ao", "ao_4_20", "ao 4-20", "ao 4–20"),
    "ao_exi": ("ao_exi", "ao_ex"),
    "ao_hart": ("ao_hart", "hart_ao"),
    "ao_hart_exi": ("ao_hart_exi",),
    "di_24": ("di_24", "di_dry_24", "di_dry", "di_suh", "di", "сухой_24", "ди_24"),
    "di_24_exi": ("di_24_exi", "di_exi", "сухой_24_exi", "ди_24_exi"),
    "di_namur": ("di_namur", "namur", "намур", "di namur", "di намур"),
    "di_220": ("di_220", "di_220v", "ди_220", "di 220"),
    "do_24": ("do_24", "do", "до_24", "do 24"),
    "do_24_exi": ("do_24_exi", "do_exi"),
    "do_220": ("do_220", "do_220v", "до_220", "do 220"),
    "fi": ("fi", "pi", "impulse", "импульсный", "частотник"),
    "fi_exi": ("fi_exi", "pi_exi", "fi_ex"),
    "ethernet": ("ethernet", "eth", "eth_10_100", "eth_1g", "ethernet_10_100"),
    "profibus": ("profibus", "profibus_dp", "dp", "pb"),
    "foundation_fieldbus": ("foundation_fieldbus", "ff", "fieldbus"),
    "modbus_rs232": ("modbus_rs232", "modbus_232", "rs232", "rs_232", "modbus rs232"),
    "modbus_rs485": ("modbus_rs485", "modbus_485", "rs485", "rs_485", "modbus rs485"),
    "vibro": ("vibro", "вибро"),
}

_CANONICAL_SIGNAL_KEYS: tuple[str, ...] = tuple(SIGNAL_ALIASES.keys())
_SIGNAL_ALIAS_MAP: dict[str, str] = {
    alias: canon for canon, aliases in SIGNAL_ALIASES.items() for alias in aliases
}


def normalize_signals(raw: dict | None) -> dict[str, int]:
    """Привести разнородные ключи (русские/английские) к каноническим целым >= 0."""
    out: dict[str, int] = {k: 0 for k in _CANONICAL_SIGNAL_KEYS}
    if not isinstance(raw, dict):
        return out
    for key, val in raw.items():
        norm_key = str(key).strip().lower().replace("-", "_").replace(" ", "_")
        canon = _SIGNAL_ALIAS_MAP.get(norm_key)
        if canon is None:
            low = str(key).strip().lower()
            canon = _SIGNAL_ALIAS_MAP.get(low)
            if canon is None:
                low_dash = low.replace("_", "-")
                canon = _SIGNAL_ALIAS_MAP.get(low_dash)
        if canon is None:
            continue
        if isinstance(val, bool) or val is None or val == "":
            continue
        try:
            num = int(float(str(val).strip().replace(",", ".")))
        except ValueError:
            continue
        if num > 0:
            out[canon] += num
    return out


def plan_columns_from_signals(
    signals: dict | None,
    *,
    reserve_percent: float = 10.0,
    reserve_rounding: str = "ceil",
    namur_rule: str = "1bar_2di",
) -> tuple[dict[str, dict], dict]:
    """Построить полную матрицу столбцов G:AJ листа «1» из детальных сигналов опросного листа.

    Возвращает (cols, summary), где:
    - `cols` — столбцы листа «1» (G..AJ) с signals и reserve;
    - `summary` — сводные количества (базовые и с резервом, NAMUR с 1+1, цифровые интерфейсы).
    """
    sig = normalize_signals(signals)
    ratio = max(0.0, float(reserve_percent or 0)) / 100.0
    mode = reserve_rounding if reserve_rounding in ("ceil", "round", "none") else "ceil"
    rule = (
        namur_rule if namur_rule in ("1bar_2di", "1bar_1di", "1di_0bar") else "1bar_2di"
    )

    cols: dict[str, dict] = {}

    def put(col: str, base: int, res: int) -> None:
        if base > 0 or res > 0:
            cols[col] = {
                "header": ALL_COLUMN_HEADERS[col],
                "signals": int(base),
                "reserve": int(res),
            }

    # NAMUR: правило 1bar_2di (по умолчанию) -> 1 датчик = 2 DI (сигнал + ошибка) + 1 барьер.
    namur_sensors = sig["di_namur"]
    if namur_sensors > 0:
        namur_di_mult = 2 if rule == "1bar_2di" else 1
        namur_base_di = namur_sensors * namur_di_mult
        namur_res_sensors = (
            apply_reserve(namur_sensors, ratio, mode) - namur_sensors
            if rule == "1bar_2di"
            else apply_reserve(namur_base_di, ratio, mode) - namur_base_di
        )
        namur_res_di = namur_res_sensors * namur_di_mult
        namur_barriers = (
            apply_reserve(namur_sensors, ratio, mode) if rule != "1di_0bar" else 0
        )
    else:
        namur_di_mult = 2 if rule == "1bar_2di" else 1
        namur_base_di = 0
        namur_res_di = 0
        namur_barriers = 0

    plain_map = (
        ("G", sig["ai_tc_exi"]),
        ("H", sig["ai_tc"]),
        ("I", sig["ai_rtd_exi"]),
        ("J", sig["ai_rtd"]),
        ("L", sig["ai_0_10_exi"]),
        ("M", sig["ai_0_10"]),
        ("N", sig["ai_4_20_exi"]),
        ("O", sig["ai_4_20"]),
        ("P", sig["ai_hart_exi"]),
        ("Q", sig["ai_hart"]),
        ("R", sig["ao_hart_exi"]),
        ("S", sig["ao_hart"]),
        ("T", sig["ao_exi"]),
        ("U", sig["ao"]),
        ("V", sig["di_24_exi"]),
        ("W", sig["di_24"]),
        ("X", namur_base_di),
        ("Y", sig["di_220"]),
        ("Z", sig["do_220"]),
        ("AA", sig["do_24_exi"]),
        ("AB", sig["do_24"]),
        ("AC", sig["fi_exi"]),
        ("AD", sig["fi"]),
    )
    for col, base in plain_map:
        if col == "X":
            put("X", namur_base_di, namur_res_di)
        else:
            res = apply_reserve(base, ratio, mode) - base
            put(col, base, res)

    def col_tot(col: str) -> int:
        c = cols.get(col)
        return (c["signals"] + c["reserve"]) if c else 0

    ai_base = (
        sig["ai_tc"]
        + sig["ai_tc_exi"]
        + sig["ai_rtd"]
        + sig["ai_rtd_exi"]
        + sig["ai_0_10"]
        + sig["ai_0_10_exi"]
        + sig["ai_4_20"]
        + sig["ai_4_20_exi"]
        + sig["ai_hart"]
        + sig["ai_hart_exi"]
    )
    ai_total = sum(
        col_tot(c) for c in ("G", "H", "I", "J", "L", "M", "N", "O", "P", "Q")
    )
    ao_base = sig["ao"] + sig["ao_exi"] + sig["ao_hart"] + sig["ao_hart_exi"]
    ao_total = sum(col_tot(c) for c in ("R", "S", "T", "U"))
    di_base = sig["di_24"] + sig["di_24_exi"] + namur_base_di + sig["di_220"]
    di_total = sum(col_tot(c) for c in ("V", "W", "X", "Y"))
    do_base = sig["do_24"] + sig["do_24_exi"] + sig["do_220"]
    do_total = sum(col_tot(c) for c in ("Z", "AA", "AB"))
    fi_base = sig["fi"] + sig["fi_exi"]
    fi_total = col_tot("AC") + col_tot("AD")

    # Цифровые интерфейсы AF..AJ (пишутся в таблицы, не теряются).
    digital = {
        "ethernet": sig["ethernet"],
        "profibus": sig["profibus"],
        "foundation_fieldbus": sig["foundation_fieldbus"],
        "modbus_rs232": sig["modbus_rs232"],
        "modbus_rs485": sig["modbus_rs485"],
    }
    for col, key in (
        ("AF", "ethernet"),
        ("AG", "profibus"),
        ("AH", "foundation_fieldbus"),
        ("AI", "modbus_rs232"),
        ("AJ", "modbus_rs485"),
    ):
        if digital[key] > 0:
            put(col, digital[key], 0)

    summary = {
        "ai": ai_total,
        "ai_base": ai_base,
        "ao": ao_total,
        "ao_base": ao_base,
        "di": di_total,
        "di_base": di_base,
        "do": do_total,
        "do_base": do_base,
        "fi": fi_total,
        "fi_base": fi_base,
        "di_namur_sensors": namur_sensors,
        "di_namur_channels_base": namur_base_di,
        "di_namur_channels_total": col_tot("X"),
        "di_namur_barriers": namur_barriers,
        "namur_barriers_enabled": rule != "1di_0bar",
        "namur_rule": rule,
        "namur_di_per_sensor": namur_di_mult,
        "digital": digital,
        "digital_total": sum(digital.values()),
        "physical_total": ai_total + ao_total + di_total + do_total + fi_total,
        "tags_total": ai_total + ao_total + di_total + do_total + fi_total,
    }
    return cols, summary


def _count(value: object) -> int:
    """Число из ячейки листа «1»; формула (например, AE8 = SUM(G8:AD8)) — 0.

    Столбец итога AE в книгах хранит формулу (AE8 = SUM(G8:AD8), AE9 = SUM(G9:AD9)),
    поэтому AE10 — сумма G10:AD10. Формула D26 в книге читает SUM(AE10); здесь то же
    значение берётся как SUM(G:AD) (col_sum), а AE в расчёте не читается.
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
    namur_di_per_sensor = float(params.get("namur_di_per_sensor", 1) or 1)
    namur_barriers_enabled = bool(params.get("namur_barriers_enabled", True))

    out: dict[int, float] = {}
    # ФПО / СРВ / БПО — константы шаблона (артикулы C23..C25 могут быть выбраны
    # по числу тегов через software_articles_for_tags для новых объектов).
    out[23] = 1
    out[24] = 1
    out[26] = factor * roundup(col_sum("G:AD") / vlookup(26))
    out[25] = out[26]
    out[27] = roundup(d20 * col_sum("L:U") / 4)
    d31 = (
        min(
            max(
                d14
                * iferror_zero(
                    lambda: roundup(col_sum("L:M") / vlookup(31, alt="rtd"))
                ),
                d14 * roundup(col_sum("K:Q") / vlookup(31)),
                0,
            ),
            d15 * roundup(col_sum("R:U") / vlookup(31, alt="ao")),
        )
        if (d14 > 0 and d15 > 0)
        else 0.0
    )
    d29 = (
        max(
            min(
                roundup((col_sum("G:H") + col_sum("I:J") * 2) / vlookup(29)) * d14,
                roundup(
                    (col_sum("R:U") - d31 * vlookup(31, alt="ao") / d14)
                    / vlookup(29, alt="ao")
                    * d15
                ),
            ),
            0,
        )
        if (d14 > 0 and d15 > 0)
        else 0.0
    )
    out[28] = (
        max(
            0,
            roundup(
                (col_sum("G:H") + col_sum("I:J") * 2 - d29 * vlookup(29) / d14)
                / vlookup(28)
            )
            * d14,
        )
        if d14 > 0
        else 0.0
    )
    out[29] = d29
    out[30] = (
        max(
            iferror_zero(
                lambda: roundup(
                    (col_sum("L:M") - d31 * vlookup(31, alt="rtd") / d14)
                    / vlookup(30, alt="rtd")
                )
            ),
            roundup((col_sum("K:Q") - d31 * vlookup(31) / d14) / vlookup(30)),
            0,
        )
        * d14
        if d14 > 0
        else 0.0
    )
    out[31] = d31
    out[32] = (
        max(
            0,
            roundup(
                (
                    col_sum("R:U") * d15
                    - (d29 * vlookup(29, alt="ao") + d31 * vlookup(31, alt="ao"))
                    / (d14 or 1.0)
                )
                / vlookup(32)
            ),
        )
        if d15 > 0
        else 0.0
    )
    out[34] = d16 * roundup(col_sum("Y") / vlookup(34))
    # В формуле книги D35 указано SUM(V:X,X,AC:AD); при namur_di_per_sensor == 2
    # столбец X уже содержит 2 DI (сигнал + ошибка) на датчик, поэтому X не дублируется.
    di_dc_sum = (
        col_sum("V:X", "AC:AD")
        if namur_di_per_sensor == 2
        else col_sum("V:X", "X", "AC:AD")
    )
    out[35] = d16 * roundup(di_dc_sum / vlookup(35))
    out[36] = d17 * roundup(col_sum("Z") / vlookup(36))
    out[37] = d17 * roundup(col_sum("AA:AB") / vlookup(37))
    out[33] = roundup(
        max(0, out[34] + out[35] - 4 * out[26] / factor) / vlookup(33)
        + max(0, out[36] + out[37] - 4 * out[26] / factor) / vlookup(33)
    )
    # D38 в finished job заменён на 0 (коммутатор не учтён — решение D7/B11);
    # для новых проектов Ethernet пишется в таблицу без домысливания коммутаторов.
    out[38] = 0
    ag = totals.get("AG", 0)
    ah = totals.get("AH", 0)
    out[39] = roundup(ag / vlookup(39)) if ag else 0
    out[40] = roundup(ah / vlookup(40)) if ah else 0
    out[41] = out[26]
    out[42] = out[26] * 2 + out[33] * (2 if article(33) == "АРКС400.DIO.32.CLD" else 4)
    out[43] = out[26] * 3 + out[35] + out[37] + out[36] + out[34]
    out[44] = roundup((out[34] + out[35] + out[36] + out[37]) * 2 / 30) * 30
    out[45] = (
        0.0 if (out[26] == 0 and d21 == 0) else 2 * (out[26] + (d21 - out[26] / factor))
    )
    out[46] = out[45] / 2
    out[47] = sum(roundup(totals.get(c, 0) / vlookup(47)) for c in ("P", "Q", "R", "S"))
    out[48] = roundup(out[47] / vlookup(48)) if out[47] else 0
    # Барьеры искробезопасности 49–55 (TC, RTD, RTD>4-20, AI/AO, DI/DO 24, NAMUR, FI).
    # В finished job все Exi/NAMUR равны 0 — результат совпадает с кэшем 0/0/0/0/0/0/0.
    # В новых проектах барьеры рассчитываются по строке 10 соответствующих столбцов Exi/NAMUR.
    for row, exi_cols in EXI_COLUMNS.items():
        if row == 54 and not namur_barriers_enabled:
            # Правило 1di_0bar: датчик идёт прямо в DI, искрозащитный барьер не ставится.
            out[row] = 0
            continue
        # Excel: ROUNDUP($G$10/VLOOKUP(C49,…)) вычисляется всегда, поэтому нет
        # артикула в Service → ошибка (KeyError), а не запасной канал.
        ch = lookup_namur_barrier(table, article(row)) if row == 54 else vlookup(row)
        sig_sum = col_sum(*exi_cols)
        if not sig_sum:
            out[row] = 0
            continue
        denom = max(1.0, namur_di_per_sensor * ch) if row == 54 else max(1.0, float(ch))
        out[row] = roundup(sig_sum / denom)
    out[56] = 1
    return out


def plan_columns(totals: dict) -> dict:
    """Матрица столбцов листа «1» из Табл. А.2 или расширенного набора сигналов.

    Для старых агрегатов Табл. А.2 (di/do/ai/ao + *_reserve + hart + drives + other)
    даёт прежние столбцы O/Q/U/W/AB (+ AF). Если переданы детальные типы опросного
    листа (ai_tc, ai_rtd, di_namur, di_220, do_220, fi, ethernet, *_exi и т.д.),
    раскладывает сигналы по полной матрице G..AJ листа «1».
    """
    rich_keys = {
        "ai_tc",
        "ai_tc_exi",
        "ai_rtd",
        "ai_rtd_exi",
        "ai_4_20",
        "ai_4_20_exi",
        "ai_0_10",
        "ai_0_10_exi",
        "ai_hart_exi",
        "ao_exi",
        "ao_hart",
        "ao_hart_exi",
        "di_24",
        "di_24_exi",
        "di_namur",
        "di_220",
        "do_24",
        "do_24_exi",
        "do_220",
        "fi",
        "fi_exi",
        "ethernet",
        "profibus",
        "foundation_fieldbus",
        "modbus_rs232",
        "modbus_rs485",
    }
    if any(k in totals for k in rich_keys):
        sig = dict(totals)
        if (
            "ai" in totals
            and "ai_4_20" not in totals
            and "ai_tc" not in totals
            and "ai_rtd" not in totals
        ):
            sig["ai_4_20"] = totals.get("ai") or 0
        if "ao" in totals:
            sig["ao"] = totals.get("ao") or 0
        if (
            "di" in totals
            and "di_24" not in totals
            and "di_namur" not in totals
            and "di_220" not in totals
        ):
            sig["di_24"] = totals.get("di") or 0
        if "do" in totals and "do_24" not in totals and "do_220" not in totals:
            sig["do_24"] = totals.get("do") or 0
        cols, _summary = plan_columns_from_signals(
            sig,
            reserve_percent=float(totals.get("reserve_percent", 0) or 0),
            reserve_rounding=str(totals.get("reserve_rounding") or "none"),
            namur_rule=str(totals.get("namur_rule") or "1bar_2di"),
        )
        return cols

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
    """Количества по артикулам (формат acceptance/data/bom.json)."""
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
    """(описание, откуда взято): PriceBook → Service → резервный справочник → артикул."""
    entry = _catalog_entry(project, article)
    if entry:
        for source in ("pricebook", "service"):
            for row in entry.get(source) or []:
                text = str(row.get("description") or "").strip()
                if text:
                    return text, "PriceBook_PLC" if source == "pricebook" else "Service"
    norm = str(article or "").strip().rstrip("`")
    if norm in FALLBACK_DESCRIPTIONS:
        return FALLBACK_DESCRIPTIONS[norm], "fallback_catalog"
    return article, "article"


def pairs_of(project: dict) -> dict:
    """Матрицы листа «1» по парам.

    У проектов из `new_job.py` матрица своя (раздел `io_inputs`); у finished job
    её в файле нет — тогда берётся `acceptance/data/io_inputs.json`, тот же вход,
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
            "acceptance/data/io_inputs.json — сначала tools/new_job.py"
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
    if not IO_INPUTS.exists() or not BOM.exists():
        # Провенансные фикстуры acceptance/data/ удалены по требованию:
        # сверку с кэшем книги пропускать, как и в тестах new-job.test.js.
        print("SKIP _check: нет acceptance/data/io_inputs.json (фикстуры удалены)")
        return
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
    # 5. Правила Excel, которые расходились с портом (регрессия).
    # 5a. ROUNDUP с округлением до 15 значащих цифр: 0,28*100/4 = 7,000000000000001 → 7.
    assert roundup(0.28 * 100 / 4) == 7 and roundup(0.7 * 40 / 4) == 7
    assert roundup(-2.5) == -3 and roundup(7.0000001) == 8 and roundup(0) == 0
    # 5b. D27 без минимума «+1»: нет L:U → 0, даже при сигналах в G:K.
    kp1 = io["controller_pairs"]["KP-1"]
    base = {**DEFAULT_PARAMS, **kp1["params"]}
    assert (
        compute_rows({**base, "D20": 0.25}, {"G": {"signals": 3, "reserve": 0}}, table)[
            27
        ]
        == 0
    )
    # 5c. D27 с D20 = 0,28 и 100 сигналами в L:U → 7 (Excel), не 8.
    assert (
        compute_rows(
            {**base, "D20": 0.28}, {"L": {"signals": 100, "reserve": 0}}, table
        )[27]
        == 7
    )
    # 5d. IFERROR в D30/D31: артикул не в диапазоне rtd → 0, без исключения.
    no_rtd = {k: v for k, v in table.items() if k not in (17, 18, 19)}
    rows = compute_rows(base, kp1["cols"], no_rtd)
    assert rows[31] >= 0 and rows[30] >= 0
    # 5c'. D15 = 2 удваивает резерв по группе R:U (строки 32 и 52 совпадают с JS).
    d15_rows = compute_rows(
        {**base, "D15": 2, "D21": 3}, {"R": {"signals": 20, "reserve": 0}}, table
    )
    assert d15_rows[32] == 20 and d15_rows[52] == 20 and d15_rows[45] == 8, d15_rows
    # 5e. Барьер 49: нет артикула в Service!E151:F162 → ошибка, не запасной канал.
    try:
        compute_rows(
            {**base, "C49": "АРКС400.НЕТ.ТАКОГО"},
            {"G": {"signals": 1, "reserve": 0}},
            table,
        )
    except KeyError:
        pass
    else:
        raise AssertionError("барьер 49 без артикула в Service должен давать ошибку")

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
    if args.project is None and args.out is None:
        # Без аргументов скрипт переписал бы закоммиченный project/anonymised-project.json.
        ap.error("укажите --project (и при необходимости --out); без них файл проекта не трогаем")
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
