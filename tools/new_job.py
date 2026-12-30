#!/usr/bin/env python3
"""T26: загрузка нового ТЗ (PDF) → скелет общего файла проекта для нового объекта.

Отличие от ingest_tz (T22): тот сверяет загруженное ТЗ с УЖЕ построенным
проектом finished job и ничего не подставляет (A11). Этот инструмент —
обратная операция для НОВОГО объекта: по таблицам А.1/А.2/4.11/Д.1 строит
schema-валидный скелет `project/new-project.json` (или --out), из которого
документы собираются дальше без книг IO:

* `io_inputs` — матрица листа «1» по каждой паре (`params`, `cols` из
  Табл. А.2) — вход `tools/build_bom.py`;
* `tools/build_bom.py` — количества строк 23–56 → `specification`;
* `node scripts/place-project.js` — раскладка по шкафам и рейкам → `placement`,
  `cabinets`, `saved_D21`, `tkp.G10`; после неё `build_bom.py` ещё раз уточняет
  строки 45–46 (блоки питания стоят вне реек и зависят от числа шкафов);
* `tools/export_spec_excel.py` — Excel с колонками Gen_TKP (цены и
  завод-изготовитель чужих артикулов заполняются вручную);
* `tools/build_tkp_full.py` — Word ТКП с таблицами IO по каждому шкафу и
  раскладкой модулей.

Что берётся из ТЗ (всё со provenance status=stated):
* Табл. А.2 — каналы DI/DO/AI/AO (без/с резервом), HART, вибро, ЧРП/УПП,
  прочие цифровые по каждой КП и строка «Итого» → signal_totals шкафов,
  autoCabs (diN..aoN), tkp G12:G16;
* Табл. 4.11 — «по N ЦП» → controller_count (fallback 2, assumed);
* титульный лист — редакция и дата (флаги --revision/--date перекрывают).

Чего из ТЗ НЕ строится (и не выдумывается): классы сигналов и поименный
реестр (нужен перечень сигналов, в ТЗ его нет), G10 ( = сумма сохранённых
D21, до раскладки — 0), ссылки из Табл. Д.1. Спецификация и раскладка
остаются пустыми до `build_bom.py` / `place-project.js`; пустые разделы
схема валидна.

Команда:
    python3 tools/new_job.py --pdf io-vba/Projects/<дата>/ТЗ.pdf \
        --code TZ-NEW-001 --customer "…" --object "…" [--out project/new-project.json]
    python3 tools/new_job.py --check        # сырой вход обязателен

--pdf необязателен: без него берётся finished PDF (2026-11-23), а если его
нет — первый PDF самой новой датированной папки io-vba/Projects/<дата>/,
так что загруженное новое ТЗ подхватывается без правок путей.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
from extract_tz import COLS_A2, FIELDS_A2, ROW_A2, TOTAL_A2, num

sys.path.insert(0, str(ROOT / "acceptance" / "tools"))
from build_bom import (
    DEFAULT_PARAMS,
    ROW_ARTICLES,
    SIGNAL_ALIASES,
    plan_columns,
    plan_columns_from_signals,
    software_articles_for_tags,
    specification_rows,
)
from verify_acceptance import check_schema

SCHEMA = ROOT / "schema" / "project.schema.json"
PROJECTS_DIR = ROOT / "io-vba" / "Projects"
DEFAULT_PDF = PROJECTS_DIR / "2026-11-23" / "АСУ_ТП.pdf"
DEFAULT_OUT = ROOT / "project" / "new-project.json"
# Каталог платформы АРКС400 (артикулы, ширины, каналы, описания) — не данные
# объекта: один и тот же для всех ТЗ. Нужен формулам количества строк 23–56
# (VLOOKUP по листу «Service») и описаниям в Word/Excel.
PLATFORM_CATALOG = ROOT / "project" / "anonymised-project.json"

# Подписи таблиц — общие для ТЗ того же структурного вида (Приложения А/Д,
# п. 4.3.5.1). Ищем по подписи, а не по номеру страницы и не по объектным
# строкам вроде «Итого ШК — 10, ШУСО — 27»: новый объект называет шкафы
# иначе, а «Таблица А.2» — устойчивый заголовок.
CAPTIONS = {
    "a2": re.compile(r"Табл(?:ица|.)\s*А\.2\b"),
    "t411": re.compile(r"Табл(?:ица|.)\s*4\.11\b"),
}


def pv(
    document: str,
    value: object,
    page: int | None,
    locator: str,
    status: str = "stated",
    section: str | None = None,
) -> dict:
    return {
        "value": value,
        "status": status,
        "source": {
            "document": document,
            "page": page,
            "locator": locator,
            "section": section,
        },
    }


def prov(
    document: str, locator: str, page: int | None = None, section: str | None = None
) -> dict:
    return {"document": document, "page": page, "locator": locator, "section": section}


def clean_text(text: str) -> str:
    """Неразрывные пробелы текстового слоя PDF → обычные.

    Разделитель тысяч в числах А.2 у генераторов PDF бывает U+00A0/U+202F,
    а NUM из extract_tz ждёт обычный пробел.
    """
    return text.replace("\u00a0", " ").replace("\u202f", " ")


def find_default_pdf() -> Path | None:
    """PDF ТЗ по умолчанию: finished job, иначе новейшая датированная папка.

    Если finished PDF (2026-11-23) на месте — он (прежнее поведение, на
    котором стоит детерминизм); иначе первый по имени PDF самой новой
    (по имени папки) папки io-vba/Projects/<дата>/.
    """
    if DEFAULT_PDF.is_file():
        return DEFAULT_PDF
    if not PROJECTS_DIR.is_dir():
        return None
    folders = sorted(
        {p.parent for p in PROJECTS_DIR.glob("*/*.pdf")},
        key=lambda d: d.name,
        reverse=True,
    )
    for folder in folders:
        pdfs = sorted(folder.glob("*.pdf"))
        if pdfs:
            return pdfs[0]
    return None


def candidates() -> list[Path]:
    """Все ТЗ, которые может выбрать find_default_pdf (для предупреждения)."""
    out = []
    if DEFAULT_PDF.is_file():
        out.append(DEFAULT_PDF)
    if PROJECTS_DIR.is_dir():
        for folder in sorted(PROJECTS_DIR.glob("*/*.pdf")):
            if folder not in out:
                out.append(folder)
    return out


def resolve_pdf(pdf: Path | None) -> Path | None:
    """Явный --pdf всегда в приоритете; без него — find_default_pdf()."""
    return pdf if pdf is not None else find_default_pdf()


def warn_if_ambiguous(chosen: Path | None) -> None:
    """Без --pdf выбирается finished PDF, а не свежее ТЗ — сказать об этом.

    Иначе новое ТЗ, положенное в io-vba/Projects/<дата>/, молча не берётся:
    скелет строится по старому объекту, и это выглядит как ошибка инструмента.
    """
    found = candidates()
    if chosen is None or len(found) < 2:
        return
    print(
        "ВНИМАНИЕ: подходящих ТЗ несколько — берётся "
        f"{chosen.name}; укажите --pdf, если нужен другой: "
        + ", ".join(str(p.relative_to(ROOT)) for p in found),
        file=sys.stderr,
    )


def read_pages(pdf: Path) -> tuple[dict[int, str], int, str]:
    """Тексты страниц, их число и sha256 файла (детерминированные входы)."""
    # Импорт внутри функции: locate/parse_a2/plan_columns проверяются тестами
    # без pypdf (в CI Node-джоба его нет), а сам CLI без pypdf честно скажет.
    try:
        from pypdf import PdfReader
    except ImportError as exc:  # pragma: no cover - зависит от окружения
        raise SystemExit(
            "нет pypdf: установите python3 -m pip install -r tools/requirements.txt"
        ) from exc
    reader = PdfReader(str(pdf))
    pages = {
        n: clean_text(page.extract_text() or "")
        for n, page in enumerate(reader.pages, 1)
    }
    digest = hashlib.sha256(pdf.read_bytes()).hexdigest()
    return pages, len(reader.pages), digest


def locate(pages: dict[int, str]) -> dict[str, int]:
    """Страница каждой таблицы — по подписи, с разбором при нескольких ссылках.

    Подпись может встретиться в оглавлении/перекрёстных ссылках на других
    страницах. Поэтому: если подпись одна — она; если несколько — для А.2
    берём страницу, чья таблица разбирается целиком (суммы сходятся), для
    4.11 — страницу с фразой «по N ЦП». Ничего не подошло — громкая ошибка.
    """
    a2_hits = [n for n, text in pages.items() if CAPTIONS["a2"].search(text)]
    if not a2_hits:
        raise ValueError("подпись Табл. А.2 не найдена ни на одной странице")
    if len(a2_hits) == 1:
        a2_page = a2_hits[0]
    else:
        a2_page = None
        for n in a2_hits:
            try:
                parse_a2(pages[n], n, "проверка подписи")
            except (AssertionError, ValueError):
                continue
            a2_page = n
            break
        if a2_page is None:
            raise ValueError(
                f"подпись Табл. А.2 на страницах {a2_hits}, но таблица "
                "целиком не разбирается ни на одной из них"
            )
    t411_hits = [n for n, text in pages.items() if CAPTIONS["t411"].search(text)]
    if not t411_hits:
        raise ValueError("подпись Табл. 4.11 не найдена ни на одной странице")
    ctrl_hits = [n for n in t411_hits if re.search(r"по\s+\d+\s+ЦП", pages[n])]
    if ctrl_hits:
        t411_page = ctrl_hits[0]
    elif len(t411_hits) == 1:
        t411_page = t411_hits[0]
    else:
        raise ValueError(
            f"подпись Табл. 4.11 на страницах {t411_hits}, но фразы "
            "«по N ЦП» нет ни на одной из них"
        )
    return {"a2": a2_page, "t411": t411_page}


def parse_a2(text: str, page: int, document: str) -> tuple[dict, dict]:
    """Строки и «Итого» Табл. А.2 — теми же регулярками, что T9."""
    pairs: dict[str, dict] = {}
    totals: dict[str, dict] = {}
    for line in text.splitlines():
        line = line.strip()
        m = ROW_A2.match(line)
        if m:
            kp = "LSU-NOV" if m.group(1) == "ЛСУ НОВ" else m.group(1)
            vals = [num(x) for x in m.groups()[1:]]
            entry: dict[str, dict] = {}
            for i, name in enumerate(COLS_A2):
                entry[name] = pv(
                    document,
                    vals[2 * i],
                    page,
                    f"Табл. А.2, {kp}, без резерва",
                    section="Приложение А",
                )
                entry[name + "_reserve"] = pv(
                    document,
                    vals[2 * i + 1],
                    page,
                    f"Табл. А.2, {kp}, с резервом",
                    section="Приложение А",
                )
            for i, name in enumerate(("hart", "vibro", "drives", "other")):
                entry[name] = pv(
                    document,
                    vals[8 + i],
                    page,
                    f"Табл. А.2, {kp}, {name}",
                    section="Приложение А",
                )
            pairs[kp] = entry
            continue
        m = TOTAL_A2.match(line)
        if m:
            vals = [num(x) for x in m.groups()]
            for i, name in enumerate(COLS_A2):
                totals[name] = pv(
                    document,
                    vals[2 * i],
                    page,
                    "Табл. А.2, Итого, без резерва",
                    section="Приложение А",
                )
                totals[name + "_reserve"] = pv(
                    document,
                    vals[2 * i + 1],
                    page,
                    "Табл. А.2, Итого, с резервом",
                    section="Приложение А",
                )
            for i, name in enumerate(("hart", "vibro", "drives", "other")):
                totals[name] = pv(
                    document,
                    vals[8 + i],
                    page,
                    f"Табл. А.2, Итого, {name}",
                    section="Приложение А",
                )
    if not pairs:
        raise ValueError("Табл. А.2 не содержит ни одной строки КП")
    if not totals:
        raise ValueError("Табл. А.2 не содержит строки «Итого»")
    for key in COLS_A2:
        got = sum(g[key]["value"] for g in pairs.values())
        got_r = sum(g[key + "_reserve"]["value"] for g in pairs.values())
        assert got == totals[key]["value"], f"А.2 {key}: строки != Итого"
        assert got_r == totals[key + "_reserve"]["value"], (
            f"А.2 {key}_reserve: строки != Итого"
        )
    for key in FIELDS_A2[4:]:
        got = sum(g[key]["value"] for g in pairs.values())
        assert got == totals[key]["value"], f"А.2 {key}: строки != Итого"
    return pairs, totals


def parse_ctrls(text: str, page: int, document: str) -> dict:
    """«Резервированные контроллерные пары (по 2 ЦП)» из Табл. 4.11."""
    m = re.search(r"по\s+(\d+)\s+ЦП", text)
    if m:
        return pv(
            document,
            int(m.group(1)),
            page,
            "Табл. 4.11, «по N ЦП»",
            section="4.3.5.1",
        )
    return pv(
        document,
        2,
        page,
        "Табл. 4.11: «по N ЦП» не найдено — принято 2",
        section="4.3.5.1",
        status="assumed",
    )


def cover_fields(text: str) -> tuple[str, str]:
    """Редакция и дата с титульного листа («Редакция 2 от 12.11.2026»)."""
    revision = ""
    date = ""
    m = re.search(r"Редакция\s+([0-9A-Za-zА-Яа-я.]+)", text)
    if m:
        revision = m.group(1)
    m = re.search(r"\b(\d{2}\.\d{2}\.\d{4})\b", text)
    if m:
        d, mo, y = m.group(1).split(".")
        date = f"{y}-{mo}-{d}"
    return revision, date


def platform_catalog(project_file: Path = PLATFORM_CATALOG) -> list[dict]:
    """Раздел `catalog.articles` платформы из общего файла проекта.

    Каталог платформы (артикулы, ширины, каналы, описания) — не данные объекта:
    он один и тот же для всех ТЗ и нужен формулам количества строк 23–56
    (VLOOKUP по листу «Service») и описаниям в Word/Excel. Берётся из
    `project/anonymised-project.json` (тот же раздел, что у finished job).
    """
    if not project_file.is_file():
        return []
    raw = json.loads(project_file.read_text(encoding="utf-8"))
    return raw.get("catalog", {}).get("articles") or []


def io_pair(code: str, kp: str, totals: dict) -> dict:
    """Раздел `io_inputs` одной пары: параметры листа «1» и матрица столбцов.

    Матрица синтезируется из Табл. А.2 (`plan_columns`): сигналы — в основной
    физический столбец типа, резерв — туда же, HART — в столбец Q. Правило
    проверено на 11 книгах finished job (`tools/build_bom.py --check`).
    Параметры B18/D12–D20 — значения шаблона, одинаковые во всех 11 книгах.
    D21 (число шкафов) до раскладки неизвестно: 0, его уточняет
    `scripts/place-project.js` (строки 45–46 — блоки питания).
    """
    params = {**DEFAULT_PARAMS, "D21": 0}
    for row, article in ROW_ARTICLES.items():
        params[f"C{row}"] = article
    return {
        "source_book": code,
        "saved_D21": 0,
        "params": params,
        "cols": plan_columns(totals),
    }


def slug(code: str) -> str:
    return re.sub(r"[^0-9A-Za-z]+", "_", code).strip("_").lower() or "scheme"


def build_project(
    pdf: Path,
    code: str,
    customer: str,
    object_name: str,
    revision: str,
    date: str,
    anonymised: bool,
) -> dict:
    pdf = Path(pdf).resolve()
    pages, page_count, digest = read_pages(pdf)
    found = locate(pages)
    pairs, totals = parse_a2(pages[found["a2"]], found["a2"], code)
    ctrls = parse_ctrls(pages[found["t411"]], found["t411"], code)
    cover_rev, cover_date = cover_fields(pages.get(1, ""))
    revision = revision or cover_rev
    date = date or cover_date

    def text_input(value: str, locator: str, status: str) -> dict:
        return pv(code, value, 1, locator, status)

    meta = {
        "project_code": text_input(code, "флаг --code", "assumed"),
        "customer": text_input(
            customer,
            "флаг --customer",
            "assumed" if customer else "ask_customer",
        ),
        "object": text_input(
            object_name,
            "флаг --object",
            "assumed" if object_name else "ask_customer",
        ),
        "revision": text_input(
            revision,
            "титульный лист / флаг --revision",
            "stated" if revision else "ask_customer",
        ),
        "date": text_input(
            date,
            "титульный лист / флаг --date",
            "stated" if date else "ask_customer",
        ),
        "anonymised": anonymised,
        "anonymisation_map": {},
    }
    if anonymised:
        from anonymise_tz import ANON_MAP

        # В файле — как в finished job: анонимное значение → исходное.
        meta["anonymisation_map"] = {anon: real for real, anon in ANON_MAP.items()}

    cabinets = []
    auto_cabs = []
    for kp in sorted(pairs, key=lambda k: (len(k), k)):
        g = pairs[kp]
        totals_row = {
            name: pv(
                code,
                g[name]["value"],
                found["a2"],
                g[name]["source"]["locator"],
                section="Приложение А",
            )
            for name in COLS_A2
        }
        cabinets.append(
            {
                "id": f"{kp}-C1",
                "kp": kp,
                "cabinet_no": 1,
                "controller_count": ctrls,
                # Рейки считает раскладка (книги IO): пока её нет — 0.
                "rail_count": 0,
                "signal_totals": totals_row,
                "source": prov(
                    code,
                    "Табл. А.2 (каналы КП) + Табл. 4.11 (ЦП)",
                    found["a2"],
                    section="Приложение А",
                ),
                "status": "derived",
            }
        )
        auto = {
            "id": pv(code, f"AUTO-{kp}", None, "Табл. А.1/А.2", "derived"),
            "name": pv(code, f"ШК {kp}", None, "Табл. А.1", "assumed"),
            "ctrls": ctrls,
            "di": pv(
                code,
                g["di"]["value"] > 0,
                found["a2"],
                "Табл. А.2 (DI > 0)",
                section="Приложение А",
            ),
            "do": pv(
                code,
                g["do"]["value"] > 0,
                found["a2"],
                "Табл. А.2 (DO > 0)",
                section="Приложение А",
            ),
            "ai": pv(
                code,
                g["ai"]["value"] > 0,
                found["a2"],
                "Табл. А.2 (AI > 0)",
                section="Приложение А",
            ),
            "ao": pv(
                code,
                g["ao"]["value"] > 0,
                found["a2"],
                "Табл. А.2 (AO > 0)",
                section="Приложение А",
            ),
            "diN": pv(
                code,
                g["di"]["value"],
                found["a2"],
                "Табл. А.2 (DI без резерва)",
                section="Приложение А",
            ),
            "doN": pv(
                code,
                g["do"]["value"],
                found["a2"],
                "Табл. А.2 (DO без резерва)",
                section="Приложение А",
            ),
            "aiN": pv(
                code,
                g["ai"]["value"],
                found["a2"],
                "Табл. А.2 (AI без резерва)",
                section="Приложение А",
            ),
            "aoN": pv(
                code,
                g["ao"]["value"],
                found["a2"],
                "Табл. А.2 (AO без резерва)",
                section="Приложение А",
            ),
        }
        auto_cabs.append(auto)

    # Матрица листа «1» по каждой паре: без неё `tools/build_bom.py` не может
    # посчитать количества строк 23–56 (и, значит, раскладку и спецификацию).
    io_pairs = {}
    for kp in sorted(pairs, key=lambda k: (len(k), k)):
        g = pairs[kp]
        io_pairs[kp] = io_pair(
            code,
            kp,
            {
                "di": g["di"]["value"],
                "di_reserve": g["di_reserve"]["value"],
                "do": g["do"]["value"],
                "do_reserve": g["do_reserve"]["value"],
                "ai": g["ai"]["value"],
                "ai_reserve": g["ai_reserve"]["value"],
                "ao": g["ao"]["value"],
                "ao_reserve": g["ao_reserve"]["value"],
                "hart": g["hart"]["value"],
                "drives": g["drives"]["value"],
                "other": g["other"]["value"],
            },
        )

    # G16 — все цифровые: ЧРП/УПП + прочие (322) + вибро по Ethernet (598).
    g16 = (
        totals["drives"]["value"] + totals["other"]["value"] + totals["vibro"]["value"]
    )
    # G10 = сумма сохранённых D21: без раскладки 0 (work_lines сверяет это).
    g10_loc = "раскладка не выполнена — G10 заполняется после книг IO"

    work_lines = [
        {
            "cell": cell,
            "name": name,
            "formula": formula,
            "status": "derived",
            "source": prov(
                "Gen_TKP.xlsm",
                f"Сводная спецификация!{cell}",
            ),
        }
        for cell, name, formula in (
            (
                "G21",
                "Разработка проекта в части ПТК АСУ ТП",
                "=(G12*90+G13*225+G14*33+G15*33+G16*22.5)*G18*85*0.45*0.75",
            ),
            (
                "G22",
                "Разработка ППО",
                "=(G12*90+G13*225+G14*33+G15*33+G16*22.5)*G18*85*0.55*0.75",
            ),
            ("G23", "Заказ и сборка оборудования", "=2*G10*28000"),
            (
                "G24",
                "Доставка оборудования",
                "=10*G10*28000*0.75",
            ),
            ("G25", "Прочие работы (икономические статьи)", "=300000"),
        )
    ]

    project = {
        "format": "merged-asutp-project",
        "version": 1,
        "meta": meta,
        "sources": [
            {
                "id": code,
                "filename": str(
                    pdf.relative_to(ROOT) if pdf.is_relative_to(ROOT) else pdf.name
                ),
                "role": f"ТЗ заказчика ({page_count} с.)",
                "pages": page_count,
                "sha256_or_note": f"sha256 {digest}",
            }
        ],
        "catalog": {
            # Каталог платформы (не объекта): артикулы, ширины, каналы и
            # описания из project/catalog.json — источник VLOOKUP-формул BOM.
            "articles": platform_catalog(),
            "join_issues": pv(
                "project/anonymised-project.json",
                "каталог платформы АРКС400; цены и заказ — за владельцем (D6)",
                None,
                "project/anonymised-project.json → catalog.articles",
                "derived",
            ),
            "only_service": [],
            "only_pricebook": [],
            "described_differently": [],
            "backtick_articles": [],
        },
        "signal_classes": [],
        "signals_answer_key": {
            "path": "acceptance/data/signals_answer_key.csv",
            "rows": pv(
                code,
                0,
                None,
                "поименный реестр ещё не построен — ждёт книги IO",
                "derived",
            ),
            "sha256": hashlib.sha256(b"").hexdigest(),
        },
        "cabinets": cabinets,
        "io_inputs": {
            "source": prov(
                code,
                "Табл. А.2 → матрица листа «1» (plan_columns)",
            ),
            "status": "derived",
            "controller_pairs": io_pairs,
        },
        "placement": {
            "source": prov(
                code,
                "раскладка не выполнена — node scripts/place-project.js",
            ),
            "status": "derived",
            "total_items": 0,
            "controller_pairs": {},
        },
        "links": [],
        "specification": {
            "source": prov(
                code,
                "строки спецификации ждут книги IO (D23:D56)",
            ),
            "status": "derived",
            "total_rows": 0,
            "total_quantity": 0,
            "rows": [],
        },
        "tkp": {
            "G10": pv(code, 0, None, g10_loc, "derived"),
            "G12": pv(
                code,
                totals["ai"]["value"],
                found["a2"],
                "Табл. А.2, Итого AI без резерва",
                section="Приложение А",
            ),
            "G13": pv(
                code,
                totals["ao"]["value"],
                found["a2"],
                "Табл. А.2, Итого AO без резерва",
                section="Приложение А",
            ),
            "G14": pv(
                code,
                totals["di"]["value"],
                found["a2"],
                "Табл. А.2, Итого DI без резерва",
                section="Приложение А",
            ),
            "G15": pv(
                code,
                totals["do"]["value"],
                found["a2"],
                "Табл. А.2, Итого DO без резерва",
                section="Приложение А",
            ),
            "G16": pv(
                code,
                g16,
                found["a2"],
                "Табл. А.2: ЧРП/УПП + прочие цифровые + вибро (Ethernet)",
                section="Приложение А",
            ),
            "G18": pv(
                code,
                1,
                None,
                "Сводная спецификация!G18 (коэффициент шаблона)",
                "stated",
            ),
            "work_lines": work_lines,
        },
        "scheme": {
            "format": "structural-scheme",
            "version": 2,
            "project": {
                "title": text_input(
                    object_name or code,
                    "флаг --object / --code",
                    "assumed",
                ),
                "fileName": pv(
                    code,
                    slug(code),
                    None,
                    "флаг --code",
                    "assumed",
                ),
            },
            "opItems": [],
            "racks": [],
            "netCabs": [],
            "autoCabs": auto_cabs,
        },
    }
    return project


# ==============================================================================
# Расширенный ввод опросных листов: JSON, CSV и текстовый PDF (structured_and_pdf).
# Поддерживает 1 группу на участок, резерв 10 % (ceil, мин. +1), NAMUR (1bar_2di),
# выбор барьера NAMUR (ЛПА-340-100 / ЛПА-142-101), явную запись Ethernet в
# таблицу и пустые поля номера/даты КП для ручного заполнения.
# ==============================================================================

DIGITAL_PROTOCOL_NAMES: tuple[tuple[str, str], ...] = (
    ("ethernet", "Ethernet"),
    ("profibus", "Profibus DP"),
    ("foundation_fieldbus", "Foundation Fieldbus"),
    ("modbus_rs232", "Modbus RS-232"),
    ("modbus_rs485", "Modbus RS-485"),
)

_SIGNAL_LABEL_MAP: dict[str, str] = {
    "ai тп": "ai_tc",
    "ai tc": "ai_tc",
    "тп": "ai_tc",
    "термопары": "ai_tc",
    "ai тп exi": "ai_tc_exi",
    "ai rtd": "ai_rtd",
    "rtd": "ai_rtd",
    "ai rtd exi": "ai_rtd_exi",
    "ai 4-20": "ai_4_20",
    "ai 4–20": "ai_4_20",
    "4-20": "ai_4_20",
    "4–20": "ai_4_20",
    "ai": "ai_4_20",
    "ai 4-20 exi": "ai_4_20_exi",
    "ai 0-10": "ai_0_10",
    "ai hart": "ai_hart",
    "ao": "ao",
    "ao 4-20": "ao",
    "ao 4–20": "ao",
    "ao exi": "ao_exi",
    "ao hart": "ao_hart",
    "di 24": "di_24",
    "di 24в": "di_24",
    "di 24в сух": "di_24",
    "di сух": "di_24",
    "сухой контакт 24в": "di_24",
    "сух 24в": "di_24",
    "di": "di_24",
    "di 24 exi": "di_24_exi",
    "di exi": "di_24_exi",
    "di namur": "di_namur",
    "namur": "di_namur",
    "намур": "di_namur",
    "di 220": "di_220",
    "di 220в": "di_220",
    "do 220": "do_220",
    "do 220в": "do_220",
    "do 24": "do_24",
    "do 24в": "do_24",
    "do": "do_24",
    "do 24 exi": "do_24_exi",
    "fi": "fi",
    "fi exi": "fi_exi",
    "ethernet": "ethernet",
    "profibus dp": "profibus",
    "profibus": "profibus",
    "foundation fieldbus": "foundation_fieldbus",
    "ff": "foundation_fieldbus",
    "modbus rs-232": "modbus_rs232",
    "modbus rs232": "modbus_rs232",
    "modbus 232": "modbus_rs232",
    "modbus rs-485": "modbus_rs485",
    "modbus rs485": "modbus_rs485",
    "modbus 485": "modbus_rs485",
}


def _norm_header_key(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "").strip().lower().replace("_", " "))


def _to_int(val: object) -> int:
    if val is None or isinstance(val, bool):
        return 0
    s = str(val).strip().replace(",", ".")
    if not s:
        return 0
    try:
        n = int(float(s))
        return max(0, n)
    except ValueError:
        return 0


def _to_bool(val: object, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if val is None or val == "":
        return default
    s = str(val).strip().lower()
    if s in ("да", "yes", "true", "1", "y", "+"):
        return True
    if s in ("нет", "no", "false", "0", "n", "-"):
        return False
    return default


def _slug_kp(raw: str, idx: int) -> str:
    text = str(raw or "").strip()
    if text:
        return text
    return f"Уч-{idx}"


# Служебные ключи группы опросного листа (не сигналы): в плоской записи
# они лежат рядом с количествами и не должны считаться опечатками.
QUESTIONNAIRE_META_KEYS = {
    "code",
    "kp",
    "id",
    "name",
    "участок",
    "signals",
    "controller_count",
    "ctrls",
    "ethernet_note",
    "note",
    "примечание",
}


def unknown_signal_keys(raw: dict) -> list[str]:
    """Ключи сигналов, которые normalize_signals отбросит молча (опечатки).

    Понимает оба написания: канонические snake_case (ai_tc, di_namur) и
    подписи формы («AI ТП», «NAMUR»); служебные ключи группы пропускает.
    """
    canonical = set(SIGNAL_ALIASES)
    unknown: list[str] = []
    for key in raw:
        low = str(key).strip().lower()
        spaced = low.replace("_", " ")
        if low in QUESTIONNAIRE_META_KEYS or spaced in QUESTIONNAIRE_META_KEYS:
            continue
        if low in canonical or low in _SIGNAL_LABEL_MAP or spaced in _SIGNAL_LABEL_MAP:
            continue
        unknown.append(str(key))
    return unknown


def load_questionnaire_json(path: Path) -> dict:
    """Прочитать структурированный опросный лист из JSON."""
    raw = json.loads(path.read_text(encoding="utf-8-sig"))
    if isinstance(raw, list):
        return {"meta": {}, "defaults": {}, "groups": raw}
    if not isinstance(raw, dict):
        raise TypeError(
            "JSON опросного листа должен быть объектом или списком участков"
        )
    groups = (
        raw.get("groups")
        or raw.get("uchastki")
        or raw.get("участки")
        or raw.get("kp")
        or raw.get("pairs")
    )
    if not isinstance(groups, list) or not groups:
        raise ValueError("в JSON опросного листа нет непустого списка groups/участки")
    return {
        "meta": raw.get("meta") if isinstance(raw.get("meta"), dict) else {},
        "defaults": raw.get("defaults")
        if isinstance(raw.get("defaults"), dict)
        else (raw.get("config") if isinstance(raw.get("config"), dict) else {}),
        "groups": groups,
        "digital_protocols_checked": list(raw.get("digital_protocols_checked") or []),
        "digital_notes": str(raw.get("digital_notes") or ""),
    }


def _split_csv_line(line: str, delim: str) -> list[str]:
    reader = csv.reader(io.StringIO(line), delimiter=delim)
    return next(reader, [])


def load_questionnaire_csv(path: Path) -> dict:
    """Прочитать структурированный опросный лист из CSV (UTF-8, разделитель , / ; / таб)."""
    text = path.read_text(encoding="utf-8-sig")
    lines = [
        ln for ln in text.splitlines() if ln.strip() and not ln.lstrip().startswith("#")
    ]
    if len(lines) < 2:
        raise ValueError(
            "CSV опросного листа должен содержать заголовок и хотя бы одну строку участка"
        )
    first = lines[0]
    delim = (
        ";"
        if first.count(";") >= first.count(",")
        and first.count(";") >= first.count("\t")
        else ("\t" if first.count("\t") > first.count(",") else ",")
    )
    rows = list(csv.DictReader(io.StringIO("\n".join(lines)), delimiter=delim))
    if not rows:
        raise ValueError("CSV опросного листа не содержит строк данных")
    groups: list[dict] = []
    protocols_seen: set[str] = set()
    for idx, row in enumerate(rows, 1):
        low = {
            _norm_header_key(k): (v or "").strip()
            for k, v in row.items()
            if k is not None
        }
        code_val = (
            low.get("code")
            or low.get("kp")
            or low.get("кп")
            or low.get("код")
            or low.get("шифр")
            or _slug_kp("", idx)
        )
        name_val = (
            low.get("name")
            or low.get("участок")
            or low.get("наименование")
            or low.get("шкаф")
            or code_val
        )
        ctrls = (
            _to_int(
                low.get("controller_count") or low.get("controllers") or low.get("цп")
            )
            or 2
        )
        signals: dict[str, int] = {}
        for raw_k, raw_v in low.items():
            canon = _SIGNAL_LABEL_MAP.get(raw_k)
            if canon is None:
                canon = _SIGNAL_LABEL_MAP.get(raw_k.replace("_", " "))
            if canon is not None and raw_v != "":
                signals[canon] = signals.get(canon, 0) + _to_int(raw_v)
                if (
                    canon
                    in (
                        "ethernet",
                        "profibus",
                        "foundation_fieldbus",
                        "modbus_rs232",
                        "modbus_rs485",
                    )
                    and _to_int(raw_v) > 0
                ):
                    protocols_seen.add(canon)
        group: dict = {
            "code": code_val,
            "name": name_val,
            "controller_count": ctrls,
            "signals": signals,
        }
        if low.get("note") or low.get("примечание"):
            group["ethernet_note"] = low.get("note") or low.get("примечание")
        groups.append(group)
    return {
        "meta": {},
        "defaults": {},
        "groups": groups,
        "digital_protocols_checked": sorted(protocols_seen),
        "digital_notes": "",
    }


QUESTIONNAIRE_TEMPLATE_SIGNALS = (
    "ai_tc",
    "ai_rtd",
    "ai_4_20",
    "ao",
    "di_24",
    "di_namur",
    "di_220",
    "do_24",
    "do_220",
    "fi",
    "ethernet",
)


def questionnaire_template(
    groups: int = 4,
    *,
    code: str = "",
    reserve_percent: float = 10.0,
    reserve_rounding: str = "ceil",
    namur_rule: str = "1bar_2di",
    namur_barrier: str = "ЛПА-340-100",
    controller_redundancy: str = "Yes",
) -> dict:
    """Пустой опросный лист: участки с нулями — заполнить по бумажной форме.

    Формат тот же, что читает --from-json / --from-csv, поэтому шаблон можно
    заполнить вручную (Excel, текстовый редактор) и сразу подать в конвейер.
    """
    count = max(1, min(int(groups), 40))
    return {
        "meta": {
            "project_code": code,
            "proposal_number": "",
            "customer": "",
            "object": "",
            "date": "",
        },
        "defaults": {
            "reserve_percent": float(reserve_percent),
            "reserve_rounding": reserve_rounding,
            "controller_redundancy": controller_redundancy,
            "namur_rule": namur_rule,
            "namur_barrier": namur_barrier,
        },
        "digital_protocols_checked": ["Ethernet"],
        "groups": [
            {
                "code": f"U{i}",
                "name": f"Участок {i}",
                "signals": {key: 0 for key in QUESTIONNAIRE_TEMPLATE_SIGNALS},
                "ethernet_note": "",
            }
            for i in range(1, count + 1)
        ],
    }


def write_questionnaire_template(path: Path, doc: dict) -> None:
    """Записать шаблон: .csv — таблица участков, иначе JSON для --from-json."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".csv":
        header = ["code", "name", *QUESTIONNAIRE_TEMPLATE_SIGNALS, "note"]
        buffer = io.StringIO()
        writer = csv.writer(buffer, lineterminator="\n")
        writer.writerow(header)
        for group in doc["groups"]:
            signals = group.get("signals") or {}
            writer.writerow(
                [
                    group.get("code", ""),
                    group.get("name", ""),
                    *[signals.get(key, 0) for key in QUESTIONNAIRE_TEMPLATE_SIGNALS],
                    group.get("ethernet_note", ""),
                ]
            )
        path.write_text(buffer.getvalue(), encoding="utf-8")
        return
    path.write_text(
        json.dumps(doc, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def _detect_checked_flag(text: str, pattern: str) -> bool | None:
    """Определить отмеченный чекбокс ([x]/☑/✓/да/нет) в тексте опросного листа."""
    m = re.search(pattern, text, re.IGNORECASE)
    if not m:
        return None
    before = text[max(0, m.start() - 10) : m.start()]
    after_raw = text[m.end() : min(len(text), m.end() + 30)]
    # Обрезаем хвост до границы соседнего поля (двойной пробел / следующая метка).
    boundary = re.search(
        r"(?:\s{2,}|\s+(?:IP\d+|освещени\w*|SCADA|резервировани\w*|автоматизац\w*))",
        after_raw,
        re.IGNORECASE,
    )
    after = after_raw[: boundary.start()] if boundary else after_raw
    if re.search(r"\[\s*[xXхХvV✓]\s*\]|[☑✓✔]", before) or re.search(
        r"\[\s*[xXхХvV✓]\s*\]|[☑✓✔]", after
    ):
        return True
    if re.search(r"\[\s*\]|[☐]", before) or re.search(r"\[\s*\]|[☐]", after):
        return False
    if re.search(
        r"(?:^|[\s:–—-])(нет|no|не\s+требуется|отсутствует)\b", after, re.IGNORECASE
    ):
        return False
    if re.search(
        r"(?:^|[\s:–—-])(да|yes|требуется|предусмотрено)\b", after, re.IGNORECASE
    ):
        return True
    return None


def _header_to_signal_key(cell: str) -> str | None:
    norm = _norm_header_key(cell)
    norm = re.sub(r"\(.*?\)", "", norm).strip()
    if norm in (
        "участок",
        "наименование",
        "название",
        "кп",
        "код",
        "шифр",
        "шкаф",
        "№",
        "n",
        "п/п",
        "цп",
        "контроллеры",
        "примечание",
        "note",
        "всего",
        "итого",
    ):
        return None
    if norm in _SIGNAL_LABEL_MAP:
        return _SIGNAL_LABEL_MAP[norm]
    compact = norm.replace(" ", "").replace("–", "-")
    aliases = {
        "aitp": "ai_tc",
        "aitexi": "ai_tc_exi",
        "aitc": "ai_tc",
        "airtd": "ai_rtd",
        "ai4-20": "ai_4_20",
        "ai420": "ai_4_20",
        "ai": "ai_4_20",
        "ao": "ao",
        "di24": "di_24",
        "di24в": "di_24",
        "disuh": "di_24",
        "disux": "di_24",
        "di": "di_24",
        "dinamur": "di_namur",
        "namur": "di_namur",
        "di220": "di_220",
        "di220в": "di_220",
        "do220": "do_220",
        "do220в": "do_220",
        "do24": "do_24",
        "do24в": "do_24",
        "do": "do_24",
        "fi": "fi",
        "eth": "ethernet",
        "ethernet": "ethernet",
        "profibusdp": "profibus",
        "profibus": "profibus",
        "ff": "foundation_fieldbus",
        "foundationfieldbus": "foundation_fieldbus",
        "modbusrs-232": "modbus_rs232",
        "modbusrs232": "modbus_rs232",
        "modbus232": "modbus_rs232",
        "modbusrs-485": "modbus_rs485",
        "modbusrs485": "modbus_rs485",
        "modbus485": "modbus_rs485",
    }
    return aliases.get(compact)


def parse_questionnaire_pdf(pages: dict[int, str], filename: str) -> dict:
    """Разобрать текстовый слой PDF-опросного листа общего вида (участки + I/O + условия)."""
    full_text = "\n".join(pages[n] for n in sorted(pages))
    if len(full_text.strip()) < 20:
        raise ValueError(
            "в PDF отсутствует текстовый слой (вероятно, это скан без OCR); "
            "для сканированных опросных листов используйте --from-json или --from-csv"
        )
    doc_text = clean_text(full_text)

    # Общие инженерные признаки опросного листа.
    defaults: dict = {}
    if re.search(r"передач\w*\s+и\s+модернизац", doc_text, re.IGNORECASE):
        defaults["automation_type"] = "Передача и модернизация"
    elif re.search(r"модернизац", doc_text, re.IGNORECASE):
        defaults["automation_type"] = "Модернизация"
    elif re.search(r"новая\s+асу\s+тп", doc_text, re.IGNORECASE):
        defaults["automation_type"] = "Новая АСУ ТП"

    scada = _detect_checked_flag(doc_text, r"(?:наличие\s+)?SCADA")
    if scada is not None:
        defaults["scada"] = scada
    elif re.search(r"без\s+SCADA", doc_text, re.IGNORECASE):
        defaults["scada"] = False

    ctrl_red = _detect_checked_flag(
        doc_text, r"резервировани\w*\s+(?:контроллер|ЦП|ПЛК)"
    )
    if ctrl_red is not None:
        defaults["controller_redundancy"] = "Yes" if ctrl_red else "No"

    lighting = _detect_checked_flag(doc_text, r"освещени\w*\s+(?:в\s+)?шкаф")
    if lighting is not None:
        defaults["cabinet_lighting"] = lighting

    m_ip = re.search(r"\bIP\s*(\d{2})\b", doc_text, re.IGNORECASE)
    if m_ip:
        defaults["cabinet_ip"] = f"IP{m_ip.group(1)}"

    climate_bits = []
    m_temp = re.search(r"(?:до\s*)?\+\s*\d+\s*°?\s*[CС]", doc_text)
    if m_temp:
        climate_bits.append(m_temp.group(0).strip())
    if re.search(r"запыл[её]нн", doc_text, re.IGNORECASE):
        climate_bits.append("запылённость")
    if climate_bits:
        defaults["climate"] = ", ".join(climate_bits)

    m_res = re.search(
        r"резерв\s*(?:сигналов)?\s*[:\-–—]?\s*(\d+(?:[.,]\d+)?)\s*%",
        doc_text,
        re.IGNORECASE,
    )
    if m_res:
        defaults["reserve_percent"] = float(m_res.group(1).replace(",", "."))

    # Протоколы цифровых интерфейсов: ищем строку/блок протоколов.
    digital_protocols_checked: list[str] = []
    for proto_key, proto_label in DIGITAL_PROTOCOL_NAMES:
        checked = _detect_checked_flag(doc_text, re.escape(proto_label))
        if checked is True:
            digital_protocols_checked.append(proto_label)

    # Явные отметки Exi в PDF: только если стоит настоящий чекбокс [x]/☑/✓ рядом с Exi.
    exi_rtd_checked = bool(
        re.search(
            r"(?:\[\s*[xXхХvV✓]\s*\]|[☑✓✔])\s*Exi\s*RTD|Exi\s*RTD\s*(?:\[\s*[xXхХvV✓]\s*\]|[☑✓✔])",
            doc_text,
            re.IGNORECASE,
        )
    )
    exi_fi_checked = bool(
        re.search(
            r"(?:\[\s*[xXхХvV✓]\s*\]|[☑✓✔])\s*Exi\s*FI|Exi\s*FI\s*(?:\[\s*[xXхХvV✓]\s*\]|[☑✓✔])",
            doc_text,
            re.IGNORECASE,
        )
    )

    # Попытка 1: таблица участков с разделителями (|, ;, табы или >=2 пробелов).
    groups: list[dict] = []
    header_cols: list[str | None] | None = None
    for raw_line in doc_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if "|" in line:
            parts = [p.strip() for p in line.strip("|").split("|")]
        elif "\t" in line:
            parts = [p.strip() for p in line.split("\t")]
        elif ";" in line and sum(ch.isdigit() for ch in line) >= 1:
            parts = [p.strip() for p in line.split(";")]
        else:
            parts = [p.strip() for p in re.split(r"\s{2,}", line)]

        if len(parts) >= 3:
            mapped = [_header_to_signal_key(p) for p in parts]
            if sum(1 for m in mapped if m is not None) >= 2:
                header_cols = mapped
                continue
            if header_cols is not None:
                first_cell = parts[0].strip()
                if re.match(r"^(итого|всего)\b", first_cell, re.IGNORECASE):
                    continue
                if first_cell and any(p.isdigit() for p in parts[1:]):
                    signals: dict[str, int] = {}
                    note = ""
                    for idx, col_key in enumerate(header_cols):
                        if idx >= len(parts):
                            break
                        val = parts[idx].strip()
                        if col_key is not None:
                            signals[col_key] = signals.get(col_key, 0) + _to_int(val)
                        elif _norm_header_key(parts[idx]) in ("примечание", "note"):
                            note = val
                    if exi_rtd_checked and "ai_rtd" in signals:
                        signals["ai_rtd_exi"] = signals.pop("ai_rtd")
                    if exi_fi_checked and "fi" in signals:
                        signals["fi_exi"] = signals.pop("fi")
                    if signals:
                        grp = {
                            "code": _slug_kp(first_cell, len(groups) + 1),
                            "name": first_cell,
                            "controller_count": 2,
                            "signals": signals,
                        }
                        if note:
                            grp["ethernet_note"] = note
                        groups.append(grp)

    # Попытка 2: построчные блоки «Участок: X» / «AI ТП: 10».
    if not groups:
        current: dict | None = None
        for raw_line in doc_text.splitlines():
            line = raw_line.strip()
            m_grp = re.match(
                r"^(?:Участок|КП|Группа)\s*[:\-–—]\s*(.+)$", line, re.IGNORECASE
            )
            if m_grp:
                if current and current["signals"]:
                    groups.append(current)
                gname = m_grp.group(1).strip()
                current = {
                    "code": _slug_kp(gname, len(groups) + 1),
                    "name": gname,
                    "controller_count": 2,
                    "signals": {},
                }
                continue
            if current is not None:
                m_kv = re.match(r"^([^:\-–—]+?)\s*[:\-–—]\s*(\d+)\s*$", line)
                if m_kv:
                    key = _header_to_signal_key(m_kv.group(1))
                    if key:
                        current["signals"][key] = current["signals"].get(key, 0) + int(
                            m_kv.group(2)
                        )
        if current and current["signals"]:
            groups.append(current)

    if not groups:
        raise ValueError(
            "в текстовом PDF не найдена таблица сигналов участков "
            "(ожидается строка заголовков с ≥2 типами сигналов и строки участков, "
            "либо блоки «Участок: …»); для произвольных сканов используйте --from-json или --from-csv"
        )
    return {
        "meta": {},
        "defaults": defaults,
        "groups": groups,
        "digital_protocols_checked": digital_protocols_checked,
        "digital_notes": "",
    }


def build_questionnaire_project(
    spec: dict,
    *,
    source_id: str,
    source_filename: str,
    source_pages: int | None,
    source_sha256: str,
    code: str,
    proposal_number: str = "",
    customer: str = "",
    object_name: str = "",
    revision: str = "",
    date: str = "",
    reserve_percent: float | None = None,
    reserve_rounding: str = "ceil",
    namur_rule: str = "1bar_2di",
    namur_barrier: str = "ЛПА-340-100",
    controller_redundancy: str | None = None,
    anonymised: bool = False,
    strict: bool = False,
) -> dict:
    """Собрать schema-валидный скелет merged-asutp-project из структурированного опросного листа.

    `strict` (режим --check) превращает неизвестные ключи сигналов в ошибку:
    иначе опечатка вроде `di_namyr` молча обнуляет сигналы участка.
    """
    meta_in = spec.get("meta") or {}
    cfg_in = spec.get("defaults") or {}
    raw_groups = spec.get("groups") or []
    if not raw_groups:
        raise ValueError("опросный лист не содержит ни одного участка/группы")

    # Разрешение параметров (CLI перекрывает входной файл, который перекрывает дефолты).
    eff_code = (
        code
        if code and code != "TZ-NEW-001"
        else str(meta_in.get("project_code") or code)
    )
    eff_proposal = str(
        proposal_number
        if proposal_number != ""
        else meta_in.get("proposal_number") or ""
    )
    eff_customer = customer or str(meta_in.get("customer") or "")
    eff_object = object_name or str(meta_in.get("object") or "")
    eff_rev = revision or str(meta_in.get("revision") or "")
    eff_date = date or str(meta_in.get("date") or "")
    eff_reserve = (
        float(reserve_percent)
        if reserve_percent is not None
        else float(cfg_in.get("reserve_percent", 10.0))
    )
    eff_reserve_mode = str(
        reserve_rounding
        if reserve_rounding != "ceil"
        else cfg_in.get("reserve_rounding") or reserve_rounding
    )
    if eff_reserve_mode not in ("ceil", "round", "none"):
        eff_reserve_mode = "ceil"
    eff_namur_rule = str(
        namur_rule
        if namur_rule != "1bar_2di"
        else cfg_in.get("namur_rule") or namur_rule
    )
    if eff_namur_rule not in ("1bar_2di", "1bar_1di", "1di_0bar"):
        eff_namur_rule = "1bar_2di"
    eff_namur_barrier = str(
        namur_barrier
        if namur_barrier != "ЛПА-340-100"
        else cfg_in.get("namur_barrier") or namur_barrier
    )
    eff_d12 = str(
        controller_redundancy
        if controller_redundancy is not None
        else cfg_in.get("controller_redundancy") or "Yes"
    )
    eff_d12 = (
        "Yes" if str(eff_d12).strip().lower() in ("yes", "true", "1", "да") else "No"
    )
    rail_len = int(
        cfg_in.get("rail_length_mm") or cfg_in.get("B18") or DEFAULT_PARAMS["B18"]
    )
    rails_per_cab = int(
        cfg_in.get("rails_per_cabinet") or cfg_in.get("D18") or DEFAULT_PARAMS["D18"]
    )
    rail_reserve = float(
        cfg_in.get("rail_reserve") or cfg_in.get("D19") or DEFAULT_PARAMS["D19"]
    )

    digital_protocols_checked: list[str] = [
        str(p)
        for p in (
            spec.get("digital_protocols_checked")
            or cfg_in.get("digital_protocols_checked")
            or []
        )
    ]
    digital_notes = str(spec.get("digital_notes") or cfg_in.get("digital_notes") or "")

    def text_input(value: str, locator: str, status: str) -> dict:
        return pv(eff_code, value, None, locator, status)

    meta = {
        "project_code": text_input(eff_code, "флаг --code / входной файл", "assumed"),
        "proposal_number": text_input(
            eff_proposal,
            "флаг --proposal-number / вход (пусто — заполнить вручную)",
            "stated" if eff_proposal else "ask_customer",
        ),
        "customer": text_input(
            eff_customer,
            "флаг --customer / вход",
            "assumed" if eff_customer else "ask_customer",
        ),
        "object": text_input(
            eff_object,
            "флаг --object / вход",
            "assumed" if eff_object else "ask_customer",
        ),
        "revision": text_input(
            eff_rev,
            "флаг --revision / вход",
            "stated" if eff_rev else "ask_customer",
        ),
        "date": text_input(
            eff_date,
            "флаг --date / вход (пусто — заполнить вручную)",
            "stated" if eff_date else "ask_customer",
        ),
        "anonymised": bool(anonymised),
        "anonymisation_map": {},
    }
    if anonymised:
        from anonymise_tz import ANON_MAP

        meta["anonymisation_map"] = {anon: real for real, anon in ANON_MAP.items()}

    cabinets: list[dict] = []
    auto_cabs: list[dict] = []
    io_pairs: dict[str, dict] = {}
    digital_rows: list[dict] = []

    tot_ai = 0
    tot_ao = 0
    tot_di = 0
    tot_do = 0
    tot_fi = 0
    tot_digital = 0

    used_kps: set[str] = set()
    for idx, grp in enumerate(raw_groups, 1):
        raw_kp = str(grp.get("code") or grp.get("kp") or grp.get("id") or "").strip()
        if not raw_kp:
            raw_kp = f"U{idx}"
        kp = raw_kp
        suffix = 2
        while kp in used_kps:
            kp = f"{raw_kp}-{suffix}"
            suffix += 1
        used_kps.add(kp)
        kp_name = str(grp.get("name") or grp.get("участок") or kp).strip()
        raw_signals = (
            grp.get("signals") if isinstance(grp.get("signals"), dict) else grp
        )
        unknown = unknown_signal_keys(raw_signals)
        if unknown:
            message = (
                f"участок «{kp_name}»: неизвестные ключи сигналов "
                f"{', '.join(sorted(unknown))} — они пропущены"
            )
            if strict:
                raise ValueError(
                    message
                    + "; допустимые ключи: ai_tc, ai_rtd, ai_4_20, ao, di_24, di_namur, "
                    "di_220, do_24, do_220, fi, ethernet и их *_exi варианты"
                )
            print(f"ВНИМАНИЕ: {message}", file=sys.stderr)
        cols, summ = plan_columns_from_signals(
            raw_signals,
            reserve_percent=eff_reserve,
            reserve_rounding=eff_reserve_mode,
            namur_rule=eff_namur_rule,
        )
        has_physical = summ["physical_total"] > 0
        default_ctrls = 2 if eff_d12 == "Yes" else 1
        ctrl_val = grp.get("controller_count") or grp.get("ctrls")
        ctrls_num = (
            _to_int(ctrl_val)
            if ctrl_val is not None
            else (default_ctrls if has_physical else 0)
        )
        ctrls_pv = pv(
            eff_code,
            ctrls_num,
            None,
            f"опросный лист, участок «{kp_name}» (ЦП)",
            "stated" if ctrl_val is not None else "assumed",
        )

        tot_ai += summ["ai"]
        tot_ao += summ["ao"]
        tot_di += summ["di"]
        tot_do += summ["do"]
        tot_fi += summ["fi"]
        tot_digital += summ["digital_total"]

        st: dict[str, dict] = {
            "di": pv(
                eff_code,
                summ["di"],
                None,
                f"опросный лист «{kp_name}» (DI с резервом +{eff_reserve:g}%)",
                section="Опросный лист",
            ),
            "do": pv(
                eff_code,
                summ["do"],
                None,
                f"опросный лист «{kp_name}» (DO с резервом +{eff_reserve:g}%)",
                section="Опросный лист",
            ),
            "ai": pv(
                eff_code,
                summ["ai"],
                None,
                f"опросный лист «{kp_name}» (AI с резервом +{eff_reserve:g}%)",
                section="Опросный лист",
            ),
            "ao": pv(
                eff_code,
                summ["ao"],
                None,
                f"опросный лист «{kp_name}» (AO с резервом +{eff_reserve:g}%)",
                section="Опросный лист",
            ),
        }
        if summ["fi"] > 0:
            st["fi"] = pv(
                eff_code,
                summ["fi"],
                None,
                f"опросный лист «{kp_name}» (FI с резервом +{eff_reserve:g}%)",
                section="Опросный лист",
            )
        if summ["di_namur_sensors"] > 0:
            st["namur"] = pv(
                eff_code,
                summ["di_namur_sensors"],
                None,
                f"опросный лист «{kp_name}» (датчиков NAMUR; правило {eff_namur_rule})",
                section="Опросный лист",
            )
        for dkey in (
            "ethernet",
            "profibus",
            "foundation_fieldbus",
            "modbus_rs232",
            "modbus_rs485",
        ):
            dval = summ["digital"][dkey]
            if dval > 0 or dkey == "ethernet":
                st[dkey] = pv(
                    eff_code,
                    dval,
                    None,
                    f"опросный лист «{kp_name}» ({dkey})",
                    status="stated" if dval > 0 else "ask_customer",
                    section="Опросный лист",
                )

        cabinets.append(
            {
                "id": f"{kp}-C1",
                "kp": kp,
                "kp_name": kp_name,
                "cabinet_no": 1,
                "controller_count": ctrls_pv,
                "rail_count": 0,
                "signal_totals": st,
                "source": prov(
                    eff_code,
                    f"опросный лист, участок «{kp_name}» (1 группа на участок; раскладка D21 разделит шкафы)",
                    section="Опросный лист",
                ),
                "status": "derived",
            }
        )
        auto_cabs.append(
            {
                "id": pv(eff_code, f"AUTO-{kp}", None, "опросный лист", "derived"),
                "name": pv(eff_code, f"ШК {kp_name}", None, "опросный лист", "stated"),
                "ctrls": ctrls_pv,
                "di": pv(eff_code, summ["di"] > 0, None, "опросный лист", "derived"),
                "do": pv(eff_code, summ["do"] > 0, None, "опросный лист", "derived"),
                "ai": pv(eff_code, summ["ai"] > 0, None, "опросный лист", "derived"),
                "ao": pv(eff_code, summ["ao"] > 0, None, "опросный лист", "derived"),
                "diN": pv(
                    eff_code, summ["di"], None, "опросный лист (с резервом)", "derived"
                ),
                "doN": pv(
                    eff_code, summ["do"], None, "опросный лист (с резервом)", "derived"
                ),
                "aiN": pv(
                    eff_code, summ["ai"], None, "опросный лист (с резервом)", "derived"
                ),
                "aoN": pv(
                    eff_code, summ["ao"], None, "опросный лист (с резервом)", "derived"
                ),
            }
        )

        d = summ["digital"]
        eth_unspecified = bool(grp.get("ethernet_unspecified")) or (
            d["ethernet"] == 0
            and (
                "Ethernet" in digital_protocols_checked
                or bool(grp.get("ethernet_note"))
            )
        )
        drow: dict = {
            "kp": kp,
            "name": kp_name,
            "ethernet": pv(
                eff_code,
                d["ethernet"],
                None,
                f"опросный лист «{kp_name}», Ethernet",
                status="stated" if d["ethernet"] > 0 else "ask_customer",
            ),
            "profibus": pv(
                eff_code,
                d["profibus"],
                None,
                f"опросный лист «{kp_name}», Profibus DP",
                "stated" if d["profibus"] > 0 else "assumed",
            ),
            "foundation_fieldbus": pv(
                eff_code,
                d["foundation_fieldbus"],
                None,
                f"опросный лист «{kp_name}», Foundation Fieldbus",
                "stated" if d["foundation_fieldbus"] > 0 else "assumed",
            ),
            "modbus_rs232": pv(
                eff_code,
                d["modbus_rs232"],
                None,
                f"опросный лист «{kp_name}», Modbus RS-232",
                "stated" if d["modbus_rs232"] > 0 else "assumed",
            ),
            "modbus_rs485": pv(
                eff_code,
                d["modbus_rs485"],
                None,
                f"опросный лист «{kp_name}», Modbus RS-485",
                "stated" if d["modbus_rs485"] > 0 else "assumed",
            ),
            "note": str(
                grp.get("ethernet_note")
                or grp.get("note")
                or raw_signals.get("ethernet_note")
                or raw_signals.get("note")
                or (
                    "Интерфейс Ethernet требуется (количество и протокол уточняются Заказчиком)"
                    if eth_unspecified
                    else (
                        "Ethernet: количество не задано в опросном листе"
                        if d["ethernet"] == 0
                        else ""
                    )
                )
            ),
        }
        digital_rows.append(drow)

        params: dict = {
            **DEFAULT_PARAMS,
            "D12": eff_d12,
            "B18": rail_len,
            "D18": rails_per_cab,
            "D19": rail_reserve,
            "D21": 0,
            "C54": eff_namur_barrier,
            "namur_di_per_sensor": summ["namur_di_per_sensor"],
            "namur_barriers_enabled": summ["namur_barriers_enabled"],
        }
        if ctrls_num > 0:
            fpo, srv, bpo = software_articles_for_tags(summ["tags_total"])
            params["C23"] = fpo
            params["C24"] = srv
            params["C25"] = bpo
        for r, art in ROW_ARTICLES.items():
            params.setdefault(f"C{r}", art)

        io_pairs[kp] = {
            "source_book": f"{eff_code}/{kp}",
            "saved_D21": 0,
            "name": kp_name,
            "namur_sensors": summ["di_namur_sensors"],
            "base_signals": {
                "ai": summ["ai_base"],
                "ao": summ["ao_base"],
                "di": summ["di_base"],
                "do": summ["do_base"],
                "fi": summ["fi_base"],
            },
            "digital": d,
            "params": params,
            "cols": cols,
        }

    g16 = tot_digital
    work_lines = [
        {
            "cell": cell,
            "name": name,
            "formula": formula,
            "status": "derived",
            "source": prov("Gen_TKP.xlsm", f"Сводная спецификация!{cell}"),
        }
        for cell, name, formula in (
            (
                "G21",
                "Разработка проекта в части ПТК АСУ ТП",
                "=(G12*90+G13*225+G14*33+G15*33+G16*22.5)*G18*85*0.45*0.75",
            ),
            (
                "G22",
                "Разработка ППО",
                "=(G12*90+G13*225+G14*33+G15*33+G16*22.5)*G18*85*0.55*0.75",
            ),
            ("G23", "Заказ и сборка оборудования", "=2*G10*28000"),
            ("G24", "Доставка оборудования", "=10*G10*28000*0.75"),
            ("G25", "Прочие работы (икономические статьи)", "=300000"),
        )
    ]

    project_config: dict = {
        "source": prov(eff_code, "инженерные параметры опросного листа / CLI"),
        "status": "derived",
        "reserve_percent": eff_reserve,
        "reserve_rounding": eff_reserve_mode,
        "controller_redundancy": eff_d12,
        "namur_rule": eff_namur_rule,
        "namur_barrier": eff_namur_barrier,
        "cabinet_lighting": _to_bool(cfg_in.get("cabinet_lighting"), True),
        "cabinet_ip": str(cfg_in.get("cabinet_ip") or "IP54"),
        "climate": str(cfg_in.get("climate") or ""),
        "automation_type": str(cfg_in.get("automation_type") or ""),
        "scada": _to_bool(cfg_in.get("scada"), False),
        "digital_protocols_checked": digital_protocols_checked,
    }
    if "scada" not in cfg_in:
        project_config.pop("scada")

    source_doc = {
        "id": eff_code,
        "filename": source_filename,
        "role": "опросный лист (структурированный ввод)"
        if source_pages is None
        else f"опросный лист PDF ({source_pages} с.)",
        "pages": source_pages,
        "sha256_or_note": source_sha256,
    }

    return {
        "format": "merged-asutp-project",
        "version": 1,
        "meta": meta,
        "sources": [source_doc],
        "catalog": {
            "articles": platform_catalog(),
            "join_issues": pv(
                "project/anonymised-project.json",
                "каталог платформы АРКС400; цены и заказ — за владельцем (D6)",
                None,
                "project/anonymised-project.json → catalog.articles",
                "derived",
            ),
            "only_service": [],
            "only_pricebook": [],
            "described_differently": [],
            "backtick_articles": [],
        },
        "project_config": project_config,
        "digital_interfaces": {
            "source": prov(
                eff_code,
                "опросный лист: цифровые интерфейсы (Ethernet / Fieldbus / Modbus)",
            ),
            "status": "derived",
            "protocols": digital_protocols_checked,
            "notes": digital_notes
            or "Интерфейсы Ethernet и цифровые шины приведены по данным опросного листа; точное количество и состав оборудования уточняются Заказчиком.",
            "rows": digital_rows,
        },
        "signal_classes": [],
        "signals_answer_key": {
            "path": "acceptance/data/signals_answer_key.csv",
            "rows": pv(
                eff_code,
                0,
                None,
                "поименный реестр не требуется для сводного опросного листа",
                "derived",
            ),
            "sha256": hashlib.sha256(b"").hexdigest(),
        },
        "cabinets": cabinets,
        "io_inputs": {
            "source": prov(eff_code, "опросный лист → матрица G:AJ листа «1»"),
            "status": "derived",
            "controller_pairs": io_pairs,
        },
        "placement": {
            "source": prov(
                eff_code, "раскладка не выполнена — node scripts/place-project.js"
            ),
            "status": "derived",
            "total_items": 0,
            "controller_pairs": {},
        },
        "links": [],
        "specification": {
            "source": prov(eff_code, "строки спецификации ждут tools/build_bom.py"),
            "status": "derived",
            "total_rows": 0,
            "total_quantity": 0,
            "rows": [],
        },
        "tkp": {
            "G10": pv(
                eff_code,
                0,
                None,
                "раскладка не выполнена — G10 заполнит scripts/place-project.js",
                "derived",
            ),
            "G12": pv(
                eff_code,
                tot_ai,
                None,
                "опросный лист, сумма AI по участкам (с резервом)",
                section="Опросный лист",
            ),
            "G13": pv(
                eff_code,
                tot_ao,
                None,
                "опросный лист, сумма AO по участкам (с резервом)",
                section="Опросный лист",
            ),
            "G14": pv(
                eff_code,
                tot_di,
                None,
                "опросный лист, сумма DI по участкам (с резервом, вкл. NAMUR 1+1)",
                section="Опросный лист",
            ),
            "G15": pv(
                eff_code,
                tot_do,
                None,
                "опросный лист, сумма DO по участкам (с резервом)",
                section="Опросный лист",
            ),
            "G16": pv(
                eff_code,
                g16,
                None,
                "опросный лист, цифровые интерфейсы (AF:AJ)",
                section="Опросный лист",
            ),
            "G18": pv(
                eff_code,
                1,
                None,
                "Сводная спецификация!G18 (коэффициент шаблона)",
                "stated",
            ),
            "work_lines": work_lines,
        },
        "scheme": {
            "format": "structural-scheme",
            "version": 2,
            "project": {
                "title": text_input(
                    eff_object or eff_code, "флаг --object / --code", "assumed"
                ),
                "fileName": pv(
                    eff_code, slug(eff_code), None, "флаг --code", "assumed"
                ),
            },
            "opItems": [],
            "racks": [],
            "netCabs": [],
            "autoCabs": auto_cabs,
        },
    }


def _run_full_pipeline(project_path: Path, project: dict) -> dict:
    """Выполнить полную цепочку: build_bom → place-project.js → build_bom (D45:D46) → Excel + Word."""
    from build_bom import apply as apply_bom

    # 1-й проход BOM (до раскладки).
    apply_bom(project)
    project_path.write_text(
        json.dumps(project, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    # Раскладка DIN-реек (node scripts/place-project.js).
    place_script = ROOT / "scripts" / "place-project.js"
    proc = subprocess.run(
        ["node", str(place_script), "--project", str(project_path)],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"place-project.js: {proc.stderr.strip() or proc.stdout.strip()}"
        )
    # 2-й проход BOM: уточняет D45:D46 (блоки питания вне реек) по фактическому D21.
    project = json.loads(project_path.read_text(encoding="utf-8"))
    apply_bom(project)
    project_path.write_text(
        json.dumps(project, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    return project


def validate(project: dict) -> None:
    schema = json.loads(SCHEMA.read_text(encoding="utf-8"))
    check_schema(project, schema, schema)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument(
        "--pdf",
        type=Path,
        default=None,
        help="ТЗ / опросный лист PDF (по умолчанию: finished, иначе новейшая папка Projects/<дата>)",
    )
    ap.add_argument(
        "--template-out",
        type=Path,
        default=None,
        help="записать пустой шаблон опросного листа (.json для --from-json или .csv для --from-csv) и выйти",
    )
    ap.add_argument(
        "--template-groups",
        type=int,
        default=4,
        help="число участков в шаблоне опросного листа (по умолчанию 4)",
    )
    ap.add_argument(
        "--from-json",
        type=Path,
        default=None,
        help="структурированный опросный лист в формате JSON (для любых опросных листов, в т.ч. сканов)",
    )
    ap.add_argument(
        "--from-csv",
        type=Path,
        default=None,
        help="структурированный опросный лист в формате CSV (UTF-8, разделитель , / ; / таб)",
    )
    ap.add_argument(
        "--format",
        choices=("auto", "tz", "questionnaire"),
        default="auto",
        help="режим разбора PDF: auto (А.2/4.11, иначе опросный лист), tz или questionnaire",
    )
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument(
        "--code", default="TZ-NEW-001", help="номер/код документа (meta.project_code)"
    )
    ap.add_argument("--customer", default="")
    ap.add_argument("--object", dest="object_name", default="")
    ap.add_argument("--revision", default="")
    ap.add_argument(
        "--date",
        default="",
        help="дата документа, YYYY-MM-DD (по умолчанию пусто — заполняет пользователь)",
    )
    ap.add_argument(
        "--proposal-number",
        dest="proposal_number",
        default="",
        help="номер КП (по умолчанию пусто — заполняется вручную)",
    )
    ap.add_argument(
        "--reserve",
        type=float,
        default=None,
        help="процент резерва сигналов сверху (по умолчанию 10 для опросного листа, 0 для legacy А.2)",
    )
    ap.add_argument(
        "--reserve-mode",
        choices=("ceil", "round", "none"),
        default="ceil",
        help="округление резерва сигналов (по умолчанию ceil: вверх, мин. +1 при N > 0)",
    )
    ap.add_argument(
        "--namur-rule",
        choices=("1bar_2di", "1bar_1di", "1di_0bar"),
        default="1bar_2di",
        help="правило NAMUR (по умолчанию 1bar_2di: 1 барьер + 2 DI сигнал/ошибка)",
    )
    ap.add_argument(
        "--namur-barrier",
        default="ЛПА-340-100",
        help="артикул барьера искробезопасности NAMUR (ЛПА-340-100 или ЛПА-142-101)",
    )
    ap.add_argument(
        "--controller-redundancy",
        choices=("Yes", "No"),
        default=None,
        help="резервирование контроллеров D12 (по умолчанию Yes — 2× P410)",
    )
    ap.add_argument(
        "--anon",
        action="store_true",
        help="применить ANON_MAP и пометить проект анонимным",
    )
    ap.add_argument(
        "--build-all",
        action="store_true",
        help="сразу выполнить полный цикл: BOM → раскладка DIN (D21) → уточнение БП → Excel + Word ТКП",
    )
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)

    # Шаблон опросного листа: печатаем пустую форму и выходим — так скан
    # размечается один раз, без ручного написания JSON/CSV.
    if args.template_out is not None:
        doc = questionnaire_template(
            args.template_groups,
            code="" if not args.code or args.code == "TZ-NEW-001" else args.code,
            reserve_percent=args.reserve if args.reserve is not None else 10.0,
            reserve_rounding=args.reserve_mode,
            namur_rule=args.namur_rule,
            namur_barrier=args.namur_barrier,
            controller_redundancy=(
                "No"
                if str(args.controller_redundancy or "Yes").lower() == "no"
                else "Yes"
            ),
        )
        write_questionnaire_template(args.template_out, doc)
        suffix = (
            "CSV (--from-csv)"
            if args.template_out.suffix.lower() == ".csv"
            else "JSON (--from-json)"
        )
        print(
            f"written {args.template_out}: {len(doc['groups'])} участков, "
            f"шаблон {suffix}; заполните количества сигналов и запустите "
            f"--{'from-csv' if args.template_out.suffix.lower() == '.csv' else 'from-json'} <файл>"
        )
        return 0

    project: dict
    source_label: str

    if args.from_json is not None and args.from_csv is not None:
        raise SystemExit("укажите только один источник: --from-json либо --from-csv")

    if args.from_json is not None:
        src = args.from_json.resolve()
        if not src.is_file():
            raise SystemExit(f"нет файла опросного листа JSON: {src}")
        spec = load_questionnaire_json(src)
        digest = hashlib.sha256(src.read_bytes()).hexdigest()
        source_label = src.name
        try:
            project = build_questionnaire_project(
                spec,
                source_id=args.code,
                source_filename=str(
                    src.relative_to(ROOT) if src.is_relative_to(ROOT) else src.name
                ),
                source_pages=None,
                source_sha256=f"sha256 {digest}",
                code=args.code,
                proposal_number=args.proposal_number,
                customer=args.customer,
                object_name=args.object_name,
                revision=args.revision,
                date=args.date,
                reserve_percent=args.reserve,
                reserve_rounding=args.reserve_mode,
                namur_rule=args.namur_rule,
                namur_barrier=args.namur_barrier,
                controller_redundancy=args.controller_redundancy,
                anonymised=args.anon,
                strict=args.check,
            )
            validate(project)
        except (ValueError, KeyError, AssertionError) as exc:
            raise SystemExit(
                f"не удалось разобрать JSON опросного листа {src.name}: {exc}"
            ) from exc
    elif args.from_csv is not None:
        src = args.from_csv.resolve()
        if not src.is_file():
            raise SystemExit(f"нет файла опросного листа CSV: {src}")
        spec = load_questionnaire_csv(src)
        digest = hashlib.sha256(src.read_bytes()).hexdigest()
        source_label = src.name
        try:
            project = build_questionnaire_project(
                spec,
                source_id=args.code,
                source_filename=str(
                    src.relative_to(ROOT) if src.is_relative_to(ROOT) else src.name
                ),
                source_pages=None,
                source_sha256=f"sha256 {digest}",
                code=args.code,
                proposal_number=args.proposal_number,
                customer=args.customer,
                object_name=args.object_name,
                revision=args.revision,
                date=args.date,
                reserve_percent=args.reserve,
                reserve_rounding=args.reserve_mode,
                namur_rule=args.namur_rule,
                namur_barrier=args.namur_barrier,
                controller_redundancy=args.controller_redundancy,
                anonymised=args.anon,
                strict=args.check,
            )
            validate(project)
        except (ValueError, KeyError, AssertionError) as exc:
            raise SystemExit(
                f"не удалось разобрать CSV опросного листа {src.name}: {exc}"
            ) from exc
    else:
        pdf = resolve_pdf(args.pdf)
        warn_if_ambiguous(pdf)
        if pdf is None or not pdf.is_file():
            shown = pdf if pdf is not None else PROJECTS_DIR
            if args.check:
                print(
                    "skip NEW-JOB: PDF ТЗ не найден "
                    f"({shown} — положите ТЗ в io-vba/Projects/<дата>/)",
                )
                return 0
            raise SystemExit(f"нет файла ТЗ: {shown}")
        source_label = pdf.name
        try:
            if args.format == "tz":
                project = build_project(
                    pdf,
                    args.code,
                    args.customer,
                    args.object_name,
                    args.revision,
                    args.date,
                    args.anon,
                )
            else:
                pages, page_count, digest = read_pages(pdf)
                use_tz = args.format == "tz" or (
                    args.format == "auto"
                    and any(CAPTIONS["a2"].search(text) for text in pages.values())
                )
                if use_tz:
                    project = build_project(
                        pdf,
                        args.code,
                        args.customer,
                        args.object_name,
                        args.revision,
                        args.date,
                        args.anon,
                    )
                else:
                    qspec = parse_questionnaire_pdf(pages, pdf.name)
                    project = build_questionnaire_project(
                        qspec,
                        source_id=args.code,
                        source_filename=str(
                            pdf.relative_to(ROOT)
                            if pdf.is_relative_to(ROOT)
                            else pdf.name
                        ),
                        source_pages=page_count,
                        source_sha256=f"sha256 {digest}",
                        code=args.code,
                        proposal_number=args.proposal_number,
                        customer=args.customer,
                        object_name=args.object_name,
                        revision=args.revision,
                        date=args.date,
                        reserve_percent=args.reserve,
                        reserve_rounding=args.reserve_mode,
                        namur_rule=args.namur_rule,
                        namur_barrier=args.namur_barrier,
                        controller_redundancy=args.controller_redundancy,
                        anonymised=args.anon,
                        strict=args.check,
                    )
            validate(project)
        except (ValueError, KeyError, AssertionError) as exc:
            raise SystemExit(
                f"не удалось разобрать ТЗ/опросный лист {pdf.name}: {exc}\n"
                "Поддерживаются: (1) ТЗ с «Таблица А.2» и «Таблица 4.11», "
                "(2) текстовый PDF опросного листа с таблицей сигналов участков, "
                "(3) структурированный ввод --from-json / --from-csv (для сканов без текстового слоя)."
            ) from exc

    pairs = len(project["cabinets"])
    g = project["tkp"]
    if args.check:
        assert pairs >= 1 and g["G14"]["value"] >= 0
        assert g["G10"]["value"] == 0  # раскладки ещё нет
        assert project["specification"]["rows"] == []
        io_pairs = project["io_inputs"]["controller_pairs"]
        assert len(io_pairs) == pairs, f"{len(io_pairs)} пар в io_inputs != {pairs}"
        rows = specification_rows(project)
        assert rows and sum(r["quantity"]["value"] for r in rows) > 0
        print(
            f"NEW-JOB PASS: {source_label}; {pairs} КП → {pairs} групп; "
            f"DI/DO/AI/AO {g['G14']['value']}/{g['G15']['value']}/"
            f"{g['G12']['value']}/{g['G13']['value']}; G16={g['G16']['value']}; "
            "схема проекта валидна; спецификация считается по io_inputs "
            "(tools/build_bom.py), раскладка — scripts/place-project.js"
        )
        return 0

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(
        json.dumps(project, ensure_ascii=False, indent=1) + "\n",
        encoding="utf-8",
    )
    try:
        shown = args.out.relative_to(ROOT)
    except ValueError:
        shown = args.out
    if args.build_all:
        project = _run_full_pipeline(args.out, project)
        from build_tkp_full import build as build_tkp_doc
        from export_spec_excel import build_workbook

        xlsx_out = args.out.with_suffix(".xlsx")
        docx_out = args.out.parent / "ТКП_полный.docx"
        wb, _issues, x_rows, x_qty, _no_vendor = build_workbook(args.out)
        wb.save(xlsx_out)
        placement = project["placement"]
        build_tkp_doc(docx_out, project, placement)
        validate(project)
        print(
            f"written {shown}: {pairs} групп → {len(project['cabinets'])} шкафов / "
            f"{placement['total_items']} позиций; спецификация {x_rows} строк / {x_qty:g} шт.; "
            f"Excel: {xlsx_out.name}; Word: {docx_out.name}"
        )
        return 0
    print(
        f"written {shown}: {pairs} групп → {pairs} начальных шкафов; "
        f"G12:G16 = {g['G12']['value']}/{g['G13']['value']}/"
        f"{g['G14']['value']}/{g['G15']['value']}/{g['G16']['value']}; "
        "следующий шаг: tools/build_bom.py → node scripts/place-project.js"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
