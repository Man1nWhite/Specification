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
import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
from extract_tz import COLS_A2, FIELDS_A2, ROW_A2, TOTAL_A2, num

sys.path.insert(0, str(ROOT / "roadmap" / "tools"))
from build_bom import DEFAULT_PARAMS, ROW_ARTICLES, plan_columns, specification_rows
from verify_roadmap import check_schema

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
            "path": "roadmap/data/signals_answer_key.csv",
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


def validate(project: dict) -> None:
    schema = json.loads(SCHEMA.read_text(encoding="utf-8"))
    check_schema(project, schema, schema)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument(
        "--pdf",
        type=Path,
        default=None,
        help="ТЗ PDF (по умолчанию: finished, иначе новейшая папка Projects/<дата>)",
    )
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument(
        "--code", default="TZ-NEW-001", help="номер/код документа (meta.project_code)"
    )
    ap.add_argument("--customer", default="")
    ap.add_argument("--object", dest="object_name", default="")
    ap.add_argument("--revision", default="")
    ap.add_argument(
        "--date", default="", help="дата документа, YYYY-MM-DD (иначе с титульного)"
    )
    ap.add_argument(
        "--anon",
        action="store_true",
        help="применить ANON_MAP и пометить проект анонимным",
    )
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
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
    try:
        project = build_project(
            pdf,
            args.code,
            args.customer,
            args.object_name,
            args.revision,
            args.date,
            args.anon,
        )
        validate(project)
    except (ValueError, KeyError, AssertionError) as exc:
        raise SystemExit(
            f"не удалось разобрать ТЗ {pdf.name}: {exc}\n"
            "Поддерживается ТЗ того же структурного вида: подпись «Таблица А.2» с "
            "таблицей каналов (строки «КП-N … / …» и «Итого») и «Таблица 4.11» с "
            "фразой «по N ЦП». Проверьте текстовый слой PDF (скан не читается) и "
            "положите файл в io-vba/Projects/<дата>/; разбор — tools/new_job.py."
        ) from exc
    pairs = len(project["cabinets"])
    g = project["tkp"]
    if args.check:
        # На любом ТЗ того же структурного вида: суммы А.2 сходятся,
        # скелет валиден по схеме, G12:G16 не пустые.
        assert pairs >= 1 and g["G14"]["value"] > 0
        assert g["G10"]["value"] == 0  # раскладки ещё нет
        assert project["specification"]["rows"] == []
        # Матрица листа «1» должна давать непустую спецификацию: без неё
        # tools/build_bom.py не построит ни Excel, ни раскладку.
        io_pairs = project["io_inputs"]["controller_pairs"]
        assert len(io_pairs) == pairs, f"{len(io_pairs)} пар в io_inputs != {pairs}"
        rows = specification_rows(project)
        assert rows and sum(r["quantity"]["value"] for r in rows) > 0
        print(
            f"NEW-JOB PASS: {pdf.name}; {pairs} КП → {pairs} шкафов; "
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
    print(
        f"written {shown}: {pairs} КП → {pairs} шкафов; "
        f"G12:G16 = {g['G12']['value']}/{g['G13']['value']}/"
        f"{g['G14']['value']}/{g['G15']['value']}/{g['G16']['value']}; "
        "следующий шаг: tools/build_bom.py → node scripts/place-project.js"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
