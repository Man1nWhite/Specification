#!/usr/bin/env python3
"""T12: полная сборка Word ТКП из файла проекта (Приложение 3 + шкафы + IO + работы).

База — tkp/generate_tkp.py -p (закладки Num/Customer/Object/Subject/HeaderNum +
Приложение 3). Сверху из того же файла проекта добавляются: «Структура шкафов
и раскладка», плоские таблицы реек/позиций/классов сигналов, «Входы и строки
работ ТКП» (G10, G12:G16, G21..G25), а также по разделам на каждый шкаф —
таблица IO (итоги DI/DO/AI/AO шкафа + классы сигналов его КП с
количеством/направлением/статусом) и раскладка модулей этого шкафа.
Раскладка читается из раздела placement самого проекта (--project, по
умолчанию project/anonymised-project.json); для finished job он равен
project/placement.json. У нового проекта (tools/new_job.py) раскладка и
классы ещё пусты — разделы шкафов честно показывают итоги каналов и пометку
«раскладка не выполнена».

Команда:
    python3 tools/build_tkp_full.py [--project project/X.json] [--out …]
    python3 tools/build_tkp_full.py --check
"""

from __future__ import annotations

import argparse
import collections
import json
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TKP = ROOT / "tkp"
sys.path.insert(0, str(TKP))

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt
from generate_tkp import (
    find_default_template,
    format_number,
    generate_tkp,
    open_word_template,
    populate_spec_table,
    read_project,
    set_bookmark_text,
)
from work_lines import compute_work_lines, read_work_inputs

PROJECT = ROOT / "project" / "anonymised-project.json"
PLACEMENT = ROOT / "project" / "placement.json"
DEFAULT_OUT = ROOT / "project" / "ТКП_полный.docx"

IO_HEADERS = ["Сигнал / класс", "Направление", "Количество", "Статус", "Источник"]
PLACE_HEADERS = [
    "Рейка",
    "Сторона",
    "Позиция мм",
    "Ширина мм",
    "Артикул",
    "Строка",
    "Каналы",
    "idx",
]
CHANNELS = (("di", "DI"), ("do", "DO"), ("ai", "AI"), ("ao", "AO"))


def _pv(v):
    return v["value"] if isinstance(v, dict) and "value" in v else v


def _add_table(doc, title: str, headers: list[str], rows: list[list[str]]):
    doc.add_paragraph(title)
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for cell, text in zip(table.rows[0].cells, headers):
        cell.text = str(text)
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9)
    for row in rows:
        cells = table.add_row().cells
        for cell, text in zip(cells, row):
            cell.text = str(text)
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    return table


def empty_spec_base(data) -> object:
    """База ТКП для проекта без спецификации (новый объект, этап 1).

    generate_tkp отказывается собирать документ без позиций; здесь тот же
    шаблон и закладки, но Приложение 3 — пустая шапка: строки появятся
    после книг IO, а разделы шкафов ниже уже показывают каналы из ТЗ.
    """
    doc = open_word_template(find_default_template())
    number = format_number(data.metadata.number)
    set_bookmark_text(doc.element, "Num", number)
    set_bookmark_text(doc.element, "Customer", data.metadata.customer)
    set_bookmark_text(doc.element, "Object", data.metadata.object_name)
    if data.metadata.subject:
        set_bookmark_text(doc.element, "Subject", data.metadata.subject)
    headers = [
        rel.target_part.element
        for rel in doc.part.rels.values()
        if rel.reltype == RT.HEADER and not rel.is_external
    ]
    for header in headers:
        set_bookmark_text(header, "HeaderNum", number)
    populate_spec_table(doc, [])
    return doc


def build(out: Path, project: dict, placement: dict) -> dict:
    values = read_work_inputs(project)
    lines = compute_work_lines(values)
    with tempfile.TemporaryDirectory() as tmp:
        data = read_project(project)
        if data.total_items:
            base = Path(tmp) / "base.docx"
            generate_tkp(project_source=project, output_path=base)
            doc = open_word_template(base)
        else:
            doc = empty_spec_base(data)
        cab_rows = []
        for c in project["cabinets"]:
            st = c["signal_totals"]
            cab_rows.append(
                [
                    str(_pv(c["id"])),
                    str(_pv(c["kp"])),
                    str(_pv(c["cabinet_no"])),
                    str(_pv(c["controller_count"])),
                    str(_pv(c["rail_count"])),
                    str(_pv(st["di"])),
                    str(_pv(st["do"])),
                    str(_pv(st["ai"])),
                    str(_pv(st["ao"])),
                ]
            )
        rails = sum(len(g["rails"]) for g in placement["controller_pairs"].values())
        items = sum(g["total_items"] for g in placement["controller_pairs"].values())
        # Число контроллерных пар — из проекта, а не из finished job: на новом
        # объекте пар столько, сколько шкафов в ТЗ.
        pair_count = len({str(_pv(c["kp"])) for c in project["cabinets"]})
        cab_rows.append(
            [
                "Итого",
                f"{pair_count} пар",
                str(len(project["cabinets"])),
                str(sum(int(r[3]) for r in cab_rows)),
                str(rails),
                str(int(values["G14"])),
                str(int(values["G15"])),
                str(int(values["G12"])),
                str(int(values["G13"])),
            ]
        )
        _add_table(
            doc,
            "Структура шкафов и раскладка",
            ["Шкаф", "КП", "№", "Контроллеры", "Рейки", "DI", "DO", "AI", "AO"],
            cab_rows,
        )
        # Разделы по шкафам: IO (итоги каналов + классы сигналов КП шкафа)
        # и раскладка модулей именно этого шкафа.
        classes_by_kp: dict[str, list] = collections.defaultdict(list)
        for c in project["signal_classes"]:
            classes_by_kp[str(_pv(c["kp"]))].append(c)
        items_by_cabinet: dict[tuple[str, object], list] = collections.defaultdict(list)
        for kp, g in placement["controller_pairs"].items():
            for it in g["items"]:
                items_by_cabinet[(kp, it["cabinet"])].append(it)
        for c in project["cabinets"]:
            cab_id = str(_pv(c["id"]))
            kp = str(_pv(c["kp"]))
            cab_no = _pv(c["cabinet_no"])
            io_rows = []
            for key, label in CHANNELS:
                w = c["signal_totals"][key]
                io_rows.append(
                    [
                        f"{label} (итого по шкафу)",
                        "—",
                        str(_pv(w)),
                        str(w.get("status", "")) if isinstance(w, dict) else "",
                        str(w["source"]["locator"])
                        if isinstance(w, dict) and "source" in w
                        else "",
                    ]
                )
            for sc in classes_by_kp.get(kp, []):
                io_rows.append(
                    [
                        f"{sc['id']}: {sc['description']['value']}",
                        str(sc["direction"]),
                        str(sc["count"]["value"]),
                        str(sc["count"]["status"]),
                        str(sc["description"]["source"]["locator"]),
                    ]
                )
            _add_table(
                doc,
                f"IO шкафа {cab_id} ({kp}, №{cab_no}): итоги и классы сигналов",
                IO_HEADERS,
                io_rows,
            )
            cab_items = items_by_cabinet.get((kp, cab_no), [])
            if cab_items:
                _add_table(
                    doc,
                    f"Раскладка модулей шкафа {cab_id}",
                    PLACE_HEADERS,
                    [
                        [
                            str(it["rail"]),
                            f"{it['side']}/{it['side_index']}",
                            f"{it['position_mm']:g}",
                            f"{it['width_mm']:g}",
                            str(it["item"]),
                            str(it["source_row"]),
                            str(it["channels"]),
                            str(it["idx"]),
                        ]
                        for it in cab_items
                    ],
                )
            else:
                doc.add_paragraph(
                    f"Раскладка модулей шкафа {cab_id}: не выполнена — "
                    "появятся после загрузки книг IO и раскладки."
                )
        counts = collections.Counter(
            (kp, it["cabinet"], it["rail"])
            for kp, g in placement["controller_pairs"].items()
            for it in g["items"]
        )
        rail_rows = []
        used_mm = 0.0
        for kp, g in placement["controller_pairs"].items():
            for r in g["rails"]:
                cnt = counts[(kp, r["cabinet"], r["rail"])]
                used_mm += r["used_mm"]
                rail_rows.append(
                    [
                        f"{kp}/{r['cabinet']}",
                        str(r["rail"]),
                        str(r["kind"]),
                        f"{r['side']}/{r['side_index']}",
                        f"{r['used_mm']:g}",
                        f"{r['capacity_mm']:g}",
                        str(cnt),
                    ]
                )
        assert sum(int(r[6]) for r in rail_rows) == items
        _add_table(
            doc,
            f"Раскладка по рейкам ({len(rail_rows)} реек)",
            ["Шкаф", "Рейка", "Тип", "Сторона", "Занято мм", "Ёмкость мм", "Позиций"],
            rail_rows,
        )
        pos_rows = []
        for kp, g in placement["controller_pairs"].items():
            for it in g["items"]:
                pos_rows.append(
                    [
                        f"{kp}/{it['cabinet']}",
                        str(it["rail"]),
                        f"{it['side']}/{it['side_index']}",
                        f"{it['position_mm']:g}",
                        f"{it['width_mm']:g}",
                        str(it["item"]),
                        str(it["source_row"]),
                        str(it["channels"]),
                        str(it["idx"]),
                    ]
                )
        assert len(pos_rows) == items
        _add_table(
            doc,
            f"Позиции модулей ({len(pos_rows)})",
            [
                "Шкаф",
                "Рейка",
                "Сторона",
                "Позиция мм",
                "Ширина мм",
                "Артикул",
                "Строка",
                "Каналы",
                "idx",
            ],
            pos_rows,
        )
        class_rows = []
        for c in project["signal_classes"]:
            desc = c["description"]
            cnt = c["count"]
            class_rows.append(
                [
                    str(c["id"]),
                    str(c["kp"]),
                    str(c["direction"]),
                    str(c["gost_section"]),
                    "да" if c["reserve"] else "нет",
                    str(cnt["value"]),
                    str(cnt["status"]),
                    str(desc["value"]),
                    str(desc["source"]["locator"]),
                ]
            )
        assert sum(int(r[5]) for r in class_rows) == sum(
            _pv(c["count"]) for c in project["signal_classes"]
        )
        _add_table(
            doc,
            f"Структура сигналов ({len(class_rows)} классов)",
            [
                "Класс",
                "КП",
                "Направление",
                "ГОСТ",
                "Резерв",
                "Кол-во",
                "Статус",
                "Описание",
                "Источник",
            ],
            class_rows,
        )
        work_rows = [
            ["G10", "Количество шкафов", f"{values['G10']:g}"],
            ["G12", "AI", f"{values['G12']:g}"],
            ["G13", "AO", f"{values['G13']:g}"],
            ["G14", "DI", f"{values['G14']:g}"],
            ["G15", "DO", f"{values['G15']:g}"],
            [
                "G16",
                "Цифровые сигналы (ЧРП/УПП + прочие цифровые + вибро по Ethernet)",
                f"{values['G16']:g}",
            ],
            ["G18", "Коэффициент", f"{values['G18']:g}"],
        ]
        for w in project["tkp"]["work_lines"]:
            work_rows.append([w["cell"], w["name"], f"{lines[w['cell']]:.2f}"])
        work_rows.append(["ИТОГО", "Пять строк работ", f"{lines['total']:.2f}"])
        _add_table(
            doc,
            "Входы и строки работ ТКП",
            ["Ячейка", "Наименование", "Значение"],
            work_rows,
        )
        out.parent.mkdir(parents=True, exist_ok=True)
        doc.save(out)
    return {
        "values": values,
        "lines": lines,
        "cabinets": len(project["cabinets"]),
        "rails": rails,
        "items": items,
        "used_mm": used_mm,
    }


def check(out: Path, project: dict, placement: dict, info: dict) -> None:
    doc = open_word_template(out)
    with zipfile.ZipFile(out) as z:
        doc_parts = [
            n
            for n in z.namelist()
            if n.startswith("word/")
            and n.endswith(".xml")
            and "theme/" not in n
            and "fontTable" not in n
        ]
        xml = "\n".join(z.read(n).decode("utf-8") for n in doc_parts)
    finished = (
        project["specification"]["total_rows"] == 206
        and len(project["cabinets"]) == 25
        and info["items"] == 1539
    )
    for key in ("project_code", "customer", "object"):
        assert project["meta"][key]["value"] in xml, key
    assert "tag_pattern" not in xml
    assert [hex(ord(c)) for c in xml if 0x3400 <= ord(c) <= 0x9FFF] == []
    tables = [
        [[c.text.strip() for c in row.cells] for row in t.rows] for t in doc.tables
    ]
    spec = next(t for t in tables if t[0][2:5] == ["Артикул", "Ед. изм.", "Кол-во"])
    spec_items = [r for r in spec[2:] if r[2].strip()]
    assert len(spec_items) == project["specification"]["total_rows"], (
        f"Приложение 3: {len(spec_items)} строк"
    )
    cabs = next(t for t in tables if t[0][:3] == ["Шкаф", "КП", "№"])
    assert len(cabs) - 2 == info["cabinets"] == len(project["cabinets"])
    assert (
        cabs[-1][1] == f"{len({str(_pv(c['kp'])) for c in project['cabinets']})} пар"
    ), cabs[-1][1]
    assert cabs[-1][4] == str(info["rails"])  # рейки посчитаны из placement
    assert sum(int(r[4]) for r in cabs[1:-1]) == info["rails"]
    rails_tbl = next(
        t
        for t in tables
        if t[0]
        == ["Шкаф", "Рейка", "Тип", "Сторона", "Занято мм", "Ёмкость мм", "Позиций"]
    )
    assert len(rails_tbl) - 1 == info["rails"]
    assert sum(int(r[6]) for r in rails_tbl[1:]) == info["items"]
    assert sum(float(r[4]) for r in rails_tbl[1:]) == info["used_mm"]
    pos = next(
        t
        for t in tables
        if t[0]
        == [
            "Шкаф",
            "Рейка",
            "Сторона",
            "Позиция мм",
            "Ширина мм",
            "Артикул",
            "Строка",
            "Каналы",
            "idx",
        ]
    )
    assert len(pos) - 1 == info["items"]
    relay_channels = sum(
        it["channels"]
        for g in placement["controller_pairs"].values()
        for it in g["items"]
    )
    assert sum(int(r[7]) for r in pos[1:]) == relay_channels
    cls = next(
        t
        for t in tables
        if t[0]
        == [
            "Класс",
            "КП",
            "Направление",
            "ГОСТ",
            "Резерв",
            "Кол-во",
            "Статус",
            "Описание",
            "Источник",
        ]
    )
    assert len(cls) - 1 == len(project["signal_classes"])
    assert sum(int(r[5]) for r in cls[1:]) == sum(
        _pv(c["count"]) for c in project["signal_classes"]
    )
    assert all(r[8].strip() for r in cls[1:])
    works = next(t for t in tables if t[0] == ["Ячейка", "Наименование", "Значение"])
    assert len(works) - 1 == 7 + len(project["tkp"]["work_lines"]) + 1
    assert works[-1][:2] == ["ИТОГО", "Пять строк работ"]
    assert works[-1][2] == f"{info['lines']['total']:.2f}"
    g16 = next(r for r in works if r[0] == "G16")
    assert float(g16[2]) == info["values"]["G16"]
    # Разделы по шкафам: IO-таблица на каждый шкаф, раскладка в сумме = items.
    io_tables = [t for t in tables if t[0] == IO_HEADERS]
    assert len(io_tables) == len(project["cabinets"])
    for cab, table in zip(project["cabinets"], io_tables):
        for i, (key, _label) in enumerate(CHANNELS):
            assert int(table[1 + i][2]) == _pv(cab["signal_totals"][key]), cab["id"]
        kp_classes = [c for c in project["signal_classes"] if c["kp"] == cab["kp"]]
        assert len(table) - 1 - 4 == len(kp_classes), cab["id"]
    place_tables = [t for t in tables if t[0] == PLACE_HEADERS]
    assert sum(len(t) - 1 for t in place_tables) == info["items"]
    if finished:
        # Якоря finished job (регрессия к каноническим числам проекта).
        assert "ask_customer" not in xml
        assert len(spec_items) == 206
        assert len(project["cabinets"]) == 25 and info["items"] == 1539
        assert info["used_mm"] == 189209.0
        assert len(rails_tbl) - 1 == 200 and len(pos) - 1 == 1539
        assert sum(int(r[7]) for r in pos[1:]) == 5248
        assert pos[1][5] == "PS.4/24" and pos[1][3] == "1125"
        assert len(cls) - 1 == 115
        assert sum(int(r[5]) for r in cls[1:]) == 9819
        assert len(works) - 1 == 13
        assert works[-1] == ["ИТОГО", "Пять строк работ", "41086977.50"]
        assert g16[2] == "920"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--project", type=Path, default=PROJECT)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    project = json.loads(args.project.read_text(encoding="utf-8"))
    # Раскладка живёт в самом проекте; отдельный placement.json — только
    # запасной вариант для проектов без раздела placement.
    placement = project.get("placement")
    if not placement:
        placement = json.loads(PLACEMENT.read_text(encoding="utf-8"))
    spec_rows = project["specification"]["total_rows"]
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "tkp-full.docx"
            info = build(path, project, placement)
            check(path, project, placement, info)
        print(
            f"TKP-FULL PASS: docx; {spec_rows} spec rows; "
            f"{info['cabinets']} cabinets / {info['rails']} rails / "
            f"{info['items']} items; "
            f"{len(project['signal_classes'])} signal classes; "
            f"total {info['lines']['total']:.2f}"
        )
        return 0
    info = build(args.out, project, placement)
    print(
        f"written {args.out}: {spec_rows} spec rows; {info['cabinets']} cabinets / "
        f"{info['rails']} rails / {info['items']} items; total {info['lines']['total']:.2f}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
