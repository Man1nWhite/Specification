#!/usr/bin/env python3
"""T12: полная сборка Word ТКП из файла проекта (Приложение 3 + структура шкафов + работы).

База — tkp/generate_tkp.py -p (закладки Num/Customer/Object/Subject/HeaderNum +
Приложение 3 на 206 строк). Сверху добавляются две таблицы из того же файла
проекта: «Структура шкафов и раскладка» (25 шкафов / 200 реек / 1 539 позиций)
и «Входы и строки работ ТКП» (G10=25, G12:G16=2257/759/3205/1064/920,
G21..G25, итого 41 086 977,50).

Команда:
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

from docx.shared import Pt
from generate_tkp import generate_tkp, open_word_template
from work_lines import compute_work_lines, read_work_inputs

PROJECT = ROOT / "project" / "anonymised-project.json"
PLACEMENT = ROOT / "project" / "placement.json"
DEFAULT_OUT = ROOT / "project" / "ТКП_полный.docx"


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


def build(out: Path, project: dict, placement: dict) -> dict:
    values = read_work_inputs(project)
    lines = compute_work_lines(values)
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.docx"
        generate_tkp(project_source=project, output_path=base)
        doc = open_word_template(base)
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
        cab_rows.append(
            [
                "Итого",
                "11 пар",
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
        assert len(rail_rows) == 200 and sum(int(r[6]) for r in rail_rows) == items
        _add_table(
            doc,
            "Раскладка по рейкам (200 реек)",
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
        assert len(pos_rows) == 1539
        _add_table(
            doc,
            "Позиции модулей (1539)",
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
        assert len(class_rows) == 115
        assert sum(int(r[5]) for r in class_rows) == 9819
        _add_table(
            doc,
            "Структура сигналов (115 классов)",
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
                "Цифровые сигналы (322 AF:AJ + 598 Ethernet, D4/D5)",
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
    for key in ("project_code", "customer", "object"):
        assert project["meta"][key]["value"] in xml, key
    assert "tag_pattern" not in xml and "ask_customer" not in xml
    assert [hex(ord(c)) for c in xml if 0x3400 <= ord(c) <= 0x9FFF] == []
    tables = [
        [[c.text.strip() for c in row.cells] for row in t.rows] for t in doc.tables
    ]
    spec = next(t for t in tables if t[0][2:5] == ["Артикул", "Ед. изм.", "Кол-во"])
    spec_items = [r for r in spec[2:] if r[2].strip()]
    assert len(spec_items) == 206, f"Приложение 3: {len(spec_items)} строк"
    cabs = next(t for t in tables if t[0][:3] == ["Шкаф", "КП", "№"])
    assert len(cabs) - 2 == info["cabinets"] == 25
    assert (
        cabs[-1][4] == "200" and "1539" not in cabs[-1]
    )  # рейки посчитаны из placement
    assert sum(int(r[4]) for r in cabs[1:-1]) == 200
    rails_tbl = next(
        t
        for t in tables
        if t[0]
        == ["Шкаф", "Рейка", "Тип", "Сторона", "Занято мм", "Ёмкость мм", "Позиций"]
    )
    assert len(rails_tbl) - 1 == 200
    assert sum(int(r[6]) for r in rails_tbl[1:]) == 1539
    assert sum(float(r[4]) for r in rails_tbl[1:]) == info["used_mm"] == 189209.0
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
    assert len(pos) - 1 == 1539
    assert sum(int(r[7]) for r in pos[1:]) == 5248
    assert pos[1][5] == "PS.4/24" and pos[1][3] == "1125"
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
    assert len(cls) - 1 == 115
    assert sum(int(r[5]) for r in cls[1:]) == 9819
    assert all(r[8].strip() for r in cls[1:])
    works = next(t for t in tables if t[0] == ["Ячейка", "Наименование", "Значение"])
    assert len(works) - 1 == 13
    assert works[-1] == ["ИТОГО", "Пять строк работ", "41086977.50"]
    g16 = next(r for r in works if r[0] == "G16")
    assert g16[2] == "920"
    assert info["items"] == 1539


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    placement = json.loads(PLACEMENT.read_text(encoding="utf-8"))
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "tkp-full.docx"
            info = build(path, project, placement)
            check(path, project, placement, info)
        print(
            "TKP-FULL PASS: docx; Num=TZ-ANON-001; 206 spec rows; "
            "25 cabinets / 200 rails / 1539 items / 189209 mm used; "
            "115 signal classes / 9819 rows; 5248 relay channels; "
            "G16=920; total 41086977.50"
        )
        return 0
    info = build(args.out, project, placement)
    print(
        f"written {args.out}: 206 spec rows; {info['cabinets']} cabinets / "
        f"{info['rails']} rails / {info['items']} items; total {info['lines']['total']:.2f}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
