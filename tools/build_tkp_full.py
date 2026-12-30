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

try:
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
except ModuleNotFoundError:  # отсутствует в системном python3 без .venv
    RT = None
    Pt = None
    find_default_template = None
    format_number = None
    generate_tkp = None
    open_word_template = None
    populate_spec_table = None
    read_project = None
    set_bookmark_text = None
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
EXTRA_CHANNELS = (
    ("fi", "FI"),
    ("namur", "NAMUR (датчиков)"),
    ("ethernet", "Ethernet"),
    ("profibus", "Profibus DP"),
    ("foundation_fieldbus", "Foundation Fieldbus"),
    ("modbus_rs232", "Modbus RS-232"),
    ("modbus_rs485", "Modbus RS-485"),
)
DIGITAL_TABLE_HEADERS = [
    "КП / участок",
    "Наименование",
    "Ethernet",
    "Profibus DP",
    "Foundation Fieldbus",
    "Modbus RS-232",
    "Modbus RS-485",
    "Примечание",
]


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
    if number:
        set_bookmark_text(doc.element, "Num", number)
    if data.metadata.customer:
        set_bookmark_text(doc.element, "Customer", data.metadata.customer)
    if data.metadata.object_name:
        set_bookmark_text(doc.element, "Object", data.metadata.object_name)
    if data.metadata.subject:
        set_bookmark_text(doc.element, "Subject", data.metadata.subject)
    headers = [
        rel.target_part.element
        for rel in doc.part.rels.values()
        if rel.reltype == RT.HEADER and not rel.is_external
    ]
    if number:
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

        has_extra_cab_cols = bool(
            project.get("digital_interfaces")
            or project.get("project_config")
            or any(
                any(k in (c.get("signal_totals") or {}) for k in ("fi", "ethernet"))
                for c in project["cabinets"]
            )
        )
        cab_headers = [
            "Шкаф",
            "КП",
            "№",
            "Контроллеры",
            "Рейки",
            "DI",
            "DO",
            "AI",
            "AO",
        ]
        if has_extra_cab_cols:
            cab_headers.extend(["FI", "Ethernet"])
        cab_rows = []
        tot_fi = 0
        tot_eth = 0
        for c in project["cabinets"]:
            st = c["signal_totals"]
            row = [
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
            if has_extra_cab_cols:
                fi_v = int(_pv(st.get("fi", 0)) or 0)
                eth_v = int(_pv(st.get("ethernet", 0)) or 0)
                tot_fi += fi_v
                tot_eth += eth_v
                row.extend([str(fi_v), str(eth_v)])
            cab_rows.append(row)
        rails = sum(len(g["rails"]) for g in placement["controller_pairs"].values())
        items = sum(g["total_items"] for g in placement["controller_pairs"].values())
        # Число контроллерных пар — из проекта, а не из finished job: на новом
        # объекте пар столько, сколько участков/шкафов в проекте.
        pair_count = len({str(_pv(c["kp"])) for c in project["cabinets"]})
        total_cab_row = [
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
        if has_extra_cab_cols:
            total_cab_row.extend([str(tot_fi), str(tot_eth)])
        cab_rows.append(total_cab_row)
        _add_table(doc, "Структура шкафов и раскладка", cab_headers, cab_rows)

        # Параметры проектирования и опросного листа (для новых объектов из опросного листа).
        pcfg = project.get("project_config")
        if isinstance(pcfg, dict):
            cfg_rows = [
                [
                    "Резерв сигналов",
                    f"+{pcfg.get('reserve_percent', 10):g} % (округление: {pcfg.get('reserve_rounding', 'ceil')}, мин. +1 при N > 0)",
                ],
                [
                    "Резервирование контроллеров (D12)",
                    "Да (2× P410 на пару)"
                    if pcfg.get("controller_redundancy") == "Yes"
                    else "Нет (1× P410)",
                ],
                [
                    "Правило NAMUR (Exi)",
                    f"{pcfg.get('namur_rule', '1bar_2di')} (1 датчик = 2 DI сигнал/ошибка + 1 барьер)"
                    if pcfg.get("namur_rule") == "1bar_2di"
                    else str(pcfg.get("namur_rule")),
                ],
                ["Барьер NAMUR", str(pcfg.get("namur_barrier") or "ЛПА-340-100")],
                [
                    "Исполнение шкафа",
                    f"{pcfg.get('cabinet_ip') or 'IP54'}; освещение шкафа: {'да' if pcfg.get('cabinet_lighting') else 'нет'}",
                ],
                ["Условия эксплуатации", str(pcfg.get("climate") or "по ТЗ")],
            ]
            if pcfg.get("automation_type"):
                cfg_rows.append(["Вид автоматизации", str(pcfg["automation_type"])])
            if "scada" in pcfg:
                cfg_rows.append(["Наличие SCADA", "да" if pcfg["scada"] else "нет"])
            cfg_rows.append(
                [
                    "Цены и реквизиты КП",
                    "Номер КП, дата и цены оборудования заполняются вручную",
                ]
            )
            _add_table(
                doc,
                "Параметры проектирования и опросного листа",
                ["Параметр", "Значение"],
                cfg_rows,
            )

        # Цифровые интерфейсы (Ethernet, Profibus DP, FF, Modbus RS-232/RS-485) — явная таблица.
        dig = project.get("digital_interfaces")
        if isinstance(dig, dict):
            dig_rows = []
            for dr in dig.get("rows") or []:
                kp = str(_pv(dr.get("kp", "")))
                nm = str(dr.get("name") or kp)
                dig_rows.append(
                    [
                        kp,
                        nm,
                        str(
                            _pv(dr.get("ethernet", 0))
                            if _pv(dr.get("ethernet")) is not None
                            else "—"
                        ),
                        str(
                            _pv(dr.get("profibus", 0))
                            if _pv(dr.get("profibus")) is not None
                            else "—"
                        ),
                        str(
                            _pv(dr.get("foundation_fieldbus", 0))
                            if _pv(dr.get("foundation_fieldbus")) is not None
                            else "—"
                        ),
                        str(
                            _pv(dr.get("modbus_rs232", 0))
                            if _pv(dr.get("modbus_rs232")) is not None
                            else "—"
                        ),
                        str(
                            _pv(dr.get("modbus_rs485", 0))
                            if _pv(dr.get("modbus_rs485")) is not None
                            else "—"
                        ),
                        str(dr.get("note") or ""),
                    ]
                )
            if dig_rows:
                _add_table(
                    doc,
                    "Цифровые интерфейсы (Ethernet и полевые шины)",
                    DIGITAL_TABLE_HEADERS,
                    dig_rows,
                )
                if dig.get("notes"):
                    doc.add_paragraph(
                        f"Примечание по цифровым интерфейсам: {dig['notes']}"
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
            for key, label in EXTRA_CHANNELS:
                if key in c["signal_totals"]:
                    w = c["signal_totals"][key]
                    io_rows.append(
                        [
                            f"{label} (итого по шкафу)",
                            "цифр."
                            if key
                            in (
                                "ethernet",
                                "profibus",
                                "foundation_fieldbus",
                                "modbus_rs232",
                                "modbus_rs485",
                            )
                            else "—",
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
        if class_rows:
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
        elif (project.get("io_inputs") or {}).get("controller_pairs"):
            # Новый объект из опросного листа: классы ГОСТ не размечены, показываем
            # сводную разбивку сигналов по участкам (вместо пустой таблицы «0 классов»).
            io_sum_rows = []
            for cab in project["cabinets"]:
                kp = str(_pv(cab["kp"]))
                if int(_pv(cab.get("cabinet_no", 1))) != 1:
                    continue
                st = cab["signal_totals"]
                iop = project["io_inputs"]["controller_pairs"].get(kp) or {}
                kp_label = str(cab.get("kp_name") or iop.get("name") or kp)
                namur_v = _pv(st.get("namur", iop.get("namur_sensors", 0))) or 0
                io_sum_rows.append(
                    [
                        f"{kp} — {kp_label}" if kp_label != kp else kp,
                        str(_pv(st["ai"])),
                        str(_pv(st["ao"])),
                        str(_pv(st["di"])),
                        str(_pv(st["do"])),
                        str(_pv(st.get("fi", 0)) or 0),
                        str(namur_v),
                        str(_pv(st.get("ethernet", 0)) or 0),
                    ]
                )
            if io_sum_rows:
                _add_table(
                    doc,
                    f"Сводная таблица сигналов по участкам ({len(io_sum_rows)} участков, с резервом)",
                    [
                        "Участок",
                        "AI",
                        "AO",
                        "DI",
                        "DO",
                        "FI",
                        "NAMUR (датчиков)",
                        "Ethernet",
                    ],
                    io_sum_rows,
                )
        work_rows = [
            ["G10", "Количество шкафов", f"{values['G10']:g}"],
            ["G12", "AI", f"{values['G12']:g}"],
            ["G13", "AO", f"{values['G13']:g}"],
            ["G14", "DI", f"{values['G14']:g}"],
            ["G15", "DO", f"{values['G15']:g}"],
            [
                "G16",
                "Цифровые сигналы (ЧРП/УПП + прочие цифровые + вибро по Ethernet / AF:AJ)",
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
    has_blank_proposal = (
        "proposal_number" in project["meta"]
        and not project["meta"]["proposal_number"]["value"]
    )
    for key in ("project_code", "customer", "object"):
        val = project["meta"][key]["value"]
        if key == "project_code" and has_blank_proposal:
            continue
        if val:
            assert val in xml, key
    if "proposal_number" in project["meta"]:
        pnum = project["meta"]["proposal_number"]["value"]
        if pnum:
            assert pnum in xml, "proposal_number"
        else:
            # При пустом номере КП в шаблоне сохраняется редактируемый плейсхолдер.
            assert "№ __/1 от __.__.2026" in xml, "плейсхолдер номера КП сохранён"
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
    if project["signal_classes"]:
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
        extra_cnt = sum(1 for k, _ in EXTRA_CHANNELS if k in cab["signal_totals"])
        kp_classes = [c for c in project["signal_classes"] if c["kp"] == cab["kp"]]
        assert len(table) - 1 - 4 - extra_cnt == len(kp_classes), cab["id"]
    if isinstance(project.get("digital_interfaces"), dict):
        dig_tables = [t for t in tables if t[0] == DIGITAL_TABLE_HEADERS]
        assert len(dig_tables) == 1
        assert len(dig_tables[0]) - 1 == len(
            project["digital_interfaces"].get("rows") or []
        )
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
    if RT is None or Pt is None:
        # Зависимость (.venv python-docx) отсутствует — пропускать, как в
        # write_positions / build_bom._check.
        print("SKIP build_tkp_full --check: нет python-docx (нужен .venv по AGENTS)")
        return 0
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
