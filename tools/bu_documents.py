#!/usr/bin/env python3
"""Документы для ТЗ «36 серийных БУ»: Excel (все позиции), схема и Word.

Вход: CSV спецификации (колонки pos, name, article, qty_total, unit, qty_K1, qty_K2, qty_K3).
Выход в --out:
  * bu-spec.xlsx   — лист «Спецификация» (все позиции), «Шкафы» (36 БУ),
                     «Раскладка» (слоты на рейках одного БУ), «Кабели» (длины по партиям);
  * bu-scheme.svg  — блок-схема одного БУ, из спецификации (основная);
  * bu-scheme.png  — та же схема растром для Word;
  * bu-spec.docx   — схема, раскладка по шкафу и спецификация.

Важно: зоны рейки и порядок слотов — предложение исполнителя, а не данные ТЗ.
ТЗ не даёт ширин модулей, поэтому координат в мм нет.
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from bu_placement import draw, layout
from bu_scheme import write_png as scheme_png
from bu_scheme import write_svg as scheme_svg

BATCHES = [("K1", 16), ("K2", 10), ("K3", 10)]
CABLE_POS = {29, 30, 31, 32, 33, 34}
ASSEMBLY_POS = {35, 36}

# Зоны рейки (предложение): порядок слотов внутри зоны = порядок в списке.
ZONES = [
    ("Рейка 1: силовая часть и защита", [5, 6, 7, 8, 4, 10, 14, 9]),
    ("Рейка 2: управление и связь", [2, 3, 11, 1, 16, 15]),
    ("Дверь / панель оператора", [18, 19, 20, 21, 24, 26, 22, 23, 25, 17]),
    ("Внутри корпуса (вне реек)", [12, 13, 27, 28]),
]


def load(path: Path) -> list[dict]:
    with path.open(encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["pos"] = int(r["pos"])
        r["qty_total"] = float(r["qty_total"])
        for k in ("qty_K1", "qty_K2", "qty_K3"):
            r[k] = float(r[k])
    return rows


def per_bu(r: dict) -> float:
    return r["qty_total"] / 36


def cabinet_ids() -> list[tuple[str, str]]:
    out = []
    for batch, n in BATCHES:
        for i in range(1, n + 1):
            out.append((f"{batch}-{i:02d}", batch))
    return out


def check(rows: list[dict]) -> None:
    for r in rows:
        s = r["qty_K1"] + r["qty_K2"] + r["qty_K3"]
        if abs(s - r["qty_total"]) > 0.05:
            raise SystemExit(f"позиция {r['pos']}: партии {s} ≠ всего {r['qty_total']}")
    if sum(n for _, n in BATCHES) != 36:
        raise SystemExit("партии не дают 36 БУ")


def write_xlsx(rows: list[dict], placement_recs: list[dict], path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "Спецификация"
    head = [
        "Поз.",
        "Наименование",
        "Артикул",
        "Всего",
        "Ед.",
        "К1 (16 БУ)",
        "К2 (10 БУ)",
        "К3 (10 БУ)",
        "На 1 БУ",
    ]
    ws.append(head)
    for r in rows:
        unit = "м" if r["pos"] in CABLE_POS and r["pos"] != 30 else r["unit"]
        per = "" if r["pos"] in CABLE_POS else round(per_bu(r), 2)
        ws.append(
            [
                r["pos"],
                r["name"],
                r["article"],
                r["qty_total"],
                unit,
                r["qty_K1"],
                r["qty_K2"],
                r["qty_K3"],
                per,
            ]
        )
    for c in ws[1]:
        c.font = Font(bold=True)

    ws2 = wb.create_sheet("Шкафы")
    ws2.append(["Код БУ", "Партия"])
    for cid, batch in cabinet_ids():
        ws2.append([cid, batch])

    ws3 = wb.create_sheet("Раскладка")
    ws3.append(
        [
            "Зона",
            "Рейка / место",
            "Поз.",
            "Артикул",
            "Наименование",
            "Шт. на 1 БУ",
            "x от, мм",
            "x до, мм",
            "y от, мм",
            "y до, мм",
            "Ширина ед., мм",
            "Источник размера",
        ]
    )
    for r in placement_recs:
        ws3.append(
            [
                r["zone"],
                r["rail"],
                r["pos"],
                r["article"],
                r["name"],
                r["count"],
                r["x_from"],
                r["x_to"],
                r.get("y_from", ""),
                r.get("y_to", ""),
                r["width_mm"],
                r["source"],
            ]
        )

    ws4 = wb.create_sheet("Кабели")
    ws4.append(["Поз.", "Наименование", "Всего", "Ед.", "К1", "К2", "К3"])
    for r in rows:
        if r["pos"] in CABLE_POS:
            ws4.append(
                [
                    r["pos"],
                    r["name"],
                    r["qty_total"],
                    r["unit"],
                    r["qty_K1"],
                    r["qty_K2"],
                    r["qty_K3"],
                ]
            )

    for sheet in wb.worksheets:
        for col in sheet.columns:
            width = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(
                max(10, width + 2), 70
            )
    wb.save(path)


def write_docx(
    rows: list[dict],
    placement_recs: list[dict],
    scheme: Path,
    placement: Path,
    path: Path,
) -> None:
    from docx import Document
    from docx.shared import Cm

    doc = Document()
    doc.add_heading("Блоки управления СКИОКК — 36 серийных БУ", level=1)
    doc.add_paragraph(
        "Документ сформирован из спецификации по ТЗ (Приложение № 1 и 2). "
        "Цены в ТЗ не заполнены. Схема и раскладка — предложение исполнителя, требуют проверки."
    )
    doc.add_heading("1. Схема одного БУ", level=2)
    doc.add_picture(str(scheme), width=Cm(16))

    doc.add_heading(
        "2. Раскладка модулей в шкафу 600 × 600 × 250 мм (на 1 БУ)", level=2
    )
    doc.add_paragraph(
        "Рейки TH35, полезная длина 500 мм; поля 50 мм. Ширины модулей: типовые DIN-ширины "
        "и оценки (см. колонку «Источник размера» в Excel) — уточнить по паспортам производителя."
    )
    doc.add_picture(str(placement), width=Cm(16))
    t = doc.add_table(rows=1, cols=6)
    t.style = "Table Grid"
    for c, txt in zip(
        t.rows[0].cells,
        ["Зона", "Поз.", "Артикул", "Наименование", "Шт.", "Положение, мм"],
    ):
        c.text = txt
    for r in placement_recs:
        pos_txt = (
            f"x {r['x_from']:g}–{r['x_to']:g}"
            if r["zone"] != "дверца"
            else f"x {r['x_from']:g}–{r['x_to']:g}, y {r['y_from']:g}–{r['y_to']:g}"
        )
        cells = t.add_row().cells
        for c, txt in zip(
            cells,
            [
                r["zone"],
                str(r["pos"]),
                r["article"],
                r["name"],
                str(r["count"]),
                pos_txt,
            ],
        ):
            c.text = txt

    doc.add_heading("3. Спецификация (все позиции)", level=2)
    t2 = doc.add_table(rows=1, cols=7)
    t2.style = "Table Grid"
    for c, txt in zip(
        t2.rows[0].cells, ["Поз.", "Наименование", "Артикул", "Всего", "К1", "К2", "К3"]
    ):
        c.text = txt
    for r in rows:
        cells = t2.add_row().cells
        vals = [
            str(r["pos"]),
            r["name"],
            r["article"],
            f"{r['qty_total']:g}",
            f"{r['qty_K1']:g}",
            f"{r['qty_K2']:g}",
            f"{r['qty_K3']:g}",
        ]
        for c, txt in zip(cells, vals):
            c.text = txt
    doc.save(path)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument("--csv", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args(argv)
    rows = load(args.csv)
    check(rows)
    args.out.mkdir(parents=True, exist_ok=True)
    placement_recs, problems = layout(rows)
    if problems:
        raise SystemExit("раскладка не влезает: " + "; ".join(problems))
    write_xlsx(rows, placement_recs, args.out / "bu-spec.xlsx")
    scheme_svg(rows, args.out / "bu-scheme.svg")
    scheme_png(rows, args.out / "bu-scheme.png")
    draw(placement_recs, args.out / "bu-placement.png")
    write_docx(
        rows,
        placement_recs,
        args.out / "bu-scheme.png",
        args.out / "bu-placement.png",
        args.out / "bu-spec.docx",
    )
    print(f"written {args.out}: позиций {len(rows)}, БУ {len(cabinet_ids())}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
