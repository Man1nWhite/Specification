#!/usr/bin/env python3
"""Документы для ТЗ «36 серийных БУ»: Excel (все позиции), схема и Word.

Вход: CSV спецификации (колонки pos, name, article, qty_total, unit, qty_K1, qty_K2, qty_K3).
Выход в --out:
  * bu-spec.xlsx   — лист «Спецификация» (все позиции), «Шкафы» (36 БУ),
                     «Раскладка» (слоты на рейках одного БУ), «Кабели» (длины по партиям);
  * bu-scheme.png  — блок-схема одного БУ (единое исполнение по ТЗ);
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


def draw_scheme(path: Path) -> None:
    from PIL import Image, ImageDraw, ImageFont

    W, H = 1600, 1000
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 18)
        small = ImageFont.truetype("DejaVuSans.ttf", 15)
        title = ImageFont.truetype("DejaVuSans-Bold.ttf", 24)
    except OSError:
        font = small = title = ImageFont.load_default()

    d.rectangle([40, 40, W - 40, H - 40], outline="black", width=3)
    d.text(
        (60, 52),
        "БУ СКИОКК — блок-схема одного шкафа (единое исполнение). Предложение, не чертёж.",
        fill="black",
        font=title,
    )

    def box(x, y, w, h, text, fill="#eef4ff"):
        d.rectangle([x, y, x + w, y + h], outline="black", width=2, fill=fill)
        lines = text.split("\n")
        for i, line in enumerate(lines):
            d.text(
                (x + 10, y + 8 + i * 22), line, fill="black", font=small if i else font
            )

    def link(x1, y1, x2, y2, label=""):
        d.line([x1, y1, x2, y2], fill="black", width=2)
        if label:
            d.text(
                ((x1 + x2) // 2 + 4, (y1 + y2) // 2 - 22),
                label,
                fill="#333",
                font=small,
            )

    box(60, 110, 230, 90, "Ввод 3~ 380 В\nпо поз. 1", fill="#fff5e0")
    box(360, 110, 260, 90, "ПЧ PD310-A4022B\nпоз. 1 (1 шт.)")
    box(360, 260, 260, 90, "Автоматы и контакторы\nпоз. 5–8, 4 (по 1–4)")
    box(700, 110, 260, 90, "Контроллер PMP20-60R-E\nпоз. 2 (1 шт.)")
    box(700, 260, 260, 90, "Модули PMP-E4AD\nпоз. 3 (2 шт.)")
    box(1040, 110, 260, 90, "Коммутатор PPS-1G0612\nпоз. 11 (1 шт.)")
    box(1040, 260, 260, 90, "Реле PG2RV\nпоз. 9 (8 шт.), перемычки 10")
    box(60, 430, 230, 90, "Источник DRC-40B\nпоз. 14 (1 шт.)", fill="#fff5e0")
    box(360, 430, 260, 90, "АКБ DTM 12012\nпоз. 27 (2 шт.)", fill="#fff5e0")
    box(700, 430, 260, 90, "Обогрев / вентиляция\nпоз. 15, 16, 17, 22, 23")
    box(1040, 430, 260, 90, "Оператор на двери\nпоз. 18–21, 24, 26")
    box(700, 600, 260, 90, "Датчики\nпоз. 25 (поставщик)\n+ внешний (Покупатель)")
    box(1040, 600, 260, 90, "Связь с БК\nEthernet / Modbus TCP")
    box(360, 600, 260, 90, "Зонды T1–T5, O2\n(Покупатель)")

    link(290, 155, 360, 155)
    link(620, 155, 700, 155, "")
    link(620, 305, 700, 305, "")
    link(960, 155, 1040, 155)
    link(190, 200, 190, 430, "24 В")
    link(830, 200, 830, 260, "")
    link(830, 350, 830, 430, "")
    link(830, 520, 830, 600, "")
    link(1170, 200, 1170, 260, "")
    link(1170, 350, 1170, 430, "")
    link(960, 645, 1040, 645, "")
    link(620, 645, 700, 645)

    d.text(
        (60, 740),
        "Всего БУ: 36 (К1 — 16, К2 — 10, К3 — 10). Блоки и связи — по спецификации; проверяйте по чертежам.",
        fill="black",
        font=small,
    )
    d.text(
        (60, 770),
        "Зоны рейки и порядок слотов — предложение, см. лист «Раскладка» в Excel.",
        fill="black",
        font=small,
    )
    img.save(path)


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
    draw_scheme(args.out / "bu-scheme.png")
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
