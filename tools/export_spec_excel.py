#!/usr/bin/env python3
"""T27: спецификация проекта → Excel в раскладке Gen_TKP (цены пустые).

Период выдачи, когда нужно «полное Excel-раскладка без цен»: секции и
описания берутся тем же `read_project`, что и Word ТКП (каталог по
артикулу, иначе кэш IO), но листы строятся по образцу листов 1–17 книги
Gen_TKP.xlsm: B — № п/п, C — наименование, D — позиция (артикул),
E — завод-изготовитель, F — ед. изм., G — количество, H — прайсовая цена
за единицу, I — прайсовая стоимость, J — скидка %, K — итоговая стоимость.

H и J оставлены пустыми — цену и скидку проставляет человек вручную;
I и K — формулы от H/G/J, поэтому ручной ввод сразу считается. Лист на
каждую КП (KP-1…KP-10, LSU-NOV), если спецификация ещё пуста (новый
проект до книг IO) — один лист с заголовками и пометкой.

Команда:
    python3 tools/export_spec_excel.py [--project project/X.json] \
        [--out project/spec.xlsx]
    python3 tools/export_spec_excel.py --check
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tkp"))
from generate_tkp import read_project

DEFAULT_PROJECT = ROOT / "project" / "anonymised-project.json"
DEFAULT_OUT = ROOT / "project" / "spec.xlsx"

# Раскладка Gen_TKP.xlsm (лист «1»): B..K, цены H..K.
COLUMNS = (
    ("B", "№ п/п", 5.57),
    ("C", "Наименование оборудования", 76.57),
    ("D", "Позиция", 27.71),
    ("E", "Завод изготовитель", 19.71),
    ("F", "Ед. изм.", 12.57),
    ("G", "Количество", 12.71),
    ("H", "Прайсовая цена без НДС за единицу, руб.", 20.14),
    ("I", "Прайсовая стоимость без НДС (Сумма), руб.", 20.86),
    ("J", "Скидка от прайса, в %", 16.43),
    ("K", "Итоговая стоимость, без НДС, руб.", 23.86),
)
HEADER_FONT = Font(name="Arial", size=10, bold=True)
TITLE_FONT = Font(name="Arial", size=10, bold=True)
THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def setup_sheet(ws, title: str) -> int:
    """Заголовок (строка 1) и шапка (строка 2); возвращает первую строку данных."""
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.column_dimensions["A"].width = 2
    for letter, _name, width in COLUMNS:
        ws.column_dimensions[letter].width = width
    ws["B1"] = title
    ws["B1"].font = TITLE_FONT
    for letter, name, _width in COLUMNS:
        cell = ws[f"{letter}2"]
        cell.value = name
        cell.font = HEADER_FONT
        cell.alignment = WRAP
        cell.border = BORDER
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "B3"
    ws.print_title_rows = "1:2"
    return 3


# Завод-изготовитель: только собственные артикулы платформы. Для третьих фирм
# (TREI, MOLEX-разъёмы, MEAN WELL, конвертеры) производитель не выдумывается —
# колонка остаётся пустой и заполняется человеком вместе с ценой (D6).
VENDOR_BRAND = "НВТ-Системы"


def manufacturer_of(article: str) -> str:
    return VENDOR_BRAND if str(article).lstrip().upper().startswith("АРКС") else ""


def add_item_row(
    ws, row: int, description: str, article: str, unit: str, qty: float
) -> None:
    ws[f"B{row}"] = "=ROW()-2"
    ws[f"C{row}"] = description
    ws[f"D{row}"] = article
    # Собственный бренд — явно; чужой не угадывается (пусто = заполнить вручную).
    ws[f"E{row}"] = manufacturer_of(article)
    ws[f"F{row}"] = unit
    ws[f"G{row}"] = int(qty) if float(qty).is_integer() else qty
    # H (цена) и J (скидка) — пустые: заполняет человек.
    ws[f"I{row}"] = f'=IF(H{row}="","",H{row}*G{row})'
    ws[f"K{row}"] = f'=IF(I{row}="","",I{row}*(1-IF(J{row}="",0,J{row})))'
    for col in range(2, 12):
        cell = ws.cell(row=row, column=col)
        cell.border = BORDER
        cell.alignment = WRAP
    ws[f"B{row}"].alignment = Alignment(horizontal="center", vertical="top")


def _natural(title: str) -> list:
    """Ключ естественной сортировки: числа сравниваются как числа."""
    return [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", title)]


def build_workbook(project_path: Path) -> tuple[Workbook, list, int, float]:
    data = read_project(project_path)
    wb = Workbook()
    wb.remove(wb.active)
    total_rows = 0
    total_qty = 0.0
    no_vendor = 0
    # Порядок листов — естественный (KP-1, KP-2, …, KP-10), а не
    # лексикографический read_project: так книгу читать удобнее человеку.
    for section in sorted(data.sections, key=lambda s: _natural(s.title)):
        if not section.items:
            continue
        ws = wb.create_sheet(section.title.split(" — ")[0][:31])
        start = setup_sheet(
            ws, f"Спецификация оборудования НВТ Цена для: {section.title}"
        )
        row = start
        for item in section.items:
            add_item_row(ws, row, item.description, item.article, item.unit, item.qty)
            if not manufacturer_of(item.article):
                no_vendor += 1
            total_rows += 1
            total_qty += item.qty
            row += 1
    if total_rows == 0:
        ws = wb.create_sheet("Спецификация")
        start = setup_sheet(ws, "Спецификация оборудования НВТ (цены не заполнены)")
        ws[f"B{start}"] = (
            "Спецификация пуста: строки появятся после загрузки книг IO нового проекта."
        )
        ws[f"B{start}"].alignment = WRAP
    return wb, data.issues, total_rows, total_qty, no_vendor


def check_output(path: Path, expected_rows: int) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=False)
    seen = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_col=2, max_col=11):
            number = row[0].value
            if isinstance(number, str) and number.startswith("=ROW()"):
                seen += 1
                assert ws.cell(row=row[0].row, column=8).value is None, (
                    f"{ws.title}!H{row[0].row}: цена должна быть пустой"
                )
                assert ws.cell(row=row[0].row, column=10).value is None, (
                    f"{ws.title}!J{row[0].row}: скидка должна быть пустой"
                )
    assert seen == expected_rows, f"строк в файле {seen} != {expected_rows}"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--project", type=Path, default=DEFAULT_PROJECT)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    wb, issues, total_rows, total_qty, no_vendor = build_workbook(args.project)
    # Сверка с проектом: секции read_project покрывают все строки спецификации.
    raw = json.loads(args.project.read_text(encoding="utf-8"))
    spec = raw["specification"]
    assert total_rows == spec["total_rows"], (
        f"строк {total_rows} != specification.total_rows {spec['total_rows']}"
    )
    assert total_qty == spec["total_quantity"], (
        f"кол-во {total_qty} != specification.total_quantity {spec['total_quantity']}"
    )
    if args.check:
        # Самодостаточно: собираем во временный файл и проверяем его,
        # чтобы --check работал на свежем клоне без готового spec.xlsx.
        with tempfile.TemporaryDirectory() as tmp:
            probe = Path(tmp) / "spec.xlsx"
            wb.save(probe)
            check_output(probe, total_rows)
        print(
            f"EXPORT-SPEC PASS: {total_rows} строк, кол-во {total_qty:g}; "
            f"листов {len(wb.sheetnames)}; цены H/J пустые (ручной ввод); "
            f"завод-изготовитель заполнен у {total_rows - no_vendor}/{total_rows}"
        )
        return 0
    args.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.out)
    check_output(args.out, total_rows)
    shown = args.out.relative_to(ROOT) if args.out.is_relative_to(ROOT) else args.out
    print(
        f"written {shown}: {total_rows} строк, кол-во {total_qty:g}; "
        f"листов {len(wb.sheetnames)}; описания без каталога: {len(issues)}; "
        f"завод-изготовитель заполнен у {total_rows - no_vendor}/{total_rows}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
