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

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except ModuleNotFoundError:  # отсутствует в системном python3 без .venv
    Workbook = None
    Alignment = Border = Font = PatternFill = Side = None

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tkp"))
try:
    from generate_tkp import read_project
except ModuleNotFoundError:  # docx отсутствует в системном python3 без .venv
    read_project = None
from work_lines import compute_work_lines, read_work_inputs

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
if Workbook is not None:
    HEADER_FONT = Font(name="Arial", size=10, bold=True)
    TITLE_FONT = Font(name="Arial", size=10, bold=True)
    THIN = Side(style="thin")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    WRAP = Alignment(wrap_text=True, vertical="top")
else:
    HEADER_FONT = TITLE_FONT = THIN = BORDER = WRAP = None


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


BOLD_FILL = PatternFill(fill_type="solid", start_color="E8EEF5", end_color="E8EEF5") if Workbook is not None else None


def _pv(v):
    return v["value"] if isinstance(v, dict) and "value" in v else v


def _natural(title: str) -> list:
    """Ключ естественной сортировки: числа сравниваются как числа."""
    return [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", title)]


def _safe_sheet_name(wb: Workbook, raw: str) -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", str(raw or "Лист")).strip() or "Лист"
    base = cleaned[:31]
    name = base
    i = 2
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name = base[: 31 - len(suffix)] + suffix
        i += 1
    return name


def _build_summary_sheet(wb: Workbook, raw: dict, sections: list) -> None:
    """Лист «Сводная спецификация»: реквизиты, G10/G12:G16, сводный BOM и работы G21:G25."""
    ws = wb.create_sheet("Сводная спецификация")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.column_dimensions["A"].width = 2
    for letter, _name, width in COLUMNS:
        ws.column_dimensions[letter].width = width
    meta = raw.get("meta") or {}
    ws["B1"] = (
        "Сводная спецификация оборудования НВТ (цены и номер/дата КП заполняются вручную)"
    )
    ws["B1"].font = TITLE_FONT

    info_pairs = [
        ("Код проекта", str(_pv(meta.get("project_code", "")) or "")),
        (
            "Номер КП",
            str(_pv(meta.get("proposal_number", "")) or "(заполнить вручную)"),
        ),
        ("Заказчик", str(_pv(meta.get("customer", "")) or "(заполнить вручную)")),
        ("Объект", str(_pv(meta.get("object", "")) or "(заполнить вручную)")),
    ]
    r = 2
    for label, val in info_pairs:
        ws[f"B{r}"] = label
        ws[f"B{r}"].font = HEADER_FONT
        ws[f"C{r}"] = val
        r += 1

    tkp = raw.get("tkp") or {}
    g10 = _pv(tkp.get("G10", 0))
    g12 = _pv(tkp.get("G12", 0))
    g13 = _pv(tkp.get("G13", 0))
    g14 = _pv(tkp.get("G14", 0))
    g15 = _pv(tkp.get("G15", 0))
    g16 = _pv(tkp.get("G16", 0))
    ws[f"B{r}"] = "Входы ТКП (G10 / AI / AO / DI / DO / Цифровые)"
    ws[f"B{r}"].font = HEADER_FONT
    ws[f"C{r}"] = (
        f"Шкафов (G10): {g10} | AI: {g12} | AO: {g13} | DI: {g14} | DO: {g15} | Цифровые: {g16}"
    )
    r += 2

    for letter, name, _width in COLUMNS:
        cell = ws[f"{letter}{r}"]
        cell.value = name
        cell.font = HEADER_FONT
        cell.alignment = WRAP
        cell.border = BORDER
        cell.fill = BOLD_FILL
    ws.row_dimensions[r].height = 30
    ws.freeze_panes = f"B{r + 1}"

    # Агрегация по артикулу в порядке первого появления.
    agg: dict[tuple[str, str, str], float] = {}
    order: list[tuple[str, str, str]] = []
    for sec in sections:
        for item in sec.items:
            key = (item.article, item.description, item.unit)
            if key not in agg:
                agg[key] = 0.0
                order.append(key)
            agg[key] += item.qty

    first_item_row = r + 1
    row = first_item_row
    for idx, key in enumerate(order, 1):
        art, desc, unit = key
        qty = agg[key]
        ws[f"B{row}"] = idx
        ws[f"C{row}"] = desc
        ws[f"D{row}"] = art
        ws[f"E{row}"] = manufacturer_of(art)
        ws[f"F{row}"] = unit
        ws[f"G{row}"] = int(qty) if float(qty).is_integer() else qty
        # Цены H и J остаются пустыми (ручной ввод).
        ws[f"I{row}"] = f'=IF(H{row}="","",H{row}*G{row})'
        ws[f"K{row}"] = f'=IF(I{row}="","",I{row}*(1-IF(J{row}="",0,J{row})))'
        for col in range(2, 12):
            cell = ws.cell(row=row, column=col)
            cell.border = BORDER
            cell.alignment = WRAP
        ws[f"B{row}"].alignment = Alignment(horizontal="center", vertical="top")
        row += 1
    last_item_row = row - 1

    # Итог по оборудованию.
    ws[f"C{row}"] = "ИТОГО оборудование (без НДС, руб.):"
    ws[f"C{row}"].font = HEADER_FONT
    if last_item_row >= first_item_row:
        ws[f"K{row}"] = (
            f'=IF(COUNT(K{first_item_row}:K{last_item_row})=0,"",SUM(K{first_item_row}:K{last_item_row}))'
        )
    ws[f"K{row}"].font = HEADER_FONT
    for col in range(2, 12):
        ws.cell(row=row, column=col).border = BORDER
    row += 2

    # Пять строк работ G21..G25 (расчёт по формулам Gen_TKP).
    try:
        wvals = read_work_inputs(raw)
        wlines = compute_work_lines(wvals)
    except (KeyError, ValueError):
        wvals, wlines = None, None
    if wvals is not None and wlines is not None:
        ws[f"B{row}"] = "Строки работ ТКП (Сводная спецификация)"
        ws[f"B{row}"].font = TITLE_FONT
        row += 1
        for letter, title, width in (
            ("B", "Ячейка", 10),
            ("C", "Наименование работы", 76),
            ("K", "Стоимость без НДС, руб.", 24),
        ):
            c = ws[f"{letter}{row}"]
            c.value = title
            c.font = HEADER_FONT
            c.border = BORDER
            c.fill = BOLD_FILL
            c.alignment = WRAP
        row += 1
        first_w = row
        for w in tkp.get("work_lines") or []:
            cell_ref = w.get("cell")
            if cell_ref in wlines:
                ws[f"B{row}"] = cell_ref
                ws[f"C{row}"] = w.get("name", "")
                ws[f"K{row}"] = round(wlines[cell_ref], 2)
                for col in (2, 3, 11):
                    ws.cell(row=row, column=col).border = BORDER
                    ws.cell(row=row, column=col).alignment = WRAP
                row += 1
        if row > first_w:
            ws[f"C{row}"] = "ИТОГО работы (без НДС, руб.):"
            ws[f"C{row}"].font = HEADER_FONT
            ws[f"K{row}"] = f"=SUM(K{first_w}:K{row - 1})"
            ws[f"K{row}"].font = HEADER_FONT
            for col in (2, 3, 11):
                ws.cell(row=row, column=col).border = BORDER


def _build_signals_sheet(wb: Workbook, raw: dict) -> None:
    """Лист «Сигналы и шкафы»: каналы DI/DO/AI/AO/FI/NAMUR + цифровые интерфейсы Ethernet/Fieldbus/Modbus."""
    ws = wb.create_sheet("Сигналы и шкафы")
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    headers = (
        ("A", "Участок / КП", 18),
        ("B", "Шкаф", 14),
        ("C", "№", 6),
        ("D", "ЦП", 8),
        ("E", "Рейки", 8),
        ("F", "DI", 10),
        ("G", "DO", 10),
        ("H", "AI", 10),
        ("I", "AO", 10),
        ("J", "FI", 8),
        ("K", "NAMUR (датчиков)", 16),
        ("L", "Ethernet", 12),
        ("M", "Profibus DP", 12),
        ("N", "Foundation Fieldbus", 18),
        ("O", "Modbus RS-232", 14),
        ("P", "Modbus RS-485", 14),
        ("Q", "Примечание / интерфейсы", 42),
    )
    ws["A1"] = (
        "Сигналы, шкафы и цифровые интерфейсы (Ethernet, Profibus DP, FF, Modbus)"
    )
    ws["A1"].font = TITLE_FONT
    for letter, title, width in headers:
        ws.column_dimensions[letter].width = width
        c = ws[f"{letter}2"]
        c.value = title
        c.font = HEADER_FONT
        c.alignment = WRAP
        c.border = BORDER
        c.fill = BOLD_FILL
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

    d_by_kp: dict[str, dict] = {}
    dig = raw.get("digital_interfaces") or {}
    for drow in dig.get("rows") or []:
        d_by_kp[str(_pv(drow.get("kp", "")))] = drow

    io_by_kp = ((raw.get("io_inputs") or {}).get("controller_pairs")) or {}
    tot_by_kp: dict[str, dict] = {}
    for cab in raw.get("cabinets") or []:
        kp = str(_pv(cab.get("kp", "")))
        if kp not in tot_by_kp:
            tot_by_kp[kp] = cab

    kps: list[str] = []
    for cab in raw.get("cabinets") or []:
        kp = str(_pv(cab.get("kp", "")))
        if kp and kp not in kps:
            kps.append(kp)
    for kp in d_by_kp:
        if kp and kp not in kps:
            kps.append(kp)

    row = 3
    sums = [0] * 13  # D..P (cols 4..16)
    for kp in kps:
        cab = tot_by_kp.get(kp, {})
        st = cab.get("signal_totals") or {}
        drow = d_by_kp.get(kp, {})
        iop = io_by_kp.get(kp, {})
        iop_base = iop.get("base_signals") or {}
        kp_name = str(
            cab.get("kp_name") or iop.get("name") or _pv(drow.get("name", "")) or kp
        )
        di = int(_pv(st.get("di", 0)) or 0)
        do = int(_pv(st.get("do", 0)) or 0)
        ai = int(_pv(st.get("ai", 0)) or 0)
        ao = int(_pv(st.get("ao", 0)) or 0)
        fi = int(_pv(st.get("fi", 0)) or iop_base.get("fi") or 0)
        namur = int(_pv(st.get("namur", 0)) or iop.get("namur_sensors") or 0)
        eth = int(_pv(drow.get("ethernet", 0)) or _pv(st.get("ethernet", 0)) or 0)
        pb = int(_pv(drow.get("profibus", 0)) or _pv(st.get("profibus", 0)) or 0)
        ff = int(
            _pv(drow.get("foundation_fieldbus", 0))
            or _pv(st.get("foundation_fieldbus", 0))
            or 0
        )
        m232 = int(
            _pv(drow.get("modbus_rs232", 0)) or _pv(st.get("modbus_rs232", 0)) or 0
        )
        m485 = int(
            _pv(drow.get("modbus_rs485", 0)) or _pv(st.get("modbus_rs485", 0)) or 0
        )
        note = str(drow.get("note") or "")
        if (
            not note
            and eth == 0
            and dig.get("protocols")
            and "Ethernet" in dig.get("protocols")
        ):
            note = "Ethernet требуется (количество уточняется Заказчиком)"

        vals = [
            f"{kp} — {kp_name}" if kp_name != kp else kp,
            str(_pv(cab.get("id", f"{kp}-C1"))),
            int(_pv(cab.get("cabinet_no", 1)) or 1),
            int(_pv(cab.get("controller_count", 0)) or 0),
            int(_pv(cab.get("rail_count", 0)) or 0),
            di,
            do,
            ai,
            ao,
            fi,
            namur,
            eth,
            pb,
            ff,
            m232,
            m485,
            note,
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=ci, value=v)
            c.border = BORDER
            c.alignment = WRAP
            if 4 <= ci <= 16 and isinstance(v, (int, float)):
                sums[ci - 4] += int(v)
        row += 1

    if kps:
        ws.cell(row=row, column=1, value="Итого").font = HEADER_FONT
        for ci in range(1, 18):
            c = ws.cell(row=row, column=ci)
            c.border = BORDER
            c.font = HEADER_FONT
            c.fill = BOLD_FILL
        for idx, val in enumerate(sums):
            ws.cell(row=row, column=4 + idx, value=val)
    elif dig.get("notes"):
        ws.cell(row=row, column=1, value=str(dig["notes"]))


def build_workbook(
    project_path: Path,
    *,
    include_summary: bool | None = None,
    include_signals: bool | None = None,
) -> tuple[Workbook, list, int, float, int]:
    if Workbook is None or read_project is None:
        # Отсутствует .venv (openpyxl/python-docx): роняем ModuleNotFoundError,
        # чтобы тест runProbe честно skip, как при отсутствии самих модулей.
        raise ModuleNotFoundError("No module named 'openpyxl'")
    raw = json.loads(project_path.read_text(encoding="utf-8"))
    data = read_project(raw)
    if include_summary is None:
        include_summary = bool(
            raw.get("digital_interfaces") or raw.get("project_config")
        )
    if include_signals is None:
        include_signals = include_summary
    wb = Workbook()
    wb.remove(wb.active)
    total_rows = 0
    total_qty = 0.0
    no_vendor = 0
    if include_summary:
        _build_summary_sheet(
            wb, raw, sorted(data.sections, key=lambda s: _natural(s.title))
        )
    if include_signals:
        _build_signals_sheet(wb, raw)
    # Порядок листов — естественный (KP-1, KP-2, …, KP-10), а не
    # лексикографический read_project: так книгу читать удобнее человеку.
    for section in sorted(data.sections, key=lambda s: _natural(s.title)):
        if not section.items:
            continue
        ws = wb.create_sheet(_safe_sheet_name(wb, section.title.split(" — ")[0]))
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
    ap.add_argument(
        "--with-summary",
        action="store_true",
        help="добавить листы «Сводная спецификация» и «Сигналы и шкафы» (автоматически для опросных листов)",
    )
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    if Workbook is None or read_project is None:
        # Зависимость (.venv openpyxl/python-docx) отсутствует — пропускать,
        # как в write_positions / build_tkp_full.
        print("SKIP export_spec_excel --check: нет openpyxl/python-docx (нужен .venv по AGENTS)")
        return 0
    inc = True if args.with_summary else None
    wb, issues, total_rows, total_qty, no_vendor = build_workbook(
        args.project, include_summary=inc, include_signals=inc
    )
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
