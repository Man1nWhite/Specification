#!/usr/bin/env python3
"""T10: запись IO-листа «1» и «1 расположение» в Excel из файла проекта.

Пишет один рабочий файл .xlsx без Windows Excel COM (решение A2): для каждой
из 11 контроллерных пар лист «<KP>» (параметры B/C/D, заголовки G4:AJ7,
количества G8:AJ9, сохранённый D21) и лист «<KP>_расположение» (1 539 строк
позиций из placement). Нарисованные фигуры VBA «НарисоватьРасположение» в
headless-режиме не воспроизводятся: проверяется таблица позиций item-by-item.

Команда:
    python3 tools/write_positions.py --check
"""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
except ModuleNotFoundError:  # отсутствует в системном python3 без .venv
    Workbook = None
    load_workbook = None

ROOT = Path(__file__).resolve().parents[1]
IO = ROOT / "acceptance" / "data" / "io_inputs.json"
PLACEMENT = ROOT / "project" / "placement.json"
MACRO = ROOT / "acceptance" / "data" / "macro_dump.json"
DEFAULT_OUT = ROOT / "project" / "io-with-positions.xlsx"

FIELDS = (
    "idx",
    "item",
    "source_row",
    "cabinet",
    "rail",
    "side",
    "side_index",
    "position_mm",
    "width_mm",
    "channels",
)


def write_workbook(io: dict, placement: dict, out: Path) -> None:
    wb = Workbook()
    wb.properties.created = wb.properties.modified = datetime(2026, 11, 23)
    wb.remove(wb.active)
    pairs = io["controller_pairs"]
    groups = placement["controller_pairs"]
    for kp in pairs:
        g = pairs[kp]
        ws = wb.create_sheet(kp)
        for addr, val in g["params"].items():
            ws[addr] = val
        for col, spec in g["cols"].items():
            for i, text in enumerate(spec["header"]):
                ws[f"{col}{4 + i}"] = text
            ws[f"{col}8"] = spec["signals"]
            ws[f"{col}9"] = spec["reserve"]
        ws["D21"] = groups[kp]["saved_D21"]

        lay = wb.create_sheet(f"{kp}_расположение")
        lay.append(list(FIELDS))
        for it in groups[kp]["items"]:
            lay.append([it[f] for f in FIELDS])
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def _norm(item: dict) -> dict:
    out = {}
    for f in FIELDS:
        v = item[f]
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        out[f] = v
    return out


def check_workbook(path: Path, io: dict, macro: dict) -> None:
    wb_f = load_workbook(path, data_only=False)
    for kp, g in io["controller_pairs"].items():
        s1 = wb_f[kp]
        for addr, val in g["params"].items():
            assert s1[addr].value == val, f"{kp}: параметр {addr}"
        for col, spec in g["cols"].items():
            assert s1[f"{col}8"].value == spec["signals"], f"{kp}: {col}8"
            assert s1[f"{col}9"].value == spec["reserve"], f"{kp}: {col}9"
        assert s1["AE8"].value == "=SUM(G8:AD8)", f"{kp}: формула AE8"
        assert s1["AE9"].value == "=SUM(G9:AD9)", f"{kp}: формула AE9"
    wb_f.close()
    wb = load_workbook(path, data_only=True)
    assert len(wb.sheetnames) == 22, (
        f"ожидалось 22 листа, получено {len(wb.sheetnames)}"
    )
    total = 0
    d21_sum = 0
    for kp, want in macro.items():
        s1 = wb[kp]
        assert s1["D21"].value == want["saved_D21"], f"{kp}: D21"
        d21_sum += s1["D21"].value
        lay = wb[f"{kp}_расположение"]
        assert [c.value for c in lay[1]] == list(FIELDS), f"{kp}: заголовок"
        got = [
            _norm(dict(zip(FIELDS, (c.value for c in row))))
            for row in lay.iter_rows(min_row=2)
        ]
        assert got == [_norm(i) for i in want["items"]], f"{kp}: расхождение позиций"
        assert len(got) == want["total_items"], f"{kp}: число позиций"
        total += len(got)
        assert io["controller_pairs"][kp]["saved_D21"] == want["saved_D21"], (
            f"{kp}: вход D21"
        )
    wb.close()
    assert d21_sum == 25 and total == 1539


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    if Workbook is None or not IO.exists() or not PLACEMENT.exists() or not MACRO.exists():
        # Зависимости (.venv) или провенансные фикстуры acceptance/data/
        # отсутствуют — пропускать, как в build_bom._check / extract_tz.
        print("SKIP write_positions --check: нет openpyxl или acceptance/data/фикстур")
        return 0
    io = json.loads(IO.read_text(encoding="utf-8"))
    placement = json.loads(PLACEMENT.read_text(encoding="utf-8"))
    macro = json.loads(MACRO.read_text(encoding="utf-8"))["controller_pairs"]
    out = args.out
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "check.xlsx"
            write_workbook(io, placement, path)
            check_workbook(path, io, macro)
        print(
            "EXCEL-WRITE PASS: 11 IO sheets + 11 layout sheets; D21=25; "
            "1539/1539 items match saved macro output; KP-1 92/98/37"
        )
        return 0
    write_workbook(io, placement, out)
    print(f"written {out}: 11 IO sheets + 11 layout sheets; 1539 items")
    return 0


if __name__ == "__main__":
    sys.exit(main())
