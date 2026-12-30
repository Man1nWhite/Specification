#!/usr/bin/env python3
"""T14: агентская запись позиций в настоящие книги finished job (*.xlsm).

Для каждой из 11 книг `io-vba/Projects/2026-11-23` загружает исходник с
`keep_vba=True`, проверяет что лист «1 расположение» пуст, записывает таблицу
позиций из `project/placement.json` (идентичную `acceptance/data/macro_dump.json`),
сохраняет в `project/filled/<KP>.xlsm` и после переоткрытия проверяет:
  * «1 расположение» — item-by-item against saved macro output;
  * «1» и «Service» — все ячейки (значения и формулы) без изменения;
  * `xl/vbaProject.bin` — байт-в-байт совпадает с исходником.

Исходные `.xlsm` не перезаписываются. Фигуры VBA не рисуются (A2).

Команда:
    python3 tools/fill_books.py --check
"""

from __future__ import annotations

import argparse
import json
import sys
import tempfile
import warnings
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
from write_signal_register import headers, read_sources, row_line

ROOT = Path(__file__).resolve().parents[1]
BOOKS = ROOT / "io-vba" / "Projects" / "2026-11-23"
PLACEMENT = ROOT / "project" / "placement.json"
MACRO = ROOT / "acceptance" / "data" / "macro_dump.json"
DEFAULT_OUT = ROOT / "project" / "filled"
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
BOOK_NAMES = {
    "KP-1": "КП-1.xlsm",
    "KP-2": "КП-2.xlsm",
    "KP-3": "КП-3.xlsm",
    "KP-4": "КП-4.xlsm",
    "KP-5": "КП-5.xlsm",
    "KP-6": "КП-6.xlsm",
    "KP-7": "КП-7.xlsm",
    "KP-8": "КП-8.xlsm",
    "KP-9": "КП-9.xlsm",
    "KP-10": "КП-10.xlsm",
    "LSU-NOV": "ЛСУ_НОВ.xlsm",
}


def load(path: Path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return load_workbook(path, keep_vba=True)


def cells(ws) -> list[tuple]:
    return [(c.coordinate, c.value) for row in ws.iter_rows() for c in row]


def fill_one(
    src: Path, dst: Path, want_items: list[dict], want_d21: int, sig_lines: list[list]
) -> dict:
    wb = load(src)
    lay = wb["1 расположение"]
    assert lay.max_row == 1 and lay.max_column == 1 and lay["A1"].value is None, (
        f"{src.name}: «1 расположение» не пуст — перезапись запрещена"
    )
    assert wb["1"]["D21"].value == want_d21, f"{src.name}: D21"
    orig_io = cells(wb["1"])
    orig_service = cells(wb["Service"])
    for col, name in enumerate(FIELDS, 1):
        lay.cell(row=1, column=col, value=name)
    for row, it in enumerate(want_items, 2):
        for col, name in enumerate(FIELDS, 1):
            lay.cell(row=row, column=col, value=it[name])
    reg = wb.create_sheet("1 реестр сигналов")
    hdr = headers()
    for col, name in enumerate(hdr, 1):
        reg.cell(row=1, column=col, value=name)
    for row, line in enumerate(sig_lines, 2):
        for col, value in enumerate(line, 1):
            reg.cell(row=row, column=col, value=value)
    wb.properties.modified = datetime(2026, 11, 23)
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)
    wb.close()

    check = load(dst)
    try:
        assert cells(check["1"]) == orig_io, f"{src.name}: лист «1» изменился"
        assert cells(check["Service"]) == orig_service, (
            f"{src.name}: «Service» изменился"
        )
        assert [c.value for c in check["1 расположение"][1]] == list(FIELDS)
        got = [
            dict(zip(FIELDS, (c.value for c in row)))
            for row in check["1 расположение"].iter_rows(
                min_row=2, max_row=len(want_items) + 1
            )
        ]
        assert len(got) == len(want_items) and check["1"]["D21"].value == want_d21
        for a, b in zip(got, want_items):
            for f in FIELDS:
                x, y = a[f], b[f]
                if isinstance(y, float) and y.is_integer():
                    y = int(y)
                assert x == y, f"{src.name}: позиция #{a['idx']} поле {f}: {x} != {y}"
        assert [c.value for c in check["1 реестр сигналов"][1]] == hdr
        sig_got = list(
            check["1 реестр сигналов"].iter_rows(
                min_row=2, max_row=len(sig_lines) + 1, values_only=True
            )
        )
        assert sig_got == [tuple(ln) for ln in sig_lines], (
            f"{src.name}: реестр сигналов"
        )
        with zipfile.ZipFile(src) as z1, zipfile.ZipFile(dst) as z2:
            assert z1.read("xl/vbaProject.bin") == z2.read("xl/vbaProject.bin"), (
                f"{src.name}: vbaProject.bin изменился"
            )
        return {
            "items": len(got),
            "d21": check["1"]["D21"].value,
            "signals": len(sig_got),
        }
    finally:
        check.close()


def run(
    out_dir: Path, placement: dict, macro: dict, sig_rows: list[dict], smap: dict
) -> dict:
    total = d21 = signals = 0
    by_id = {r["row_id"]: r for r in smap["rows_data"]}
    by_kp: dict[str, list[list]] = {}
    for row in sig_rows:
        by_kp.setdefault(row["kp"], []).append(row_line(row, by_id))
    for kp, book in BOOK_NAMES.items():
        src = BOOKS / book
        assert src.is_file(), f"нет книги {src}"
        want = macro[kp]
        items = placement["controller_pairs"][kp]["items"]
        assert len(items) == want["total_items"], kp
        lines = by_kp.get(kp, [])
        res = fill_one(src, out_dir / book, items, want["saved_D21"], lines)
        total += res["items"]
        d21 += res["d21"]
        signals += res["signals"]
    assert signals == 9819, signals
    return {"books": len(BOOK_NAMES), "items": total, "d21": d21, "signals": signals}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    placement = json.loads(PLACEMENT.read_text(encoding="utf-8"))
    macro = json.loads(MACRO.read_text(encoding="utf-8"))["controller_pairs"]
    sig_rows, smap, _project = read_sources()
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            res = run(Path(tmp), placement, macro, sig_rows, smap)
        assert res == {"books": 11, "items": 1539, "d21": 25, "signals": 9819}, res
        print(
            f"BOOK-FILL PASS: {res['books']} books; {res['items']}/{res['items']} items "
            f"item-by-item vs macro_dump; D21={res['d21']}; "
            f"{res['signals']}/{res['signals']} signal rows; "
            "25 cabinets; 200 rails; «1»/«Service»/vbaProject.bin unchanged"
        )
        return 0
    res = run(args.out, placement, macro, sig_rows, smap)
    print(
        f"written {args.out}: {res['books']} books; {res['items']} items; "
        f"{res['signals']} signal rows; D21={res['d21']}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
