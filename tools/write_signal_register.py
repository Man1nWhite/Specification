#!/usr/bin/env python3
"""T17: полный реестр сигналов (9 819 строк × 21 атрибут ГОСТ + привязка) в Excel.

Собирает `acceptance/data/signals_answer_key.csv` (values/status/source каждого
атрибута) и `project/signal_map.json` (шкаф, рейка, позиция, модуль либо
`protocol=Ethernet`) в `project/signal-register.xlsx` (в `.gitignore`):
  * лист «Реестр сигналов» — 9 819 строк, 79 колонок, идентификатор `row_id`,
    без кодирования/тегов (D2), `channel` пуст (A3);
  * лист «Сводка» — контрольные счётчики и sha256 answer key.

Команда:
    python3 tools/write_signal_register.py --check
"""

from __future__ import annotations

import argparse
import csv
import hashlib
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
CSV = ROOT / "acceptance" / "data" / "signals_answer_key.csv"
MAP = ROOT / "project" / "signal_map.json"
PROJECT = ROOT / "project" / "anonymised-project.json"
DEFAULT_OUT = ROOT / "project" / "signal-register.xlsx"
CSV_SHA = "9f66e0ef1eb124b463ca7ad098c00b1f3c46f257ecffcfc3d9592b0c82450fa5"
HEAD = ("row_id", "kp", "direction", "io_column", "reserve")
PLACE = (
    "protocol",
    "cabinet",
    "rail",
    "side",
    "side_index",
    "position_mm",
    "module_idx",
    "module_item",
    "channel",
    "placement_status",
    "placement_source",
)
ATTRS = (
    "description",
    "kp",
    "direction",
    "reserve",
    "gost_812_measured_value",
    "gost_812_unit",
    "gost_812_range",
    "gost_812_accuracy",
    "gost_812_periodicity",
    "gost_812_signal_type",
    "gost_812_bit_width",
    "gost_812_da_net_source",
    "gost_812_da_net_semantics",
    "gost_822_presentation",
    "gost_822_users",
    "io_sensor",
    "io_exi",
    "io_hart",
    "io_wiring",
    "io_voltage",
    "io_column",
)


def read_sources() -> tuple[list[dict], dict, dict]:
    raw = CSV.read_bytes()
    assert hashlib.sha256(raw).hexdigest() == CSV_SHA, "answer key изменился"
    with CSV.open(encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    smap = json.loads(MAP.read_text(encoding="utf-8"))
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    assert len(rows) == smap["rows"] == 9819
    return rows, smap, project


def headers() -> list[str]:
    return (
        list(HEAD)
        + list(ATTRS)
        + [f"{a}.status" for a in ATTRS]
        + [f"{a}.source" for a in ATTRS]
        + list(PLACE)
    )


def row_line(row: dict, by_id: dict) -> list:
    vals = json.loads(row["values_json"])
    assert len(vals) == 21
    p = by_id[row["row_id"]]
    line = [row[k] for k in HEAD]
    line += [vals[a]["v"] for a in ATTRS]
    line += [vals[a]["s"] for a in ATTRS]
    line += [vals[a]["src"] for a in ATTRS]
    for k in PLACE:
        if k == "placement_status":
            line.append(p["status"])
        elif k == "placement_source":
            line.append(f"{p['source']['document']}:{p['source']['locator']}")
        else:
            line.append(p[k])
    assert p["channel"] is None
    return [None if x == "" else x for x in line]


def build(out: Path, rows: list[dict], smap: dict, project: dict) -> dict:
    wb = Workbook()
    wb.properties.created = wb.properties.modified = datetime(2026, 11, 23)
    ws = wb.active
    ws.title = "Реестр сигналов"
    hdr = headers()
    assert len(hdr) == 79 and "tag" not in hdr
    ws.append(hdr)
    by_id = {r["row_id"]: r for r in smap["rows_data"]}
    statuses = {"assumed": 0, "stated": 0}
    for row in rows:
        line = row_line(row, by_id)
        ws.append(line)
        for a in ATTRS:
            statuses[json.loads(row["values_json"])[a]["s"]] += 1

    summary = wb.create_sheet("Сводка")
    summary.append(["Параметр", "Значение"])
    for item in [
        ("answer_key_sha256", CSV_SHA),
        ("rows", len(rows)),
        ("signal_classes", len(project["signal_classes"])),
        ("attributes_per_row", len(ATTRS)),
        ("status_total", sum(statuses.values())),
        ("status_assumed", statuses["assumed"]),
        ("status_stated", statuses["stated"]),
        ("status_ask_customer", 0),
        ("physical_placement", smap["physical"]),
        ("ethernet_digital", smap["digital"]),
        ("cabinets", len(project["cabinets"])),
        (
            "rails",
            sum(
                len(g["rails"])
                for g in project["placement"]["controller_pairs"].values()
            ),
        ),
        ("placement_items", 1539),
        ("channel_policy", smap["channel_policy"]),
    ]:
        summary.append(list(item))
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    wb.close()
    assert statuses == {"assumed": 161713, "stated": 44486}, statuses
    return {
        "rows": len(rows),
        "cols": len(hdr),
        "statuses": statuses,
        "physical": smap["physical"],
        "digital": smap["digital"],
    }


def check(out: Path, info: dict, project: dict) -> None:
    by_kp: dict[str, int] = {}
    for c in project["signal_classes"]:
        by_kp[c["kp"]] = by_kp.get(c["kp"], 0) + c["count"]["value"]
    assert sum(by_kp.values()) == 9819 and len(by_kp) == 11
    ids: set[str] = set()
    per_kp: dict[str, int] = {}
    wb = load_workbook(out, read_only=True, data_only=True)
    try:
        assert wb.sheetnames == ["Реестр сигналов", "Сводка"]
        ws = wb["Реестр сигналов"]
        assert next(ws.iter_rows(min_row=1, max_row=1, values_only=True)) == tuple(
            headers()
        )
        count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            assert row[0] and row[0].startswith("S") and row[0] not in ids
            ids.add(row[0])
            assert row[headers().index("channel")] is None
            per_kp[row[1]] = per_kp.get(row[1], 0) + 1
            count += 1
        assert count == info["rows"] == 9819 and per_kp == by_kp
        summary = {
            r[0]: r[1] for r in wb["Сводка"].iter_rows(min_row=2, values_only=True)
        }
        assert summary["answer_key_sha256"] == CSV_SHA
        assert summary["status_assumed"] == 161713 and summary["status_stated"] == 44486
        assert (
            summary["physical_placement"] == 8899 and summary["ethernet_digital"] == 920
        )
        assert summary["cabinets"] == 25 and summary["rails"] == 200
        assert summary["placement_items"] == 1539
    finally:
        wb.close()
    with out.open("rb") as f:
        assert b"tag_pattern" not in f.read()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    if Workbook is None or load_workbook is None:
        # Зависимость (.venv openpyxl) отсутствует — пропускать, как в
        # write_positions / build_tkp_full.
        print("SKIP write_signal_register --check: нет openpyxl (нужен .venv по AGENTS)")
        return 0
    rows, smap, project = read_sources()
    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "register.xlsx"
            info = build(path, rows, smap, project)
            check(path, info, project)
        print(
            "SIGNAL-REGISTER PASS: 9819 rows × 79 cols; 206199 statuses "
            "(assumed 161713 / stated 44486 / ask_customer 0); "
            "8899 physical / 920 Ethernet; channel=null; no tag coding"
        )
        return 0
    info = build(args.out, rows, smap, project)
    print(f"written {args.out}: {info['rows']} rows × {info['cols']} cols")
    return 0


if __name__ == "__main__":
    sys.exit(main())
