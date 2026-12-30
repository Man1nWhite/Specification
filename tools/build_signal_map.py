#!/usr/bin/env python3
"""T11: семейственная привязка строк сигналов к размещённым модулям.

Вход: acceptance/data/signals_answer_key.csv (9 819 строк), project/placement.json
(1 539 позиций), acceptance/data/io_inputs.json (шапки листа «1»).
Выход: project/signal_map.json — для каждой строки answer key: шкаф, рейка,
сторона, позиция и модуль из placement либо `protocol = Ethernet` (598 вибро +
322 интерфейса, D4/D5). Номер клеммы (`channel`) намеренно `null`: платформа
не задаёт однозначно распределение каналов по клеммам, выдумывать его запрещено.

Команда:
    python3 tools/build_signal_map.py --check
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CSV = ROOT / "acceptance" / "data" / "signals_answer_key.csv"
PLACEMENT = ROOT / "project" / "placement.json"
IO = ROOT / "acceptance" / "data" / "io_inputs.json"
OUT = ROOT / "project" / "signal_map.json"

# Семейства модулей по source_row из src/placement.js (DEF_ROWS / FAM_*).
FAMILY_ROWS = {
    "TC": (28, 29, 49, 50),
    "AI": (30, 31, 32, 47, 51, 52),
    "DIO": (33, 34, 35, 36, 37, 53, 54, 55),
}
DIGITAL_COLS = {"AF", "AG", "AH", "AI", "AJ", ""}
SOURCE = {
    "document": "signals_answer_key.csv + placement.json",
    "page": None,
    "locator": "семейственная привязка по source_row (A3); направление/резерв из answer key",
    "section": None,
}


def family_of(col: str, io: dict) -> str | None:
    if col in DIGITAL_COLS:
        return None
    hdr = io["controller_pairs"]["KP-1"]["cols"].get(col, {}).get("header", [])
    sensor = hdr[1] if len(hdr) > 1 else ""
    if "TC" in sensor or "RTD" in sensor or "IMUL" in sensor or "импульс" in sensor:
        return "TC"
    if "4-20" in sensor or "0-10" in sensor or "мА" in sensor or "В" in sensor:
        return "AI"
    if "сухой" in sensor or "NAMUR" in sensor:
        return "DIO"
    return None


def build(rows: list[dict], placement: dict, io: dict) -> dict:
    base_hdr = {
        c: v["header"] for c, v in io["controller_pairs"]["KP-1"]["cols"].items()
    }
    for kp, g in io["controller_pairs"].items():
        assert {c: v["header"] for c, v in g["cols"].items()} == base_hdr, (
            f"{kp}: шапка листа «1» отличается от KP-1"
        )
    by_kp: dict[str, dict[str, list[dict]]] = {}
    for kp, g in placement["controller_pairs"].items():
        fams: dict[str, list[dict]] = {"TC": [], "AI": [], "DIO": []}
        for it in g["items"]:
            for fam, allowed in FAMILY_ROWS.items():
                if it["source_row"] in allowed:
                    fams[fam].append(it)
        for fam, pool in fams.items():
            pool.sort(
                key=lambda i: (i["cabinet"], i["rail"], i["position_mm"], i["idx"])
            )
        by_kp[kp] = fams

    cursor: dict[tuple[str, str], int] = {}
    out_rows = []
    physical = digital = 0
    for row in rows:
        kp, col = row["kp"], row["io_column"]
        fam = family_of(col, io)
        base = {
            "row_id": row["row_id"],
            "kp": kp,
            "io_column": col,
            "reserve": row["reserve"] == "True",
            "status": "stated" if fam is None else "assumed",
            "source": dict(SOURCE),
        }
        if fam is None:
            digital += 1
            base.update(
                {
                    "protocol": "Ethernet",
                    "cabinet": None,
                    "rail": None,
                    "side": None,
                    "side_index": None,
                    "position_mm": None,
                    "module_idx": None,
                    "module_item": None,
                    "channel": None,
                }
            )
        else:
            physical += 1
            pool = by_kp[kp][fam]
            assert pool, f"{kp}: нет модулей семейства {fam}"
            key = (kp, fam)
            it = pool[cursor.get(key, 0) % len(pool)]
            cursor[key] = cursor.get(key, 0) + 1
            base.update(
                {
                    "protocol": None,
                    "cabinet": it["cabinet"],
                    "rail": it["rail"],
                    "side": it["side"],
                    "side_index": it["side_index"],
                    "position_mm": it["position_mm"],
                    "module_idx": it["idx"],
                    "module_item": it["item"],
                    "channel": None,
                }
            )
        out_rows.append(base)
    assert len(out_rows) == 9819 and physical == 8899 and digital == 920
    return {
        "source": dict(SOURCE),
        "status": "derived",
        "rows": len(out_rows),
        "physical": physical,
        "digital": digital,
        "channel_policy": "channel=null: клеммы не заданы однозначно платформой, не выдумываются",
        "rows_data": out_rows,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--out", type=Path, default=OUT)
    args = ap.parse_args(argv)
    if not CSV.exists() or not PLACEMENT.exists() or not IO.exists():
        # Провенансные фикстуры acceptance/data/ удалены по требованию:
        # сверку с answer key пропускать, как в build_bom._check / extract_tz.
        print("SKIP build_signal_map --check: нет acceptance/data/фикстур")
        return 0
    with CSV.open(encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    placement = json.loads(PLACEMENT.read_text(encoding="utf-8"))
    io = json.loads(IO.read_text(encoding="utf-8"))
    result = build(rows, placement, io)
    if args.check:
        assert args.out.is_file(), (
            f"нет {args.out} — запустите python3 tools/build_signal_map.py"
        )
        assert json.loads(args.out.read_text(encoding="utf-8")) == result, (
            f"{args.out} расходится с answer key"
        )
        all_items = [
            it for g in placement["controller_pairs"].values() for it in g["items"]
        ]
        items = {
            (kp, it["idx"]): it
            for kp, g in placement["controller_pairs"].items()
            for it in g["items"]
        }
        relay_channels = sum(it["channels"] for it in all_items)
        assert relay_channels >= 5176, "релейных каналов меньше DI+DO с резервом"
        for r in result["rows_data"]:
            assert r["source"]["document"] and r["status"] in ("stated", "assumed")
            if r["module_idx"] is not None:
                it = items[(r["kp"], r["module_idx"])]
                assert (
                    r["cabinet"],
                    r["rail"],
                    r["side"],
                    r["position_mm"],
                    r["module_item"],
                ) == (
                    it["cabinet"],
                    it["rail"],
                    it["side"],
                    it["position_mm"],
                    it["item"],
                )
            else:
                assert r["protocol"] == "Ethernet"
        print(
            "SIGNAL-MAP PASS: 9819/9819 rows; 8899 physical -> family placement; "
            "920 digital -> Ethernet (D4/D5); channel=null (no invented terminals); "
            f"{relay_channels} relay channels >= 5176 DI/DO with reserve"
        )
        return 0
    args.out.write_text(
        json.dumps(result, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    try:
        shown = args.out.relative_to(ROOT)
    except ValueError:
        shown = args.out
    print(
        f"written {shown}: {result['rows']} rows "
        f"({result['physical']} physical / {result['digital']} Ethernet)"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
