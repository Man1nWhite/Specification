#!/usr/bin/env python3
"""Импорт сохранённого вывода макроса IO в раздел placement проекта.

Вход:  acceptance/data/macro_dump.json (реальный finished job, 11 книг).
Выход: project/placement.json (раздел общего файла проекта, status=derived).

Команда проверки (T2):
    python3 tools/import_macro_dump.py --check
"""

from __future__ import annotations

import argparse
import collections
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DUMP = ROOT / "acceptance" / "data" / "macro_dump.json"
PROJECT = ROOT / "project" / "anonymised-project.json"
OUT = ROOT / "project" / "placement.json"

REQUIRED_GROUP_KEYS = (
    "dialog",
    "saved_D21",
    "used_cabinets",
    "cabinet_count",
    "rail_count",
    "controller_count",
    "total_items",
    "rail_length_mm",
    "free_fraction",
    "items_per_cabinet",
    "items",
    "rails",
)
REQUIRED_ITEM_KEYS = (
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
EXPECTED = {
    "books": 11,
    "cabinets": 25,
    "rails": 200,
    "items": 1539,
    "KP-1": {"1": 92, "2": 98, "3": 37},
    "first_item": ("PS.4/24", 1, 1, "F", 1, 1125.0),
}


def check_groups(groups: dict) -> dict:
    assert len(groups) == EXPECTED["books"], (
        f"ожидалось {EXPECTED['books']} книг, получено {len(groups)}"
    )
    cabinets = rails = items = 0
    for name, g in groups.items():
        assert all(k in g for k in REQUIRED_GROUP_KEYS), (
            f"{name}: нет обязательных полей"
        )
        assert g["saved_D21"] == g["used_cabinets"], (
            f"{name}: сохранённое D21 != used_cabinets"
        )
        assert (
            g["dialog"] == f"Готово!\r\nШкафов задействовано: {g['used_cabinets']}"
        ), f"{name}: диалог"
        assert len(g["items"]) == g["total_items"], f"{name}: total_items"
        assert len(g["rails"]) == g["rail_count"], f"{name}: rail_count"
        assert set(map(int, g["items_per_cabinet"])) == set(
            range(1, g["used_cabinets"] + 1)
        ), name
        cnt = collections.Counter(i["cabinet"] for i in g["items"])
        assert dict(sorted(cnt.items())) == {
            int(c): n for c, n in g["items_per_cabinet"].items()
        }, name
        for it in g["items"]:
            assert all(k in it for k in REQUIRED_ITEM_KEYS), (name, it)
            assert (
                it["item"]
                and it["cabinet"] >= 1
                and it["rail"] >= 1
                and it["position_mm"] >= 0
            ), (name, it)
        cabinets += g["used_cabinets"]
        rails += g["rail_count"]
        items += g["total_items"]
    assert cabinets == EXPECTED["cabinets"], cabinets
    assert rails == EXPECTED["rails"], rails
    assert items == EXPECTED["items"], items
    kp1 = groups["KP-1"]
    assert kp1["items_per_cabinet"] == EXPECTED["KP-1"], "KP-1: распределение по шкафам"
    it = kp1["items"][0]
    got = (
        it["item"],
        it["cabinet"],
        it["rail"],
        it["side"],
        it["side_index"],
        it["position_mm"],
    )
    assert got == EXPECTED["first_item"], f"KP-1 item#1: {got}"
    return {"books": len(groups), "cabinets": cabinets, "rails": rails, "items": items}


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument(
        "--check",
        action="store_true",
        help="сверить записанный placement с проектом и фикстурой",
    )
    args = ap.parse_args(argv)
    dump = json.loads(DUMP.read_text(encoding="utf-8"))
    groups = dump["controller_pairs"]
    stats = check_groups(groups)
    placement = {
        "source": {
            "document": "acceptance/data/macro_dump.json",
            "page": None,
            "locator": "controller_pairs",
            "section": None,
        },
        "status": "derived",
        "total_items": stats["items"],
        "controller_pairs": groups,
    }
    if args.check:
        assert OUT.is_file(), (
            f"нет {OUT} — запустите python3 tools/import_macro_dump.py"
        )
        written = json.loads(OUT.read_text(encoding="utf-8"))
        assert written == placement, f"{OUT} расходится с macro_dump.json"
        example = json.loads(PROJECT.read_text(encoding="utf-8"))
        assert example["placement"] == placement, (
            "project/anonymised-project.json: расхождение placement"
        )
        first = groups["KP-1"]["items"][0]
        print(
            "OK 11 books / 25 cabinets / 1539 items; saved D21 == used_cabinets; "
            f"KP-1 92/98/37; item#1 {first['item']} cab{first['cabinet']} "
            f"rail {first['side']}/{first['side_index']} pos {first['position_mm']:.2f} mm"
        )
        return 0
    OUT.write_text(
        json.dumps(placement, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    print(
        f"written {OUT.relative_to(ROOT)}: {stats['books']} books / "
        f"{stats['cabinets']} cabinets / {stats['items']} items"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
