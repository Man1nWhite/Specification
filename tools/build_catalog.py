#!/usr/bin/env python3
"""Канонический каталог Service + PriceBook_PLC и отчёт расхождений (T5).

Вход:  acceptance/data/catalog_diff.json (полный внешний join по артикулу),
       project/anonymised-project.json (catalog.articles).
Выход: project/catalog.json; описания не «чинятся» молча, расхождения
       сохраняются списками only_service / only_pricebook / described_differently.

Команда:
    python3 tools/build_catalog.py --check
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DIFF = ROOT / "acceptance" / "data" / "catalog_diff.json"
PROJECT = ROOT / "project" / "anonymised-project.json"
OUT = ROOT / "project" / "catalog.json"

EXPECTED = {
    "service_distinct_exact": 95,
    "pricebook_rows": 75,
    "exact_shared": 36,
    "exact_only_service": 59,
    "exact_only_pricebook": 39,
    "exact_described_differently": 34,
    "backtick_articles": 27,
    "normalized_only_service": 59,
    "normalized_only_pricebook": 12,
    "normalized_described_differently": 35,
    "key_diff": "АРКС.СРВ.1.lc.10k",
    "missing_in_pricebook": "АРКС400.AIO.3.12/0.CLU2",
}


def build(diff: dict, project: dict) -> dict:
    exact = diff["exact_join"]
    assert diff["service_distinct_exact"] == EXPECTED["service_distinct_exact"]
    assert diff["pricebook_rows"] == EXPECTED["pricebook_rows"]
    assert exact["shared"] == EXPECTED["exact_shared"]
    assert len(exact["only_service"]) == EXPECTED["exact_only_service"]
    assert len(exact["only_pricebook"]) == EXPECTED["exact_only_pricebook"]
    assert (
        len(exact["described_differently"]) == EXPECTED["exact_described_differently"]
    )
    assert len(diff["backtick_articles"]) == EXPECTED["backtick_articles"]
    assert len(diff["only_service"]) == EXPECTED["normalized_only_service"]
    assert len(diff["only_pricebook"]) == EXPECTED["normalized_only_pricebook"]
    assert (
        len(diff["described_differently"])
        == EXPECTED["normalized_described_differently"]
    )
    assert EXPECTED["missing_in_pricebook"] in exact["only_service"]
    assert EXPECTED["key_diff"] in {x["article"] for x in diff["described_differently"]}

    articles = project["catalog"]["articles"]
    canonical = {}
    for entry in articles:
        key = str(entry["article"]).rstrip("`")
        canonical[key] = {
            "article": key,
            "raw_articles": sorted(
                {str(entry["article"])}
                | {
                    str(e["article"])
                    for e in articles
                    if str(e["article"]).rstrip("`") == key
                }
            ),
            "service": entry["service"],
            "pricebook": entry["pricebook"],
            "in_service": bool(entry["service"]),
            "in_pricebook": bool(entry["pricebook"]),
            "status": "stated" if entry["pricebook"] else "ask_customer",
        }
    return {
        "source": {
            "document": "acceptance/data/catalog_diff.json",
            "page": None,
            "locator": "Service!E ↔ PriceBook_PLC!B",
            "section": None,
        },
        "status": "derived",
        "join_key": diff["join_key"],
        "canonical_articles": list(canonical.values()),
        "exact_join": {
            "shared": exact["shared"],
            "only_service": exact["only_service"],
            "only_pricebook": exact["only_pricebook"],
            "described_differently": exact["described_differently"],
        },
        "normalized_join": {
            "only_service": diff["only_service"],
            "only_pricebook": diff["only_pricebook"],
            "described_differently": [
                x["article"] for x in diff["described_differently"]
            ],
            "backtick_articles": diff["backtick_articles"],
        },
        "unresolved": [EXPECTED["key_diff"], EXPECTED["missing_in_pricebook"]],
        "owner_decisions": {
            "edit_rights": "PriceBook_PLC и Service правит только владелец (D6); расхождения не чинятся молча",
            "АРКС400.AIO.3.12/0.CLU2": "будет добавлен владельцем позже; цена пока неизвестна (D6)",
            "АРКС.СРВ.1.lc.10k": "25 000 тегов — каноническое значение по D6",
            "АРКС.СРВ.1.w/l.320k": "320 000 — каноническое значение по D6",
        },
    }


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    diff = json.loads(DIFF.read_text(encoding="utf-8"))
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    cat = build(diff, project)
    if args.check:
        assert OUT.is_file(), f"нет {OUT} — запустите python3 tools/build_catalog.py"
        assert json.loads(OUT.read_text(encoding="utf-8")) == cat, (
            f"{OUT} расходится с join"
        )
        print(
            "TASK 5 PASS: Service 95 / PriceBook 75; exact join 36 shared, "
            "59+39 missing, 34 desc diff; 27 backtick; 35 normalized desc diff"
        )
        return 0
    OUT.write_text(
        json.dumps(cat, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    print(
        f"written {OUT.relative_to(ROOT)}: {len(cat['canonical_articles'])} canonical articles / "
        f"{len(cat['exact_join']['only_service'])}+{len(cat['exact_join']['only_pricebook'])} exact missing"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
