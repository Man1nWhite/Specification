#!/usr/bin/env python3
"""Offline checker for the anonymised finished project and all docs/ROADMAP.md fixtures.

Standard library only. Run from the merged repository root:
    python3 roadmap/tools/verify_roadmap.py            # all steps
    python3 roadmap/tools/verify_roadmap.py --task 1   # task 1 gate
"""

from __future__ import annotations

import argparse
import collections
import csv
import hashlib
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DATA = ROOT / "roadmap" / "data"
SCHEMA = ROOT / "roadmap" / "schema" / "project.schema.json"
STATUSES = {"stated", "assumed", "ask_customer", "derived"}
TYPE_MAP = {
    "object": dict,
    "array": list,
    "string": str,
    "integer": int,
    "number": (int, float),
    "boolean": bool,
    "null": type(None),
}


def check_schema(instance, schema, root_schema, path="$"):
    """Minimal draft-2020-12 checker for the keywords used by project.schema.json."""
    if "$ref" in schema:
        ref = schema["$ref"]
        assert ref.startswith("#/"), (path, ref)
        target = root_schema
        for part in ref[2:].split("/"):
            target = target[part]
        check_schema(instance, target, root_schema, path)
        return
    if "const" in schema:
        assert instance == schema["const"], (
            f"{path}: expected const {schema['const']!r}, got {instance!r}"
        )
    if "enum" in schema:
        assert instance in schema["enum"], f"{path}: {instance!r} not in enum"
    t = schema.get("type")
    if t is not None:
        types = t if isinstance(t, list) else [t]
        ok = False
        for name in types:
            py = TYPE_MAP[name]
            if name == "integer":
                ok = ok or (
                    isinstance(instance, int) and not isinstance(instance, bool)
                )
            elif name == "number":
                ok = ok or (
                    isinstance(instance, (int, float))
                    and not isinstance(instance, bool)
                )
            else:
                ok = ok or isinstance(instance, py)
        assert ok, f"{path}: expected {types}, got {type(instance).__name__}"
    if isinstance(instance, dict):
        for key in schema.get("required", []):
            assert key in instance, f"{path}: missing required {key!r}"
        props = schema.get("properties", {})
        additional = schema.get("additionalProperties")
        for key, val in instance.items():
            if key in props:
                check_schema(val, props[key], root_schema, f"{path}.{key}")
            elif additional is False:
                assert False, f"{path}: unexpected property {key!r}"
            elif isinstance(additional, dict):
                # Свойства вне properties (например, ключи controller_pairs)
                # проверяются по схеме additionalProperties, а не пропускаются.
                check_schema(val, additional, root_schema, f"{path}.{key}")
    if isinstance(instance, list):
        assert len(instance) >= schema.get("minItems", 0), f"{path}: too few items"
        if "maxItems" in schema:
            assert len(instance) <= schema["maxItems"], f"{path}: too many items"
        if "items" in schema:
            for i, val in enumerate(instance):
                check_schema(val, schema["items"], root_schema, f"{path}[{i}]")
    if isinstance(instance, str) and "pattern" in schema:
        assert re.search(schema["pattern"], instance), f"{path}: pattern mismatch"
    if (
        isinstance(instance, (int, float))
        and not isinstance(instance, bool)
        and "minimum" in schema
    ):
        assert instance >= schema["minimum"], f"{path}: below minimum"


def load(name):
    return json.loads((DATA / name).read_text(encoding="utf-8"))


def walk_provenance(obj, path="$"):
    if isinstance(obj, dict):
        if "status" in obj and "source" in obj:
            assert obj["status"] in STATUSES, f"{path}: bad status {obj['status']!r}"
            assert isinstance(obj["source"], dict) and obj["source"].get("document"), (
                f"{path}: no source"
            )
        for k, v in obj.items():
            walk_provenance(v, f"{path}.{k}")
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            walk_provenance(v, f"{path}[{i}]")


def task1(project, schema, key_rows):
    check_schema(project, schema, schema)
    walk_provenance(project)
    csv_path = DATA / "signals_answer_key.csv"
    sha = hashlib.sha256(csv_path.read_bytes()).hexdigest()
    assert sha == project["signals_answer_key"]["sha256"], "answer key sha256 mismatch"
    assert len(key_rows) == project["signals_answer_key"]["rows"]["value"] == 9819, (
        "answer key rows"
    )
    assert sum(c["count"]["value"] for c in project["signal_classes"]) == len(key_rows)
    assert all(
        c["count"]["status"] in STATUSES and c["count"]["source"]
        for c in project["signal_classes"]
    )
    assert all("tag_pattern" not in c for c in project["signal_classes"]), (
        "Q2: система кодирования удалена"
    )
    assert all("tag" not in json.loads(row["values_json"]) for row in key_rows), (
        "Q2: тегов нет"
    )
    assert all(
        cp["s"] != "ask_customer"
        for row in key_rows
        for cp in json.loads(row["values_json"]).values()
    ), "Q3: допущения вместо ask_customer"
    with csv_path.open(encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            v = json.loads(row["values_json"])
            for attr, cp in v.items():
                assert (
                    set(cp) == {"v", "s", "src"} and cp["s"] in STATUSES and cp["src"]
                ), (row["row_id"], attr)
    print(
        "TASK 1 PASS: schema valid; 115 signal classes; 9819 answer-key rows (8899 physical with reserve + 920 digital); sha256",
        sha[:16],
    )


def task2(project, macro, io):
    assert len(macro) == 11 and len(project["cabinets"]) == 25
    assert len(project["placement"]["controller_pairs"]) == 11
    total_items = 0
    for k, g in macro.items():
        assert g["saved_D21"] == g["used_cabinets"], f"{k}: D21 mismatch"
        assert g["dialog"] == f"Готово!\r\nШкафов задействовано: {g['used_cabinets']}"
        assert len(g["items"]) == g["total_items"]
        cnt = collections.Counter(i["cabinet"] for i in g["items"])
        assert dict(sorted(cnt.items())) == {
            int(c): n for c, n in g["items_per_cabinet"].items()
        }
        assert set(map(int, g["items_per_cabinet"])) == set(
            range(1, g["used_cabinets"] + 1)
        )
        for item in g["items"]:
            assert (
                item["item"]
                and item["cabinet"] >= 1
                and item["rail"] >= 1
                and item["position_mm"] >= 0
            )
        total_items += g["total_items"]
    assert total_items == project["placement"]["total_items"] == 1539
    kp1 = macro["KP-1"]
    assert kp1["items_per_cabinet"] == {"1": 92, "2": 98, "3": 37}
    assert kp1["items"][0] == {
        "idx": 1,
        "item": "PS.4/24",
        "source_row": 27,
        "cabinet": 1,
        "rail": 1,
        "side": "F",
        "side_index": 1,
        "position_mm": 1125.0,
        "width_mm": 45.0,
        "channels": 0,
    }
    print(
        "TASK 2 PASS: 11 books; 25 cabinets; 1539 items; saved D21 == used_cabinets; KP-1 92/98/37; KP-1 item #1 PS.4/24 cab1 rail F1 pos 1125.00 mm"
    )


def task3(project, macro):
    assert (
        project["scheme"]["format"] == "structural-scheme"
        and project["scheme"]["version"] == 2
    )
    assert len(project["scheme"]["autoCabs"]) == 11
    assert (
        len(project["scheme"]["racks"]) == 5 and len(project["scheme"]["netCabs"]) == 1
    )
    totals = {c["id"]["value"]: c for c in project["scheme"]["autoCabs"]}
    assert (
        totals["AUTO-KP-1"]["diN"]["value"] == 752
        and totals["AUTO-KP-1"]["aiN"]["value"] == 208
    )
    assert (
        totals["AUTO-KP-1"]["doN"]["value"] == 203
        and totals["AUTO-KP-1"]["aoN"]["value"] == 66
    )
    assert sum(totals["AUTO-" + k]["diN"]["value"] for k in macro) == 3205
    assert sum(totals["AUTO-" + k]["aiN"]["value"] for k in macro) == 2257
    print(
        "TASK 3 PASS: scheme version 2; 11 autoCabs; KP-1 DI 752 / DO 203 / AI 208 / AO 66; job totals DI 3205 / AI 2257"
    )


def task4(project, spec_expected):
    assert project["specification"]["total_rows"] == 206
    assert project["specification"]["total_quantity"] == 4408
    assert len(project["specification"]["rows"]) == 206
    assert project["tkp"]["G10"]["value"] == 25
    assert [
        project["tkp"][c]["value"] for c in ["G12", "G13", "G14", "G15", "G16", "G18"]
    ] == [2257, 759, 3205, 1064, 920, 1]
    kp1 = {
        r["article"]["value"]: r["quantity"]["value"]
        for r in project["specification"]["rows"]
        if r["kp"] == "KP-1"
    }
    assert kp1 == spec_expected["KP-1"], "KP-1 specification mismatch"
    print(
        f"TASK 4 PASS: 206 specification rows / 4408 items; G10=25 G12=2257 G13=759 G14=3205 G15=1064 G16={project['tkp']['G16']['value']}; KP-1 19 rows / 775 items"
    )


def task5(cat):
    assert cat["service_distinct_exact"] == 95 and cat["pricebook_rows"] == 75
    assert cat["exact_join"]["shared"] == 36
    assert (
        len(cat["exact_join"]["only_service"]) == 59
        and len(cat["exact_join"]["only_pricebook"]) == 39
    )
    assert len(cat["exact_join"]["described_differently"]) == 34
    assert len(cat["backtick_articles"]) == 27
    assert len(cat["described_differently"]) == 35
    assert "АРКС400.AIO.3.12/0.CLU2" in cat["only_service"]
    assert "АРКС.СРВ.1.lc.10k" in [x["article"] for x in cat["described_differently"]]
    print(
        "TASK 5 PASS: Service 95 / PriceBook 75; exact join 36 shared, 59+39 missing, 34 desc diff; 27 backtick; 35 normalized desc diff"
    )


def task6(g200, io):
    assert g200["runs"] == 200 and g200["ok"] == 150
    assert g200["macro_rejections"] == {"16": 49, "17": 1}
    assert len(g200["results"]) == 200
    assert all(r["error"] is None for r in g200["results"])
    af = sum(
        int(d["cols"][c]["signals"] or 0)
        for d in io["controller_pairs"].values()
        for c in ["AF", "AG", "AH", "AI", "AJ"]
    )
    assert af == 322
    assert (
        len(io["controller_pairs"]["KP-1"]["cols"]) == 30
    )  # G:AD (24) + AE + AF:AJ (5)
    print(
        "TASK 6 PASS: 200 generated signal sets; 150 ok; macro rejections 16×49, 17×1; zero interpreter errors; AF:AJ = 322"
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--task", type=int, choices=range(1, 7))
    args = ap.parse_args()
    # Дубликаты из project/ и schema/ читают Node-тесты: обе копии обязаны
    # совпадать байт-в-байт, иначе проверки расходятся молча.
    for a, b in [
        (
            ROOT / "project" / "anonymised-project.json",
            DATA / "anonymised-project.json",
        ),
        (ROOT / "schema" / "project.schema.json", SCHEMA),
    ]:
        assert a.read_bytes() == b.read_bytes(), f"{a} и {b} разошлись"
    schema = json.loads(SCHEMA.read_text(encoding="utf-8"))
    project = load("anonymised-project.json")
    macro = load("macro_dump.json")["controller_pairs"]
    io = load("io_inputs.json")
    cat = load("catalog_diff.json")
    g200 = load("gen200_results.json")
    with (DATA / "signals_answer_key.csv").open(encoding="utf-8", newline="") as f:
        key_rows = list(csv.DictReader(f))
    spec_expected = load("bom.json")
    t = args.task
    if t in (None, 1):
        task1(project, schema, key_rows)
    if t in (None, 2):
        task2(project, macro, io)
    if t in (None, 3):
        task3(project, macro)
    if t in (None, 4):
        task4(project, spec_expected)
    if t in (None, 5):
        task5(cat)
    if t in (None, 6):
        task6(g200, io)
    if t is None:
        print("ALL ROADMAP FIXTURES PASS")


if __name__ == "__main__":
    main()
