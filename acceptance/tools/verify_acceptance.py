#!/usr/bin/env python3
"""Offline checker for the anonymised project and acceptance fixtures.

Standard library only. Validates internal consistency (invariants), not
hardcoded job numbers, so it works with any dataset.

Run from the merged repository root:
    python3 acceptance/tools/verify_acceptance.py                    # all steps
    python3 acceptance/tools/verify_acceptance.py --task 1          # task 1 gate
    python3 acceptance/tools/verify_acceptance.py --data /path/to/data  # custom data dir

The data directory must contain the fixture files the tasks read:
anonymised-project.json, macro_dump.json, io_inputs.json, catalog_diff.json,
gen200_results.json, bom.json, signals_answer_key.csv.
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
DEFAULT_DATA = ROOT / "acceptance" / "data"
SCHEMA = ROOT / "acceptance" / "schema" / "project.schema.json"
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


def walk_provenance(obj, path="$"):
    """Every {status, source} triple must carry a valid status and a source."""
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


def load(data: Path, name: str):
    return json.loads((data / name).read_text(encoding="utf-8"))


def task1(project, schema, key_rows, csv_path):
    """Schema validity, provenance, and answer-key consistency."""
    check_schema(project, schema, schema)
    walk_provenance(project)
    sha = hashlib.sha256(csv_path.read_bytes()).hexdigest()
    assert sha == project["signals_answer_key"]["sha256"], "answer key sha256 mismatch"
    n = len(key_rows)
    assert n == project["signals_answer_key"]["rows"]["value"], (
        f"answer key rows: csv has {n}, project records "
        f"{project['signals_answer_key']['rows']['value']}"
    )
    assert sum(c["count"]["value"] for c in project["signal_classes"]) == n, (
        "signal class counts do not sum to answer key rows"
    )
    assert all(
        c["count"]["status"] in STATUSES and c["count"]["source"]
        for c in project["signal_classes"]
    )
    # Q2: система кодирования (tag/tag_pattern) удалена.
    assert all("tag_pattern" not in c for c in project["signal_classes"]), (
        "Q2: система кодирования удалена"
    )
    assert all("tag" not in json.loads(row["values_json"]) for row in key_rows), (
        "Q2: тегов нет"
    )
    # Q3: допущения, а не ask_customer.
    assert all(
        cp["s"] != "ask_customer"
        for row in key_rows
        for cp in json.loads(row["values_json"]).values()
    ), "Q3: допущения вместо ask_customer"
    # Каждое значение — тройка {v, s, src} с валидным статусом и источником.
    with csv_path.open(encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            v = json.loads(row["values_json"])
            for attr, cp in v.items():
                assert (
                    set(cp) == {"v", "s", "src"} and cp["s"] in STATUSES and cp["src"]
                ), (row["row_id"], attr)
    print(
        f"TASK 1 PASS: schema valid; {len(project['signal_classes'])} signal classes; "
        f"{n} answer-key rows; sha256 {sha[:16]}"
    )


def task2(project, macro, io):
    """Macro dump consistency with the project placement."""
    assert len(macro) == len(project["placement"]["controller_pairs"]), (
        f"books: macro has {len(macro)}, project has "
        f"{len(project['placement']['controller_pairs'])}"
    )
    total_items = 0
    for k, g in macro.items():
        assert g["saved_D21"] == g["used_cabinets"], f"{k}: D21 mismatch"
        assert g["dialog"] == f"Готово!\r\nШкафов задействовано: {g['used_cabinets']}"
        assert len(g["items"]) == g["total_items"], f"{k}: items != total_items"
        cnt = collections.Counter(i["cabinet"] for i in g["items"])
        assert dict(sorted(cnt.items())) == {
            int(c): n for c, n in g["items_per_cabinet"].items()
        }, f"{k}: items_per_cabinet mismatch"
        assert set(map(int, g["items_per_cabinet"])) == set(
            range(1, g["used_cabinets"] + 1)
        ), f"{k}: cabinet numbering"
        for item in g["items"]:
            assert (
                item["item"]
                and item["cabinet"] >= 1
                and item["rail"] >= 1
                and item["position_mm"] >= 0
            ), f"{k}: bad item"
        total_items += g["total_items"]
    assert total_items == project["placement"]["total_items"], (
        f"total items: macro sums to {total_items}, "
        f"project records {project['placement']['total_items']}"
    )
    print(
        f"TASK 2 PASS: {len(macro)} books; {len(project['cabinets'])} cabinets; "
        f"{total_items} items; saved D21 == used_cabinets per book"
    )


def task3(project, macro):
    """Scheme structure and per-book auto-cabinet counts."""
    assert (
        project["scheme"]["format"] == "structural-scheme"
        and project["scheme"]["version"] == 2
    )
    assert len(project["scheme"]["autoCabs"]) == len(macro), (
        f"autoCabs: {len(project['scheme']['autoCabs'])} vs {len(macro)} books"
    )
    totals = {c["id"]["value"]: c for c in project["scheme"]["autoCabs"]}
    for k in macro:
        cab = totals.get(f"AUTO-{k}")
        assert cab is not None, f"missing AUTO-{k}"
        for field in ("diN", "doN", "aiN", "aoN"):
            assert field in cab, f"AUTO-{k}: missing {field}"
            assert cab[field]["status"] in STATUSES and cab[field]["source"], (
                f"AUTO-{k}.{field}: no provenance"
            )
    print(
        f"TASK 3 PASS: scheme version 2; {len(project['scheme']['autoCabs'])} autoCabs; "
        f"DI/DO/AI/AO carry provenance per book"
    )


def task4(project, spec_expected):
    """Specification totals and KP-level row matching against the BOM."""
    rows = project["specification"]["rows"]
    assert project["specification"]["total_rows"] == len(rows), (
        "total_rows != len(rows)"
    )
    assert project["specification"]["total_quantity"] == sum(
        r["quantity"]["value"] for r in rows
    ), "total_quantity != sum of rows"
    assert project["tkp"]["G10"]["value"] == len(project["cabinets"]), (
        f"G10 ({project['tkp']['G10']['value']}) != cabinet count "
        f"({len(project['cabinets'])})"
    )
    # Each KP in the BOM must match the project's spec rows for that KP.
    for kp, expected in spec_expected.items():
        actual = {
            r["article"]["value"]: r["quantity"]["value"]
            for r in rows
            if r["kp"] == kp
        }
        assert actual == expected, f"{kp} specification mismatch"
    print(
        f"TASK 4 PASS: {len(rows)} specification rows / "
        f"{project['specification']['total_quantity']} items; "
        f"G10={project['tkp']['G10']['value']}; "
        f"{len(spec_expected)} KPs match the BOM"
    )


def task5(cat):
    """Catalog join arithmetic invariants."""
    ej = cat["exact_join"]
    assert ej["shared"] + len(ej["only_service"]) == cat["service_distinct_exact"], (
        "shared + only_service != service_distinct_exact"
    )
    assert ej["shared"] + len(ej["only_pricebook"]) == cat["pricebook_rows"], (
        "shared + only_pricebook != pricebook_rows"
    )
    assert len(ej["described_differently"]) <= ej["shared"], (
        "described_differently > shared"
    )
    print(
        f"TASK 5 PASS: Service {cat['service_distinct_exact']} / "
        f"PriceBook {cat['pricebook_rows']}; join arithmetic consistent; "
        f"{len(ej['described_differently'])} described differently"
    )


def task6(g200, io):
    """Generation set invariants."""
    assert g200["runs"] == len(g200["results"]), (
        f"runs ({g200['runs']}) != results ({len(g200['results'])})"
    )
    assert all(r["error"] is None for r in g200["results"]), "non-null interpreter errors"
    rejections = sum(g200["macro_rejections"].values())
    assert g200["ok"] + rejections == g200["runs"], (
        f"ok ({g200['ok']}) + rejections ({rejections}) != runs ({g200['runs']})"
    )
    # AF:AJ Ethernet signals are summed across controller pairs.
    af = sum(
        int(d["cols"][c]["signals"] or 0)
        for d in io["controller_pairs"].values()
        for c in ["AF", "AG", "AH", "AI", "AJ"]
    )
    print(
        f"TASK 6 PASS: {g200['runs']} generated signal sets; {g200['ok']} ok; "
        f"{rejections} macro rejections; zero interpreter errors; AF:AJ = {af}"
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--task", type=int, choices=range(1, 7))
    ap.add_argument(
        "--data",
        type=Path,
        default=DEFAULT_DATA,
        help=f"data directory with fixtures (default: {DEFAULT_DATA})",
    )
    args = ap.parse_args()
    data: Path = args.data
    if not data.is_dir():
        # Провенансные фикстуры acceptance/data/ удалены по требованию:
        # сверку пропускать честно, как в build_bom._check / pipeline.
        print(f"SKIP verify_acceptance: нет data directory: {data} (фикстуры удалены)")
        return 0

    schema = json.loads(SCHEMA.read_text(encoding="utf-8"))
    project = load(data, "anonymised-project.json")
    macro = load(data, "macro_dump.json")["controller_pairs"]
    io = load(data, "io_inputs.json")
    cat = load(data, "catalog_diff.json")
    g200 = load(data, "gen200_results.json")
    csv_path = data / "signals_answer_key.csv"
    with csv_path.open(encoding="utf-8", newline="") as f:
        key_rows = list(csv.DictReader(f))
    spec_expected = load(data, "bom.json")

    t = args.task
    if t in (None, 1):
        task1(project, schema, key_rows, csv_path)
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
        print("ALL ACCEPTANCE FIXTURES PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
