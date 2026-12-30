#!/usr/bin/env python3
"""T9: детерминированное извлечение входов проекта из ТЗ (анонимизированный текст).

Вход: acceptance/data/tz_text.txt (стр. 34, 47, 54 ТЗ, анонимизация примера).
Выход: acceptance/data/tz_extraction.json — таблицы А.1/А.2/4.11/Д.1 в виде
`{value, status:'stated', source:{document,page,locator,section}}` для каждого числа.

Это детерминированная «левая» часть агента: она даёт якоря, по которым проверяется
 agents' interpretation свободного текста ТЗ, но не выдумывает поименный реестр
сигналов (D2: кодирования нет; D3: пробелы ГОСТ — допущения).

Команда:
    python3 tools/extract_tz.py --check
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TEXT = ROOT / "acceptance" / "data" / "tz_text.txt"
OUT = ROOT / "acceptance" / "data" / "tz_extraction.json"
PROJECT = ROOT / "project" / "anonymised-project.json"
DOC = "TZ-ANON-001"

NUM = r"\d+(?: \d{3})*"
ROW_A2 = re.compile(
    rf"^(КП-\d+|ЛСУ НОВ)\s+({NUM}) / ({NUM})\s+({NUM}) / ({NUM})\s+"
    rf"({NUM}) / ({NUM})\s+({NUM}) / ({NUM})\s+({NUM}|—)\s+({NUM}|—)\s+"
    rf"({NUM}|—)\s+({NUM}|—)\s*$"
)
TOTAL_A2 = re.compile(
    rf"^Итого\s+({NUM}) / ({NUM})\s+({NUM}) / ({NUM})\s+({NUM}) / ({NUM})\s+"
    rf"({NUM}) / ({NUM})\s+({NUM})\s+({NUM})\s+({NUM})\s+({NUM})\s*$"
)
COLS_A2 = ("di", "do", "ai", "ao")
FIELDS_A2 = ("di", "do", "ai", "ao", "hart", "vibro", "drives", "other")


def pv(value: object, page: int, locator: str, section: str) -> dict:
    return {
        "value": value,
        "status": "stated",
        "source": {
            "document": DOC,
            "page": page,
            "locator": locator,
            "section": section,
        },
    }


def num(s: str) -> int:
    return 0 if s == "—" else int(s.replace(" ", ""))


def page_of(text: str, page: int) -> str:
    m = re.search(rf"=== {DOC} PAGE {page} ===(.*?)(?=\n=== |\Z)", text, re.DOTALL)
    if not m:
        raise ValueError(f"в тексте ТЗ нет страницы {page}")
    return m.group(1)


def extract_from_pages(pages: dict[int, str]) -> dict:
    """Тот же разбор, но по словарю {номер страницы: текст} (вход PDF-ингеста)."""
    p34, p47, p54 = pages[34], pages[47], pages[54]

    pairs: dict[str, dict] = {}
    totals: dict[str, dict] = {}
    for line in p47.splitlines():
        line = line.strip()
        m = ROW_A2.match(line)
        if m:
            kp = "LSU-NOV" if m.group(1) == "ЛСУ НОВ" else m.group(1)
            vals = [num(x) for x in m.groups()[1:]]
            entry = {}
            for i, name in enumerate(COLS_A2):
                entry[name] = pv(
                    vals[2 * i], 47, f"Табл. А.2, {kp}, без резерва", "Приложение А"
                )
                entry[name + "_reserve"] = pv(
                    vals[2 * i + 1], 47, f"Табл. А.2, {kp}, с резервом", "Приложение А"
                )
            for i, name in enumerate(("hart", "vibro", "drives", "other")):
                entry[name] = pv(
                    vals[8 + i], 47, f"Табл. А.2, {kp}, {name}", "Приложение А"
                )
            pairs[kp] = entry
            continue
        m = TOTAL_A2.match(line)
        if m:
            vals = [num(x) for x in m.groups()]
            for i, name in enumerate(COLS_A2):
                totals[name] = pv(
                    vals[2 * i], 47, "Табл. А.2, Итого, без резерва", "Приложение А"
                )
                totals[name + "_reserve"] = pv(
                    vals[2 * i + 1], 47, "Табл. А.2, Итого, с резервом", "Приложение А"
                )
            for i, name in enumerate(("hart", "vibro", "drives", "other")):
                totals[name] = pv(
                    vals[8 + i], 47, f"Табл. А.2, Итого, {name}", "Приложение А"
                )

    a1 = re.search(
        r"^Итого\s+ШК — 10, ШУСО — 27, ШПР — 9, ШУ-НОВ — 1\s+7 285\s+8 899\s+474",
        p47,
        re.MULTILINE,
    )
    t411_cpu = re.search(r"10 / 1 \(22 ЦП \+ 3 ЗИП\)", p34)
    t411_mux = re.search(r"HART-мультиплексоры \(по 16 каналов\)\s+92", p34)
    d1_6 = re.search(r"^6\s+Весы, расходомеры,", p54, re.MULTILINE)
    if not (a1 and t411_cpu and t411_mux and d1_6):
        raise ValueError("не найдены якоря Табл. А.1 / 4.11 / Д.1")
    assert len(pairs) == 11, f"ожидалось 11 контроллерных пар, найдено {len(pairs)}"
    assert len(totals) == 12, "нет строки «Итого» Табл. А.2"

    return {
        "source": {
            "document": DOC,
            "page": 47,
            "locator": "tz_text.txt (стр. 34, 47, 54); анонимизированный ТЗ",
            "section": "Приложения А, Д; 4.11",
        },
        "status": "derived",
        "controller_pairs": pairs,
        "totals": totals,
        "anchors": {
            "a1_channels_no_reserve": pv(
                7285, 47, "Табл. А.1, Итого, Каналов", "Приложение А"
            ),
            "a1_channels_with_reserve": pv(
                8899, 47, "Табл. А.1, Итого, С резервом", "Приложение А"
            ),
            "t411_cpu": pv(22, 34, "Табл. 4.11, 22 ЦП + 3 ЗИП", "4.3.5.1"),
            "t411_hart_mux": pv(
                92, 34, "Табл. 4.11, HART-мультиплексоры по 16 каналов", "4.3.5.1"
            ),
            "d1_6_pulse_to_monitoring": pv(
                "вне поставки (D9)",
                54,
                "Табл. Д.1 №6; решение D9: система мониторинга заказчика",
                "Приложение Д",
            ),
        },
    }


def extract(text: str) -> dict:
    return extract_from_pages({n: page_of(text, n) for n in (34, 47, 54)})


def check(extracted: dict, project: dict) -> None:
    t = extracted["totals"]
    expected = {
        "di": 3205,
        "di_reserve": 3892,
        "do": 1064,
        "do_reserve": 1284,
        "ai": 2257,
        "ai_reserve": 2779,
        "ao": 759,
        "ao_reserve": 944,
        "hart": 1386,
        "vibro": 598,
        "drives": 179,
        "other": 143,
    }
    for key, want in expected.items():
        assert t[key]["value"] == want, f"{key}: {t[key]['value']} != {want}"
    for key in COLS_A2:
        got = sum(g[key]["value"] for g in extracted["controller_pairs"].values())
        got_r = sum(
            g[key + "_reserve"]["value"] for g in extracted["controller_pairs"].values()
        )
        assert got == t[key]["value"] and got_r == t[key + "_reserve"]["value"], key
    for key in ("hart", "vibro", "drives", "other"):
        assert (
            sum(g[key]["value"] for g in extracted["controller_pairs"].values())
            == t[key]["value"]
        ), key
    a = extracted["anchors"]
    assert a["a1_channels_no_reserve"]["value"] == 7285
    assert a["a1_channels_with_reserve"]["value"] == 8899
    assert a["t411_cpu"]["value"] == 22 and a["t411_hart_mux"]["value"] == 92
    assert project["signals_answer_key"]["rows"]["value"] == 9819
    assert sum(c["count"]["value"] for c in project["signal_classes"]) == 9819
    assert len(project["cabinets"]) == 25  # D8
    assert project["tkp"]["G10"]["value"] == 25
    assert [
        project["tkp"][c]["value"] for c in ("G12", "G13", "G14", "G15", "G16")
    ] == [
        t["ai"]["value"],
        t["ao"]["value"],
        t["di"]["value"],
        t["do"]["value"],
        t["drives"]["value"] + t["other"]["value"] + t["vibro"]["value"],
    ]  # D4/D5: 920
    assert (
        project["links"][3]["protocol"] == "Ethernet"
        and project["links"][3]["count"]["value"] == 598
    )  # D4
    assert project["links"][1]["count"]["value"] == t["hart"]["value"] == 1386
    assert project["links"][0]["count"]["value"] == 322
    assert (
        sum(
            r["quantity"]["value"]
            for r in project["specification"]["rows"]
            if r["article"]["value"] == "TREI S240HC-0"
        )
        == a["t411_hart_mux"]["value"]
    )
    assert (
        sum(
            r["quantity"]["value"]
            for r in project["specification"]["rows"]
            if r["article"]["value"] == "АРКС400.P410"
        )
        == a["t411_cpu"]["value"]
    )


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--out", type=Path, default=OUT)
    args = ap.parse_args(argv)
    if not TEXT.exists():
        # Провенансные фикстуры acceptance/data/ удалены по требованию:
        # сверку ТЗ пропускать, как и в build_bom._check / тестах new-job.test.js.
        print("SKIP extract_tz --check: нет acceptance/data/tz_text.txt (фикстуры удалены)")
        return 0
    extracted = extract(TEXT.read_text(encoding="utf-8"))
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    check(extracted, project)
    if args.check:
        assert args.out.is_file(), (
            f"нет {args.out} — запустите python3 tools/extract_tz.py"
        )
        assert json.loads(args.out.read_text(encoding="utf-8")) == extracted, (
            f"{args.out} расходится с ТЗ"
        )
        t = extracted["totals"]
        print(
            "TZ-EXTRACT PASS: p.47 A.1/A.2 11 pairs; "
            f"DI {t['di']['value']}/{t['di_reserve']['value']}, "
            f"DO {t['do']['value']}/{t['do_reserve']['value']}, "
            f"AI {t['ai']['value']}/{t['ai_reserve']['value']}, "
            f"AO {t['ao']['value']}/{t['ao_reserve']['value']}, "
            f"HART {t['hart']['value']}, vibro {t['vibro']['value']}, "
            f"drives {t['drives']['value']}, other {t['other']['value']}; "
            "9819 answer-key rows; 92 HART mux / 22 CPU; 25 cabinets (D8); G16=920 (D4/D5); 0 mismatches"
        )
        return 0
    args.out.write_text(
        json.dumps(extracted, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    try:
        shown = args.out.relative_to(ROOT)
    except ValueError:
        shown = args.out
    print(
        f"written {shown}: {len(extracted['controller_pairs'])} pairs / "
        f"{len(extracted['totals'])} totals"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
