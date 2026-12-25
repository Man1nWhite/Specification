#!/usr/bin/env python3
"""T22: приёмка загруженного ТЗ (PDF) и сверка с текущим файлом проекта.

Ищет страницы с Табл. А.1/А.2, Табл. 4.11 и Табл. Д.1 по маркерам в тексте
(не по фиксированным номерам), анонимизирует реквизиты (§0.2 docs/ROADMAP.md),
извлекает те же якоря и сверяет их с `project/anonymised-project.json`.
Результат — `roadmap/data/tz_ingest_report.json` со статусом и списком
расхождений: если новое ТЗ отличается, расхождения фиксируются, а не «чинятся»
выдуманными числами.

Команда:
    python3 tools/ingest_tz.py --check
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
from anonymise_tz import ANON_MAP
from extract_tz import check, extract, extract_from_pages

PDF = ROOT / "io-vba" / "Projects" / "2026-11-23" / "АСУ_ТП.pdf"
PROJECT = ROOT / "project" / "anonymised-project.json"
OUT = ROOT / "roadmap" / "data" / "tz_ingest_report.json"
TZ_TEXT = ROOT / "roadmap" / "data" / "tz_text.txt"
EXTRACTION = ROOT / "roadmap" / "data" / "tz_extraction.json"

MARKERS = {
    47: "Итого  ШК — 10, ШУСО — 27, ШПР — 9, ШУ-НОВ — 1",
    34: "Таблица 4.11 — Предварительный состав технических средств",
    54: "6 Весы, расходомеры,",
}


def locate(pages: dict[int, str]) -> dict[int, int]:
    found: dict[int, int] = {}
    for want, marker in MARKERS.items():
        hits = [n for n, text in pages.items() if marker in text]
        if len(hits) != 1:
            raise ValueError(
                f"маркер «{marker[:30]}…» найден на страницах {hits} "
                f"(ожидалась ровно одна)"
            )
        found[want] = hits[0]
    return found


def read_pages(pdf: Path) -> tuple[dict[int, str], int]:
    reader = PdfReader(str(pdf))
    pages = {}
    for n, page in enumerate(reader.pages, 1):
        text = page.extract_text()
        for src, dst in ANON_MAP.items():
            text = text.replace(src, dst)
        pages[n] = text
    return pages, len(reader.pages)


def ingest(pdf: Path, project: dict, pages: dict[int, str] | None = None) -> dict:
    if pages is None:
        pages, pdf_pages = read_pages(pdf)
    else:
        pdf_pages = len(pages)
    located = locate(pages)
    extracted = extract_from_pages(
        {want: pages[actual] for want, actual in located.items()}
    )
    for entry in (
        list(extracted["controller_pairs"].values())
        + list(extracted["totals"].values())
        + list(extracted["anchors"].values())
    ):
        if isinstance(entry, dict) and "source" in entry:
            entry["source"]["page"] = located[entry["source"]["page"]]
    extracted["source"]["page"] = located[47]
    extracted["source"]["locator"] = (
        f"{pdf.name}, анонимизированный (§0.2); страницы {located}"
    )
    mismatches = []
    try:
        check(extracted, project)
    except AssertionError as exc:
        mismatches.append(str(exc))
    return {
        "source": {
            "document": "TZ-ANON-001",
            "page": None,
            "locator": str(pdf.relative_to(ROOT))
            if pdf.is_relative_to(ROOT)
            else pdf.name,
            "section": "Приёмка загруженного ТЗ",
        },
        "status": "matched" if not mismatches else "mismatch",
        "pdf_pages": pdf_pages,
        "located_pages": {str(k): v for k, v in located.items()},
        "mismatches": mismatches,
        "extracted": extracted,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", type=Path, default=PDF)
    ap.add_argument("--out", type=Path, default=OUT)
    ap.add_argument("--check", action="store_true")
    ap.add_argument(
        "--sync",
        action="store_true",
        help="при 0 расхождениях обновить tz_text.txt и tz_extraction.json",
    )
    args = ap.parse_args(argv)
    project = json.loads(PROJECT.read_text(encoding="utf-8"))
    pages, _ = read_pages(args.pdf)
    report = ingest(args.pdf, project, pages)
    if args.check:
        assert OUT.is_file(), f"нет {OUT} — запустите python3 tools/ingest_tz.py"
        assert json.loads(OUT.read_text(encoding="utf-8")) == report, (
            f"{OUT} расходится с ТЗ"
        )
        assert report["status"] == "matched" and not report["mismatches"], report[
            "mismatches"
        ]
        print(
            f"TZ-INGEST PASS: {args.pdf.name} ({report['pdf_pages']} с.); "
            f"страницы {report['located_pages']}; 11 пар / 12 итогов / 5 якорей; "
            "0 mismatches с проектом"
        )
        return 0
    if args.sync and report["status"] == "matched":
        located = {int(k): v for k, v in report["located_pages"].items()}
        text = (
            "\n\n".join(
                f"=== TZ-ANON-001 PAGE {located[want]} ===\n{pages[located[want]].rstrip()}"
                for want in (34, 47, 54)
            )
            + "\n"
        )
        extraction = extract(text)
        if located != {want: want for want in (34, 47, 54)}:
            extraction["source"]["page"] = located[47]
            extraction["source"]["locator"] = (
                f"tz_text.txt (стр. {located[34]}, {located[47]}, {located[54]}); "
                f"загруженный ТЗ {args.pdf.name}"
            )
        TZ_TEXT.write_text(text, encoding="utf-8")
        EXTRACTION.write_text(
            json.dumps(extraction, ensure_ascii=False, indent=1) + "\n",
            encoding="utf-8",
        )
        print(
            f"TZ-SYNC: обновлены {TZ_TEXT.name} ({len(text)} байт) и "
            f"{EXTRACTION.name} из {args.pdf.name}"
        )
    args.out.write_text(
        json.dumps(report, ensure_ascii=False, indent=1) + "\n", encoding="utf-8"
    )
    label = args.out.relative_to(ROOT) if args.out.is_relative_to(ROOT) else args.out
    print(
        f"written {label}: status={report['status']}; "
        f"mismatches={len(report['mismatches'])}"
    )
    return 0 if report["status"] == "matched" else 1


if __name__ == "__main__":
    sys.exit(main())
