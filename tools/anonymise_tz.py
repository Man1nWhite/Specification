#!/usr/bin/env python3
"""T13: воспроизводимая анонимизация исходного ТЗ АСУ_ТП.pdf → roadmap/data/tz_text.txt.

Читает реальный finished-job PDF (55 с.), извлекает страницы 34, 47, 54 (§4.3.5.1 /
Табл. 4.11, Табл. А.1/А.2, Табл. Д.1), заменяет номер ТЗ на `TZ-ANON-001`
(docs/ROADMAP.md §0.2) и нормализует хвосты страниц. Выход байт-в-байт совпадает с
фикстурой `roadmap/data/tz_text.txt`, из которой T9 извлекает якоря.

Команда:
    python3 tools/anonymise_tz.py --check
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
PDF = ROOT / "io-vba" / "Projects" / "2026-11-23" / "АСУ_ТП.pdf"
OUT = ROOT / "roadmap" / "data" / "tz_text.txt"
PAGES = (34, 47, 54)
ANON_MAP = {
    "ЛГОК-ОФК-ОТР-ТЗ.АСУТП": "TZ-ANON-001",
    "ООО «Ловозерский горно-обогатительный комбинат»": "Заказчик A",
    "ООО «Ловозерский ГОК»": "Заказчик A",
    "Обогатительная фабрика «Карнасурт»": "Объект A (обогатительная фабрика)",
    "ОФ «Карнасурт»": "Объект A (обогатительная фабрика)",
}


def extract(pdf: Path) -> str:
    reader = PdfReader(str(pdf))
    assert len(reader.pages) == 55, (
        f"ожидалось 55 страниц ТЗ, получено {len(reader.pages)}"
    )
    parts = []
    for page in PAGES:
        raw = reader.pages[page - 1].extract_text()
        for src, dst in ANON_MAP.items():
            raw = raw.replace(src, dst)
        parts.append(f"=== TZ-ANON-001 PAGE {page} ===\n{raw.rstrip()}")
    return "\n\n".join(parts) + "\n"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", type=Path, default=PDF)
    ap.add_argument("--out", type=Path, default=OUT)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    got = extract(args.pdf)
    if args.check:
        assert OUT.is_file(), f"нет {OUT} — запустите python3 tools/anonymise_tz.py"
        want = OUT.read_text(encoding="utf-8")
        assert got == want, (
            f"{OUT} расходится с {args.pdf.name}: {len(got)} байт вместо {len(want)}"
        )
        print(
            f"TZ-ANON PASS: {args.pdf.name} (55 с.) → стр. {', '.join(map(str, PAGES))}; "
            f"{len(got)} байт, байт-в-байт == {OUT.name}; TZ-ANON-001"
        )
        return 0
    args.out.write_text(got, encoding="utf-8")
    label = args.out.relative_to(ROOT) if args.out.is_relative_to(ROOT) else args.out
    print(f"written {label}: {len(got)} байт")
    return 0


if __name__ == "__main__":
    sys.exit(main())
