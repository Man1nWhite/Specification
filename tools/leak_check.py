#!/usr/bin/env python3
"""Проверка утечки: ничего из контактов и наименований исходного ТЗ не попадает в выход.

Берёт текст ТЗ (PDF), находит:
  * наименования организаций: «ООО …», «АО …», «ПАО …», «ЗАО …», «ОАО …», «ИП …»;
  * фрагменты в «ёлочках» (от 4 символов);
  * телефоны и адреса e-mail.
Затем ищет каждый найденный фрагмент в выходных файлах конвейера: JSON, TXT,
ячейки XLSX, текст DOCX. Совпадение = утечка, код возврата 1.

Строки, которые пользователь передал явно (--allow: заказчик, объект), исключаются:
их вывод — осознанный выбор.

    python3 tools/leak_check.py --pdf input/TZ.pdf --dir build/<code> --allow "Заказчик" "Объект"

Ограничение: проверка ловит только то, что похоже на имя или контакт. Технические
данные ТЗ (номера позиций, артикулы, количества) сюда не относятся.
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from pathlib import Path

ORG_RE = re.compile(r"(?:ООО|АО|ПАО|ЗАО|ОАО|ИП)\s+[«\"]?[^\n,;«»\"]{2,60}[»\"]?")
QUOTED_RE = re.compile(r"«([^»\n]{4,80})»")
PHONE_RE = re.compile(r"(?:\+7|8)[\s(\-]*\d{3}[\s)\-]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2}")
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
SKIP_NAMES = {"manifest.json"}


def read_pdf_text(pdf: Path) -> str:
    from pypdf import PdfReader

    return "\n".join(page.extract_text() or "" for page in PdfReader(str(pdf)).pages)


def find_candidates(text: str) -> set[str]:
    found: set[str] = set()
    for rx in (ORG_RE, PHONE_RE, EMAIL_RE):
        found.update(m.group(0).strip() for m in rx.finditer(text))
    found.update(m.group(1).strip() for m in QUOTED_RE.finditer(text))
    return {c for c in found if len(c) >= 4}


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip().casefold()


def output_corpus(out_dir: Path) -> str:
    chunks: list[str] = []
    for path in sorted(out_dir.rglob("*")):
        if not path.is_file() or path.name in SKIP_NAMES:
            continue
        suffix = path.suffix.lower()
        if suffix in {".json", ".txt", ".csv", ".svg", ".xml"}:
            chunks.append(path.read_text(encoding="utf-8", errors="replace"))
        elif suffix in {".xlsx", ".xlsm"}:
            from openpyxl import load_workbook

            wb = load_workbook(path, read_only=True, data_only=True)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    chunks.extend(str(v) for v in row if v is not None)
        elif suffix == ".docx":
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    if name.startswith("word/") and name.endswith(".xml"):
                        xml = z.read(name).decode("utf-8", errors="replace")
                        chunks.append(
                            " ".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))
                        )
    return _norm("\n".join(chunks))


def check(pdf: Path, out_dir: Path, allow: list[str]) -> list[str]:
    allowed = {_norm(a) for a in allow if a.strip()}
    candidates = {
        c for c in find_candidates(read_pdf_text(pdf)) if _norm(c) not in allowed
    }
    corpus = output_corpus(out_dir)
    return sorted(c for c in candidates if _norm(c) in corpus)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument("--pdf", type=Path, required=True)
    ap.add_argument("--dir", type=Path, required=True, help="папка выхода конвейера")
    ap.add_argument(
        "--allow", nargs="*", default=[], help="строки, которые выводить разрешено"
    )
    args = ap.parse_args(argv)
    leaks = check(args.pdf, args.dir, args.allow)
    if leaks:
        print(
            f"УТЕЧКА: в выходе найдено {len(leaks)} фрагмент(ов) из ТЗ:",
            file=sys.stderr,
        )
        for leak in leaks:
            print(f"  - {leak}", file=sys.stderr)
        return 1
    print(f"leak-check PASS: ничего из контактов и наименований ТЗ нет в {args.dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
