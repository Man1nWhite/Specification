#!/usr/bin/env python3
"""Проверка детерминизма генераторов инструмента (T9–T29, A13).

Все генераторы поддерживают `--out`: каждый запускается дважды в независимые
временные каталоги; сравнивается не байт ZIP (openpyxl записывает в
`docProps/core.xml` время сохранения), а содержимое — имена листов, все
ячейки (координата + значение/формула), `xl/vbaProject.bin`, XML Word,
а для JSON/TXT — байты. Закоммиченные выходы `extract_tz.py` и
`build_signal_map.py` дополнительно сверяются с генерацией во временном
каталоге: проверка не пишет в рабочее дерево, поэтому обрыв прогона
не оставляет грязных файлов.

T29 (`scripts/place-project.js`) здесь не прогоняется: это node-инструмент, и
его выход уже сверяется item-by-item с закоммиченным выводом макроса
(`node scripts/place-project.js --check` в `tools/verify_all.py` и CI) — эта
сверка сильнее двух прогонов подряд.

Команда:
    python3 tools/check_determinism.py
"""

from __future__ import annotations

import subprocess
import sys
import tempfile
import warnings
import zipfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
PY = sys.executable
# Сырой вход finished job (ТЗ и 11 книг) — локальные данные заказчика:
# без них пропускаются только проверки, которые его читают (kind raw/books).
# T26 (kind raw_new) читает любой PDF под io-vba/Projects/<дата>/: папки
# новых проектов коммитятся (репозиторий приватный), поэтому его гейт —
# наличие любого такого PDF, а не именно finished.
RAW_PDF = ROOT / "io-vba" / "Projects" / "2026-11-23" / "АСУ_ТП.pdf"
PROJECTS_DIR = ROOT / "io-vba" / "Projects"
ANY_PROJECT_PDF = PROJECTS_DIR.is_dir() and any(PROJECTS_DIR.glob("*/*.pdf"))

BOOKS = {
    "KP-1": "КП-1.xlsm",
    "KP-2": "КП-2.xlsm",
    "KP-3": "КП-3.xlsm",
    "KP-4": "КП-4.xlsm",
    "KP-5": "КП-5.xlsm",
    "KP-6": "КП-6.xlsm",
    "KP-7": "КП-7.xlsm",
    "KP-8": "КП-8.xlsm",
    "KP-9": "КП-9.xlsm",
    "KP-10": "КП-10.xlsm",
    "LSU-NOV": "ЛСУ_НОВ.xlsm",
}
SUFFIX = {
    "tools/anonymise_tz.py": "tz_text.txt",
    "tools/ingest_tz.py": "tz_ingest_report.json",
    "tools/write_signal_register.py": "signal-register.xlsx",
    "tools/write_positions.py": "io-with-positions.xlsx",
    "tools/fill_books.py": "filled",
    "tools/build_tkp_full.py": "ТКП_полный.docx",
    "tools/export_spec_excel.py": "spec.xlsx",
    "tools/new_job.py": "new-project.json",
    "tools/build_bom.py": "bom.json",
}
DOCX_PARTS = (
    "word/document.xml",
    "word/header1.xml",
    "word/header2.xml",
    "word/footer1.xml",
)
# (название, команда, вид сравнения)
ISOLATED = [
    ("T13 PDF → TZ", ["tools/anonymise_tz.py"], "raw"),
    ("T22 приёмка загруженного ТЗ", ["tools/ingest_tz.py"], "raw"),
    ("T26 новый проект из ТЗ", ["tools/new_job.py"], "raw_new"),
    # T28 читает только закоммиченный проект (не сырое ТЗ) — гейта нет.
    ("T28 количества строк 23–56", ["tools/build_bom.py"], "json"),
    ("T17 реестр сигналов", ["tools/write_signal_register.py"], "xlsx"),
    ("T27 спецификация Excel", ["tools/export_spec_excel.py"], "xlsx"),
    ("T10 IO + расположение", ["tools/write_positions.py"], "xlsx"),
    ("T14/T20 11 книг .xlsm", ["tools/fill_books.py"], "books"),
    ("T12/T15/T21/T23 Word ТКП", ["tools/build_tkp_full.py"], "docx"),
]
# (название, команда, закоммиченный выход, имя файла при --out)
COMMITTED = [
    (
        "T9 TZ → входы",
        ["tools/extract_tz.py"],
        ROOT / "roadmap" / "data" / "tz_extraction.json",
        "tz_extraction.json",
    ),
    (
        "T11 привязка сигналов",
        ["tools/build_signal_map.py"],
        ROOT / "project" / "signal_map.json",
        "signal_map.json",
    ),
]


def run(cmd: list[str], args: list[str]) -> None:
    proc = subprocess.run(
        [PY, str(ROOT / cmd[0]), *args],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, (cmd, proc.stdout, proc.stderr)


def xlsx_content(path: Path) -> dict:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(path, data_only=False, keep_vba=True)
    try:
        sheets = {
            name: [(c.coordinate, c.value) for row in wb[name].iter_rows() for c in row]
            for name in wb.sheetnames
        }
    finally:
        wb.close()
    with zipfile.ZipFile(path) as z:
        vba = (
            z.read("xl/vbaProject.bin") if "xl/vbaProject.bin" in z.namelist() else None
        )
    return {"sheets": sheets, "vba": vba}


def docx_content(path: Path) -> dict:
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in DOCX_PARTS if n in z.namelist()}
        assert "word/document.xml" in parts
    return parts


def generate(out: Path, cmd: list[str], kind: str):
    out.mkdir(parents=True, exist_ok=True)
    target = out / SUFFIX[cmd[0]]
    run(cmd, ["--out", str(target)])
    if kind in ("raw", "raw_new", "json"):
        return target.read_bytes()
    if kind == "xlsx":
        return xlsx_content(target)
    if kind == "books":
        return {k: xlsx_content(target / v) for k, v in BOOKS.items()}
    if kind == "docx":
        return docx_content(target)
    raise ValueError(kind)


def main() -> int:
    skipped: list[str] = []
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        for title, cmd, kind in ISOLATED:
            missing = (kind == "raw_new" and not ANY_PROJECT_PDF) or (
                kind in ("raw", "books") and not RAW_PDF.exists()
            )
            if missing:
                skipped.append(title)
                print(
                    f"skip {title}: сырые документы заказчика отсутствуют "
                    "(io-vba/Projects, локальные входы)",
                    flush=True,
                )
                continue
            a = generate(root / "a", cmd, kind)
            b = generate(root / "b", cmd, kind)
            assert a == b, f"недетерминированный выход: {title}"
            print(f"ok   {title}: два прогона идентичны", flush=True)
    # Закоммиченные выходы: два прогона в temp-каталогах + сверка с файлом
    # в репозитории, без записи в рабочее дерево.
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        for title, cmd, path, suffix in COMMITTED:
            a = root / "a" / suffix
            b = root / "b" / suffix
            a.parent.mkdir(parents=True, exist_ok=True)
            b.parent.mkdir(parents=True, exist_ok=True)
            run(cmd, ["--out", str(a)])
            run(cmd, ["--out", str(b)])
            assert a.read_bytes() == b.read_bytes(), (
                f"недетерминированный выход: {title}"
            )
            assert a.read_bytes() == path.read_bytes(), (
                f"{path} расходится с генерацией"
            )
            print(
                f"ok   {title}: два прогона байт-в-байт, совпадает с коммитом",
                flush=True,
            )
    total = len(ISOLATED) + len(COMMITTED)
    print(
        f"DETERMINISM PASS: {total - len(skipped)}/{total} generators "
        f"({len(ISOLATED) - len(skipped)} isolated, {len(COMMITTED)} сверены с коммитом"
        + (f"; пропущено без сырого входа: {', '.join(skipped)}" if skipped else "")
        + "); sheets/cells/formulas/vbaProject.bin/word XML/JSON/TXT identical "
        "(только docProps/core.xml modified зависит от времени)"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
