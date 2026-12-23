#!/usr/bin/env python3
"""Восстановить Module1.bas (Windows-1251 + CRLF) из xl/vbaProject.bin Example.xlsm.

Некоторые окружения сохраняют текстовые файлы как UTF-8 и заменяют не-UTF-8 байты
на U+FFFD; cp1251-исходник Module1.bas при этом теряет кириллицу. Книга
Example.xlsm хранит точные байты Module1 в сжатом потоке VBA (MS-CFB/MS-OVBA) и
является эталоном для check-example.py.

Режимы:
    python3 io-vba/tools/restore-bas.py            # восстановить, если расходится
    python3 io-vba/tools/restore-bas.py --check    # только проверить совпадение
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BAS = ROOT / "Module1.bas"
BOOK = ROOT / "Example.xlsm"
REPLACEMENT = b"\xef\xbf\xbd"


def book_source() -> bytes:
    spec = importlib.util.spec_from_file_location(
        "io_check_example", str(ROOT / "tools" / "check-example.py")
    )
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    with zipfile.ZipFile(BOOK) as zf:
        project = mod.Project(zf.read("xl/vbaProject.bin"))
    module = project.find("Module1")
    assert module is not None, "в Example.xlsm нет модуля Module1"
    return project.source(module)


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    want = book_source()
    lines = want.count(b"\r\n")
    got = BAS.read_bytes() if BAS.exists() else b""
    if got == want:
        print(
            f"BAS-RESTORE PASS: {BAS.name} == Example.xlsm!Module1 "
            f"({len(want)} байт, cp1251+CRLF, {lines} строк)"
        )
        return 0
    if args.check:
        print(
            f"BAS-RESTORE FAIL: {BAS.name} расходится с Example.xlsm "
            f"({len(got)} байт вместо {len(want)}, U+FFFD={got.count(REPLACEMENT)})",
            file=sys.stderr,
        )
        return 1
    BAS.write_bytes(want)
    print(
        f"BAS-RESTORE: восстановлено {BAS.name} из Example.xlsm "
        f"({len(want)} байт, cp1251+CRLF, {lines} строк)"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
