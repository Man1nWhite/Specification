#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Все проверки репозитория одной командой — те же шаги, что в CI.

Запуск из корня или из любого каталога, на любой ОС:

    python3 tools/check-all.py          (Windows: py tools\\check-all.py)
    python3 tools/check-all.py --quiet  компактно: строка на шаг вместо тела вывода
    python3 tools/check-all.py --list   только перечислить шаги

Шаги — STEPS ниже. Их совпадение с шагами CI (.github/workflows/vba-lint.yml,
в том же порядке) сверяет tools/domain-spec.py через `--list`: новый инструмент
обязан попасть и в CI, и сюда, иначе локальный прогон его молча пропустит.
Каждый шаг запускается тем же интерпретатором, что и этот скрипт
(sys.executable), поэтому `py`, `python` и venv работают одинаково.
Как и в CI, первый упавший шаг останавливает прогон.

`./tools/check-all.sh` — обёртка над этим файлом для привычной команды.

Код возврата: 0 — всё зелено, иначе код первой упавшей проверки.
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

# (скрипт, заголовок) — порядок как в CI.
STEPS = [
    ("tools/restore-bas.py", "restore-bas: Module1.bas из Example.xlsm (cp1251)"),
    ("tools/vba-lint.py", "vba-lint: статика Module1.bas"),
    ("tools/parse-spec.py", "parse-spec: разбор чисел из текста"),
    ("tools/plan-spec.py", "plan-spec: укладчик реек"),
    ("tools/check-example.py", "check-example: Example.xlsm против Module1.bas, README и Service"),
    ("tools/domain-spec.py", "domain-spec: доменная модель, зеркала и обещания README"),
]


def main(argv):
    args = argv[1:]
    quiet = "--quiet" in args
    if quiet:
        args = [a for a in args if a != "--quiet"]
    if args == ["--list"]:
        # Формат как в `run:` шагов CI — его сверяет domain-spec.py.
        for script, _title in STEPS:
            print("python3 " + script)
        return 0
    if args:
        print(__doc__)
        return 2

    total = len(STEPS)
    for n, (script, title) in enumerate(STEPS, 1):
        if quiet:
            # Компактно: строка на шаг (итог — последняя строка шага);
            # тело вывода — только упавшего шага. Байты дочернего вывода —
            # UTF-8: инструменты сами переключают кодировку.
            proc = subprocess.run([sys.executable, str(ROOT / script)],
                                  cwd=str(ROOT), capture_output=True)
            out = (proc.stdout + proc.stderr).decode("utf-8", errors="replace")
            if proc.returncode != 0:
                print("FAIL %s:\n%s" % (title, out))
                print("FAIL %s: код %d — остальные шаги не запускались"
                      % (script, proc.returncode))
                return proc.returncode
            tail = [ln for ln in out.splitlines() if ln.strip()]
            print("ok   %s%s" % (title, " — " + tail[-1] if tail else ""),
                  flush=True)
            continue
        if n > 1:
            print()
        # flush: заголовок должен попасть в pipe раньше вывода дочернего шага.
        print("== %d/%d %s ==" % (n, total, title), flush=True)
        rc = subprocess.run([sys.executable, str(ROOT / script)],
                            cwd=str(ROOT)).returncode
        if rc != 0:
            print("\nFAIL %s: код %d — остальные шаги не запускались" % (script, rc))
            return rc

    print("\nвсе проверки пройдены")
    return 0


if __name__ == "__main__":
    # Вывод всегда в UTF-8: на Windows в pipe/файл (Git Bash, «> log», CI)
    # Python иначе пишет в ANSI-кодировке (cp1251/cp1252) и падает на «↔»,
    # «−», «—», а в cp1252 и на кириллице (UnicodeEncodeError). Сверяет
    # tools/domain-spec.py запуском с PYTHONIOENCODING=cp1252.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
