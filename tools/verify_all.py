#!/usr/bin/env python3
"""T19: один вход для всех проверок T1–T27 (локальный gate объединённого инструмента).

Запускает по порядку все фикстурные/регрессионные проверки и падает на первой
ошибке. Для CI остаются отдельные джобы `.github/workflows/merged-ci.yml`.

Команда:
    python3 tools/verify_all.py
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
# Сырой вход заказчика (ТЗ + 11 книг) — локальные данные: в публичный
# репозиторий не входят, поэтому проверки, которые его читают, при его
# отсутствии пропускаются, а не падают.
RAW_PDF = ROOT / "io-vba" / "Projects" / "2026-11-23" / "АСУ_ТП.pdf"
RAW_STEPS = {
    "T13 PDF → TZ",
    "T22 приёмка загруженного ТЗ",
    "T26 новый проект из ТЗ",
    "T14/T20 настоящие .xlsm",
}
STEPS = [
    ("IO оракул plan-spec", [sys.executable, "io-vba/tools/plan-spec.py"]),
    ("T13 PDF → TZ", [sys.executable, "tools/anonymise_tz.py", "--check"]),
    ("T22 приёмка загруженного ТЗ", [sys.executable, "tools/ingest_tz.py", "--check"]),
    ("T26 новый проект из ТЗ", [sys.executable, "tools/new_job.py", "--check"]),
    ("T9 TZ → входы", [sys.executable, "tools/extract_tz.py", "--check"]),
    (
        "T10 Excel IO/расположение",
        [sys.executable, "tools/write_positions.py", "--check"],
    ),
    ("T11 привязка сигналов", [sys.executable, "tools/build_signal_map.py", "--check"]),
    ("T12/T15/T21 Word ТКП", [sys.executable, "tools/build_tkp_full.py", "--check"]),
    ("T14/T20 настоящие .xlsm", [sys.executable, "tools/fill_books.py", "--check"]),
    (
        "T17 реестр сигналов Excel",
        [sys.executable, "tools/write_signal_register.py", "--check"],
    ),
    (
        "T27 спецификация Excel",
        [sys.executable, "tools/export_spec_excel.py", "--check"],
    ),
    ("T1–T8 фикстуры", [sys.executable, "roadmap/tools/verify_roadmap.py"]),
    ("T1–T8 приёмка", ["node", "--test", "tests/acceptance.test.js"]),
    ("T1–T27 Structural-Scheme + UI", ["npm", "test"]),
    ("T1–T27 детерминизм генераторов", [sys.executable, "tools/check_determinism.py"]),
]


def main() -> int:
    passed = 0
    skipped = 0
    for title, cmd in STEPS:
        if title in RAW_STEPS and not RAW_PDF.exists():
            skipped += 1
            print(
                f"skip {title}: сырые документы заказчика отсутствуют "
                "(io-vba/Projects, локальные входы)",
                flush=True,
            )
            continue
        proc = subprocess.run(
            cmd, check=False, cwd=ROOT, capture_output=True, text=True
        )
        out = (proc.stdout + proc.stderr).strip().splitlines()
        tail = [ln for ln in out if ln.strip()]
        if proc.returncode != 0:
            print(f"FAIL {title} ({' '.join(cmd)})", file=sys.stderr)
            for ln in tail[-25:]:
                print(ln, file=sys.stderr)
            return proc.returncode
        last = next(
            (
                ln
                for ln in reversed(tail)
                if "PASS" in ln or "пройдены" in ln or "# pass" in ln
            ),
            tail[-1] if tail else "",
        )
        print(f"ok   {title}: {last}", flush=True)
        passed += 1
    note = f", пропущено без сырого входа: {skipped}" if skipped else ""
    print(f"VERIFY-ALL PASS: {passed}/{len(STEPS)} gates (T1–T27){note}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
