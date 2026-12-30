#!/usr/bin/env python3
"""T19: один вход для всех проверок T1–T29 (локальный gate объединённого инструмента).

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
STEPS = [
    ("IO оракул plan-spec", [sys.executable, "io-vba/tools/plan-spec.py"]),
    (
        "T28 количества строк 23–56 (BOM)",
        [sys.executable, "tools/build_bom.py", "--check"],
    ),
    ("T9 TZ → входы", [sys.executable, "tools/extract_tz.py", "--check"]),
    (
        "T10 Excel IO/расположение",
        [sys.executable, "tools/write_positions.py", "--check"],
    ),
    ("T11 привязка сигналов", [sys.executable, "tools/build_signal_map.py", "--check"]),
    (
        "T29 раскладка по шкафам",
        [
            "node",
            "scripts/place-project.js",
            "--check",
            "--io",
            "acceptance/data/io_inputs.json",
        ],
    ),
    ("T12/T15/T21 Word ТКП", [sys.executable, "tools/build_tkp_full.py", "--check"]),
    (
        "T17 реестр сигналов Excel",
        [sys.executable, "tools/write_signal_register.py", "--check"],
    ),
    (
        "T27 спецификация Excel",
        [sys.executable, "tools/export_spec_excel.py", "--check"],
    ),
    (
        "ТЗ → конвейер (tz-sample)",
        [
            sys.executable,
            "tools/pipeline.py",
            "--pdf",
            "tests/fixtures/tz-sample.pdf",
            "--code",
            "CHECK-TZ",
            "--customer",
            "Заказчик A",
            "--object",
            "Объект 1",
            "--build-root",
            "build/check",
        ],
    ),
    (
        "ТЗ → tz_build (синтетический пример)",
        [
            sys.executable,
            "tools/tz_build.py",
            "--job",
            "tests/fixtures/tz-job-example/job.json",
            "--out",
            "build/check-tz-build",
        ],
    ),
    ("T1–T8 фикстуры", [sys.executable, "acceptance/tools/verify_acceptance.py"]),
    ("T1–T8 приёмка", ["node", "--test", "tests/acceptance.test.js"]),
    ("T1–T29 Structural-Scheme + UI", ["npm", "test"]),
    ("T1–T29 детерминизм генераторов", [sys.executable, "tools/check_determinism.py"]),
]


def main() -> int:
    passed = 0
    for title, cmd in STEPS:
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
    note = ""
    print(f"VERIFY-ALL PASS: {passed}/{len(STEPS)} gates (T1–T29){note}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
