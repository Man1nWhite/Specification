#!/usr/bin/env python3
"""Единый конвейер: ТЗ из input/ → проект → спецификация, Excel и Word ТКП.

Одна команда вместо пяти:

    python3 tools/pipeline.py --code TZ-2026-001 \\
        --customer "Заказчик A" --object "Объект 1"

Что делает:
  1. Берёт ТЗ (по умолчанию input/TZ.pdf; другой путь — --pdf).
  2. Строит проект tools/new_job.py (--build-all): BOM, раскладка по шкафам
     и рейкам, спецификация, Excel и Word ТКП.
  3. Проверяет утечку (tools/leak_check.py): контакты и наименования из ТЗ не должны
     попасть в выход. При утечке конвейер останавливается с кодом 3.
  4. Складывает всё в build/<code>/ и пишет manifest.json с размерами и SHA-256.

Что НЕ делает:
  * Структурная схема рисуется только в браузере (index.html) — здесь её нет.
  * Заказчик и объект в документы попадают только из --customer / --object:
    конвейер не копирует имена из ТЗ. Оба аргумента обязательны.
  * Сырой PDF не копируется и не коммитится: input/ закрыт в .gitignore.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
DEFAULT_PDF = ROOT / "input" / "TZ.pdf"
BUILD = ROOT / "build"


def safe_code(code: str) -> str:
    """Код документа → имя папки: только буквы, цифры, «-», «_», «.»."""
    cleaned = re.sub(r"[^\w.-]+", "_", code.strip(), flags=re.UNICODE).strip("._")
    if not cleaned:
        raise ValueError("--code пустой после очистки")
    return cleaned


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument(
        "--pdf",
        type=Path,
        default=DEFAULT_PDF,
        help="ТЗ в PDF (по умолчанию input/TZ.pdf)",
    )
    ap.add_argument(
        "--code", required=True, help="номер/код документа, например TZ-2026-001"
    )
    ap.add_argument(
        "--customer", required=True, help="заказчик для документов (не берётся из ТЗ)"
    )
    ap.add_argument(
        "--object", dest="object_name", required=True, help="объект для документов"
    )
    ap.add_argument("--revision", default="", help="редакция (если не указана в ТЗ)")
    ap.add_argument("--date", default="", help="дата документа, YYYY-MM-DD")
    ap.add_argument(
        "--proposal-number", dest="proposal_number", default="", help="номер КП"
    )
    ap.add_argument(
        "--build-root",
        dest="build_root",
        type=Path,
        default=BUILD,
        help="корень вывода (по умолчанию build/)",
    )
    args = ap.parse_args(argv)

    # Зависимости (.venv): если нет — конвейер не может запуститься. Пропускать
    # честно, как в build_bom._check / export_spec_excel, а не падать с FAIL.
    missing = []
    for mod in ("pypdf", "openpyxl", "docx"):
        try:
            __import__(mod)
        except ModuleNotFoundError:
            missing.append(mod)
    if missing:
        print(
            "SKIP pipeline: нет " + ", ".join(missing) + " (нужен .venv по AGENTS)",
            file=sys.stderr,
        )
        return 0

    pdf = args.pdf if args.pdf.is_absolute() else ROOT / args.pdf
    if not pdf.is_file():
        print(
            f"нет ТЗ: {pdf}. Положите файл в input/TZ.pdf или укажите --pdf.",
            file=sys.stderr,
        )
        return 2
    try:
        folder = safe_code(args.code)
    except ValueError as err:
        print(str(err), file=sys.stderr)
        return 2

    build_root = (
        args.build_root if args.build_root.is_absolute() else ROOT / args.build_root
    )
    out_dir = build_root / folder
    out_dir.mkdir(parents=True, exist_ok=True)
    project_json = out_dir / "new-project.json"

    import new_job  # импорт здесь, чтобы --help работал без зависимостей PDF

    job_argv = [
        "--pdf",
        str(pdf),
        "--code",
        args.code,
        "--customer",
        args.customer,
        "--object",
        args.object_name,
        "--out",
        str(project_json),
        "--build-all",
    ]
    if args.revision:
        job_argv += ["--revision", args.revision]
    if args.date:
        job_argv += ["--date", args.date]
    if args.proposal_number:
        job_argv += ["--proposal-number", args.proposal_number]

    rc = new_job.main(job_argv)
    if rc != 0:
        print(f"конвейер остановлен: new_job вернул {rc}", file=sys.stderr)
        return rc

    import leak_check

    leaks = leak_check.check(pdf, out_dir, [args.customer, args.object_name])
    if leaks:
        print(
            "конвейер остановлен: в выходе есть фрагменты из ТЗ (контакты или наименования): "
            + "; ".join(leaks)
            + f". Файлы в {out_dir} не передавайте; проверьте ТЗ и перезапустите.",
            file=sys.stderr,
        )
        return 3

    outputs = []
    for path in sorted(out_dir.iterdir()):
        if path.is_file() and path.name != "manifest.json":
            outputs.append(
                {
                    "file": path.name,
                    "bytes": path.stat().st_size,
                    "sha256": sha256(path),
                }
            )
    manifest = {
        "code": args.code,
        "customer": args.customer,
        "object": args.object_name,
        "source": "input-pdf (не копируется в выход)",
        "outputs": outputs,
    }
    (out_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"готово: {out_dir} — файлов: {len(outputs)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
