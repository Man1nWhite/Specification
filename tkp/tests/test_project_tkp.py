"""T4: генератор ТКП читает общий файл проекта, а не пустой Gen_TKP.xlsm."""

from __future__ import annotations

import atexit
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TKP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TKP))

from generate_tkp import build_preview_rows, generate_tkp, read_project  # noqa: E402

PROJECT = ROOT / "project" / "anonymised-project.json"


class TestProjectTKP(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.data = read_project(PROJECT)
        cls.preview = build_preview_rows(cls.data.sections)
        cls.items = [r for r in cls.preview if r[5] == "I"]

    def test_01_full_specification(self) -> None:
        self.assertEqual(len(self.data.sections), 11)
        self.assertEqual(len(self.items), 206)
        self.assertEqual(sum(r[4] for r in self.items), 4408)
        self.assertEqual(len({r[2] for r in self.items}), 20)
        self.assertEqual(len(self.preview), 217)  # 11 заголовков секций + 206 позиций
        self.assertEqual(self.data.metadata.number, "TZ-ANON-001")
        self.assertEqual(self.data.metadata.customer, "Заказчик A")

    def test_02_kp1_rows_and_quantities(self) -> None:
        sections = [s for s in self.data.sections if s.title.startswith("KP-1 ")]
        self.assertEqual(len(sections), 1)
        kp1 = {it.article: it.qty for it in sections[0].items}
        self.assertEqual(len(kp1), 19)
        self.assertEqual(sum(kp1.values()), 775)
        for art, qty in {
            "FRC-10-30": 300,
            "DS1016-10": 150,
            "АРКС400.KDI.8DC24": 113,
            "DS1016-20": 72,
            "АРКС400.KDO.8SR": 31,
            "TREI S240HC-0": 5,
            "tDS-718 CR": 5,
        }.items():
            self.assertEqual(kp1[art], qty, art)

    def test_03_catalog_descriptions_and_word_output(self) -> None:
        all_items = [it for sec in self.data.sections for it in sec.items]
        kdi = next(it for it in all_items if it.article == "АРКС400.KDI.8DC24")
        self.assertIn("индивидуальной гальванической развязкой", kdi.description)
        ds = next(it for it in all_items if it.article == "DS1016-10")
        self.assertEqual(ds.description, "Разъем IDC-10F")
        self.assertTrue(any("DS1016-10: описание только в Service (ask_customer)" in i for i in self.data.issues))
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "проект.docx"
            result = generate_tkp(project_source=PROJECT, output_path=out, template_path=TKP / "ТКП_шаблон.dotx")
            self.assertTrue(out.is_file() and out.stat().st_size > 10000)
            self.assertEqual(result.total_items, 206)


def _print_summary() -> None:
    data = read_project(PROJECT)
    items = [it for s in data.sections for it in s.items]
    kp1 = list(data.sections[0].items) if data.sections[0].title.startswith("KP-1 ") else []
    print(
        f"PROJECT-TKP PASS: {len(items)} rows / {sum(it.qty for it in items):g} qty / "
        f"{len({it.article for it in items})} articles; KP-1 {len(kp1)} rows / "
        f"{sum(it.qty for it in kp1):g} qty",
        file=sys.stderr,
    )


atexit.register(_print_summary)


if __name__ == "__main__":
    unittest.main()
