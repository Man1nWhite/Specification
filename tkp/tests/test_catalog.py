"""T5: единый каталог без слияния расхождений молча."""

from __future__ import annotations

import json
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
CAT = ROOT / "project" / "catalog.json"
DIFF = ROOT / "acceptance" / "data" / "catalog_diff.json"


class TestCatalog(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.cat = json.loads(CAT.read_text(encoding="utf-8"))
        cls.diff = json.loads(DIFF.read_text(encoding="utf-8"))

    def test_exact_outer_join(self) -> None:
        ej = self.cat["exact_join"]
        self.assertEqual(self.diff["service_distinct_exact"], 95)
        self.assertEqual(self.diff["pricebook_rows"], 75)
        self.assertEqual(ej["shared"], 36)
        self.assertEqual(len(ej["only_service"]), 59)
        self.assertEqual(len(ej["only_pricebook"]), 39)
        self.assertEqual(len(ej["described_differently"]), 34)

    def test_backtick_and_normalized_join(self) -> None:
        nj = self.cat["normalized_join"]
        self.assertEqual(len(nj["backtick_articles"]), 27)
        self.assertEqual(len(nj["only_service"]), 59)
        self.assertEqual(len(nj["only_pricebook"]), 12)
        self.assertEqual(len(nj["described_differently"]), 35)

    def test_known_conflicts_are_preserved(self) -> None:
        self.assertIn("АРКС400.AIO.3.12/0.CLU2", self.cat["exact_join"]["only_service"])
        self.assertIn("АРКС.СРВ.1.lc.10k", self.cat["normalized_join"]["described_differently"])
        self.assertEqual(set(self.cat["unresolved"]), {"АРКС.СРВ.1.lc.10k", "АРКС400.AIO.3.12/0.CLU2"})
        by_key = {a["article"]: a for a in self.cat["canonical_articles"]}
        self.assertIn("АРКС400.P410", by_key)
        self.assertTrue(by_key["АРКС400.P410"]["in_pricebook"])
        self.assertEqual(len(by_key["АРКС400.P410"]["raw_articles"]), 2)


if __name__ == "__main__":
    unittest.main()
