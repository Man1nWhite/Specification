"""T6: входы строк работ ТКП не могут быть пустыми."""

from __future__ import annotations

import atexit
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TKP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TKP))

from work_lines import DRIVERS, compute_work_lines, read_work_inputs  # noqa: E402

PROJECT = ROOT / "project" / "anonymised-project.json"


class TestWorkLines(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.values = read_work_inputs(PROJECT)
        cls.lines = compute_work_lines(cls.values)

    def test_01_drivers_match_finished_job(self) -> None:
        self.assertEqual(
            self.values,
            {
                "G10": 25.0,
                "G12": 2257.0,
                "G13": 759.0,
                "G14": 3205.0,
                "G15": 1064.0,
                "G16": 920.0,
                "G18": 1.0,
            },
        )
        self.assertEqual(set(DRIVERS), set(self.values))

    def test_02_five_priced_work_lines(self) -> None:
        self.assertEqual(round(self.lines["G21"], 2), 15361639.88)
        self.assertEqual(round(self.lines["G22"], 2), 18775337.63)
        self.assertEqual(self.lines["G23"], 1400000.0)
        self.assertEqual(self.lines["G24"], 5250000.0)
        self.assertEqual(self.lines["G25"], 300000.0)
        self.assertEqual(round(self.lines["total"], 2), 41086977.50)

    def test_03_blank_driver_fails_loudly(self) -> None:
        import json

        raw = json.loads(PROJECT.read_text(encoding="utf-8"))
        for cell in ("G10", "G12", "G13", "G14", "G15", "G16", "G18"):
            broken = json.loads(json.dumps(raw))
            broken["tkp"][cell]["value"] = None
            with self.assertRaisesRegex(ValueError, cell):
                read_work_inputs(broken)
        broken = json.loads(json.dumps(raw))
        broken["tkp"]["G10"]["value"] = 26
        with self.assertRaisesRegex(ValueError, "D21"):
            read_work_inputs(broken)


def _fmt_g(x: float) -> str:
    return str(int(x)) if abs(x - round(x)) < 1e-9 else str(x)


def _print_summary() -> None:
    v = read_work_inputs(PROJECT)
    lines = compute_work_lines(v)
    print(
        "WORK-LINES PASS: "
        f"G10={v['G10']:g} G12={v['G12']:g} G13={v['G13']:g} G14={v['G14']:g} "
        f"G15={v['G15']:g} G16={v['G16']:g} G18={v['G18']:g}; G21..G25 = "
        f"{lines['G21']:.2f} / {lines['G22']:.2f} / {_fmt_g(lines['G23'])} / {lines['G24']:.2f} / {lines['G25']:g}; "
        f"total {lines['total']:.2f}",
        file=sys.stderr,
    )


atexit.register(_print_summary)


if __name__ == "__main__":
    unittest.main()
