"""The Python subset of the Spare parts SUMIF/ROUNDUP roll-up.

The formula is the one the workbook actually ships: one SUMIF per cabinet
sheet, summed and rounded up to whole tens. These tests pin the behaviour
that used to diverge from Excel: binary-float overshoot, verbatim string
comparison, and criteria Excel interprets (wildcards, operators, numbers).
"""

from __future__ import annotations

import unittest

import openpyxl

from generate_tkp import UNRESOLVED, _eval_cell


def rollup_formula(row: int) -> str:
    terms = "+".join(f"SUMIF('{name}'!$D$3:$D$100,D{row},'{name}'!$G$3:$G$100)" for name in range(1, 18))
    return f"=ROUNDUP(({terms})/10,0)"


def rollup_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name in range(1, 18):
        wb.create_sheet(str(name))
    spare = wb.create_sheet("Spare parts")
    spare["D3"] = "ART-1"
    spare["G3"] = rollup_formula(3)
    return wb


def evaluate(wb, row: int = 3, col: int = 7):
    spare = wb["Spare parts"]
    return _eval_cell(spare, spare, wb, wb, row, col)


class SparePartsRollupTests(unittest.TestCase):
    def test_integer_sums_round_up_to_tens(self):
        wb = rollup_workbook()
        wb["1"]["D4"], wb["1"]["G4"] = "ART-1", 5
        wb["2"]["D4"], wb["2"]["G4"] = "ART-1", 5
        self.assertEqual(evaluate(wb), 1)
        wb["3"]["D4"], wb["3"]["G4"] = "ART-1", 1
        self.assertEqual(evaluate(wb), 2)

    def test_fractional_sum_does_not_overshoot_an_integer_ten(self):
        wb = rollup_workbook()
        for sheet, row, qty in (("1", 4, 0.2), ("2", 5, 0.2), ("3", 6, 0.2), ("4", 7, 9.4)):
            wb[sheet][f"D{row}"] = "ART-1"
            wb[sheet][f"G{row}"] = qty
        self.assertEqual(evaluate(wb), 1)

    def test_trailing_space_candidate_does_not_match(self):
        wb = rollup_workbook()
        wb["1"]["D4"], wb["1"]["G4"] = "ART-1 ", 10
        self.assertEqual(evaluate(wb), 0)

    def test_criterion_is_matched_verbatim_case_insensitively(self):
        wb = rollup_workbook()
        wb["Spare parts"]["D3"] = "art-1"
        wb["1"]["D4"], wb["1"]["G4"] = "ART-1", 10
        self.assertEqual(evaluate(wb), 1)
        # A trailing space in the criterion is significant too, exactly as in
        # SUMIF; clean_text() would have hidden this difference.
        wb["Spare parts"]["D3"] = "ART-1 "
        self.assertEqual(evaluate(wb), 0)
        wb["1"]["D4"] = "ART-1 "
        self.assertEqual(evaluate(wb), 1)

    def test_wildcard_and_operator_criteria_fall_back_to_cache(self):
        for article in ("A*1", "A?1", "=10", ">5"):
            with self.subTest(article=article):
                wb = rollup_workbook()
                wb["Spare parts"]["D3"] = article
                wb["1"]["D4"], wb["1"]["G4"] = article, 10
                self.assertIs(evaluate(wb), UNRESOLVED)

                values = openpyxl.Workbook()
                values.remove(values.active)
                values.create_sheet("Spare parts")["G3"] = 7
                self.assertEqual(
                    _eval_cell(
                        values["Spare parts"],
                        wb["Spare parts"],
                        values,
                        wb,
                        3,
                        7,
                    ),
                    7,
                )

    def test_numeric_looking_article_does_not_silently_coerce(self):
        wb = rollup_workbook()
        wb["Spare parts"]["D3"] = "0441504"
        wb["1"]["D4"], wb["1"]["G4"] = 441504, 10
        self.assertIs(evaluate(wb), UNRESOLVED)

        values = openpyxl.Workbook()
        values.remove(values.active)
        values.create_sheet("Spare parts")["G3"] = 0
        self.assertEqual(
            _eval_cell(values["Spare parts"], wb["Spare parts"], values, wb, 3, 7),
            0,
        )

    def test_numeric_cell_criterion_falls_back_or_is_unresolved(self):
        wb = rollup_workbook()
        wb["Spare parts"]["D3"] = 441504
        wb["1"]["D4"], wb["1"]["G4"] = 441504, 10
        self.assertIs(evaluate(wb), UNRESOLVED)
        values = openpyxl.Workbook()
        values.remove(values.active)
        values.create_sheet("Spare parts")["G3"] = 4
        self.assertEqual(
            _eval_cell(values["Spare parts"], wb["Spare parts"], values, wb, 3, 7),
            4,
        )

    def test_unresolved_quantity_in_referenced_sheet_is_not_ignored(self):
        wb = rollup_workbook()
        wb["1"]["D4"], wb["1"]["G4"] = "ART-1", "=2+3"
        self.assertIs(evaluate(wb), UNRESOLVED)


if __name__ == "__main__":
    unittest.main()
