"""Differential coverage for the VBA and Python specification engines."""

import unittest
import warnings
from pathlib import Path
from tempfile import TemporaryDirectory

import docx
import openpyxl
from pyopenvba.apps.excel import ExcelApplication

from generate_tkp import (
    UNRESOLVED,
    WorkbookError,
    _eval_cell,
    build_preview_rows,
    clean_text,
    demo_cells,
    format_number,
    format_qty,
    generate_tkp,
    populate_demo_workbook,
    read_tkp_data,
)

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"


def rows_in_both(cells, *, keep_formulas=False):
    """The preview of both engines for `cells` written into the shipped workbook.

    Text is written as text in both engines. A value that opens with "=" is
    text as well, unless `keep_formulas` leaves it as a formula: the Python
    engine then has no saved result to read and has to resolve it or say so.
    """
    app = ExcelApplication.open(WORKBOOK)
    wb = openpyxl.load_workbook(WORKBOOK, data_only=False)
    for sheet, ref, value in cells:
        formula = keep_formulas and isinstance(value, str) and value.startswith("=")
        if isinstance(value, str) and not formula:
            app.sheet(sheet).sheet.vba_get("Range", [ref]).vba_set("NumberFormat", "@")
        app.sheet(sheet).set_value(ref, value)
        wb[sheet][ref] = value
        if isinstance(value, str) and value.startswith("=") and not formula:
            wb[sheet][ref].data_type = "s"
    app.run("ОбновитьСпецификациюТКП")
    preview = app.sheet("Спец_ТКП")
    vba = []
    for row in range(2, 1000):
        values = tuple(preview.value(f"{letter}{row}") for letter in "ABCDEF")
        if values[0] is None:
            break
        vba.append(values)
    data = read_tkp_data(wb)
    python = build_preview_rows(data.sections)

    def normalise(rows):
        return [(a, b, c or "", d, q, mark) for a, b, c, d, q, mark in rows]

    return normalise(vba), normalise(python), data


class EngineTests(unittest.TestCase):
    def test_complete_demo(self):
        cells = [cell for cell in demo_cells() if cell[0] != "Наценки-Скидки"]
        vba, python, data = rows_in_both(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(data.total_items, 16)
        self.assertEqual(vba, python)

    def test_caption_order_repeats_and_rows_below_48(self):
        cells = [
            ("1", "B1", "Спецификация оборудования 3-х поставщиков"),
            ("1", "B18", "Спецификация оборудования НВТ"),
            ("1", "B24", "Спецификация оборудования НВТ"),
            ("1", "B58", "Спецификация оборудования Эксара"),
            ("1", "C4", "First"), ("1", "D4", "A"), ("1", "G4", 1),
            ("1", "C20", "Second"), ("1", "D20", "B"), ("1", "G20", 2),
            ("1", "C25", "Third"), ("1", "D25", "C"), ("1", "G25", 3),
            ("1", "C59", "Fourth"), ("1", "D59", "D"), ("1", "G59", 4),
        ]
        vba, python, _ = rows_in_both(cells)
        self.assertEqual(vba, python)
        self.assertEqual([r[1] for r in python if r[5] == "H"], [
            "Шкафное оборудование ПТК (шкаф 1)", "Оборудование ПТК (шкаф 1)",
            "Оборудование ПТК (шкаф 1)", "Телекоммуникационное оборудование для АСУ ТП (шкаф 1)",
        ])
        self.assertEqual([r[1] for r in python if r[5] == "I"], ["First", "Second", "Third", "Fourth"])

    def test_text_quantities_and_articles(self):
        cells = []
        values = ("3,5", "3.5", " 4 ", "1_000", "inf", "1e3", "2,5,1", "１２", ".5")
        articles = ("0441504", "1-2", "=article")
        for row, value in zip(range(20, 29), values, strict=True):
            article = articles[(row - 20) % len(articles)]
            cells.extend([("1", f"C{row}", f"Item {row}"), ("1", f"D{row}", article),
                          ("1", f"G{row}", value)])
        vba, python, _ = rows_in_both(cells)
        self.assertEqual(vba, python)
        self.assertEqual([r[4] for r in python if r[5] == "I"], [3.5, 3.5, 4, 0.5])
        self.assertEqual([r[2] for r in python if r[5] == "I"],
                         ["0441504", "1-2", "=article", "=article"])

    def test_unknown_caption_clears_vba_preview_and_rejects_python(self):
        app = ExcelApplication.open(WORKBOOK)
        wb = openpyxl.load_workbook(WORKBOOK)
        cells = [("1", "C4", "first"), ("1", "D4", "A"), ("1", "G4", 2),
                 ("1", "B18", "Спецификация оборудования 3-х поставшиков")]
        for sheet, ref, value in cells:
            app.sheet(sheet).set_value(ref, value)
            wb[sheet][ref] = value
        app.run("ОбновитьСпецификациюТКП")
        self.assertIsNone(app.sheet("Спец_ТКП").value("A2"))
        self.assertIn("поставшиков", app.dialogs[-1][1])
        with self.assertRaisesRegex(WorkbookError, "поставшиков"):
            read_tkp_data(wb)

    def test_quantity_formatting_in_both_engines(self):
        app = ExcelApplication.open(WORKBOOK)
        for value in (1, 2.5, 0.3, 1 / 3, 1.0000005, 1.0000015, 1234567.5, 10000000.5):
            self.assertEqual(app.run("ТекстКоличества", value), format_qty(value))

    def test_clean_text_in_both_engines(self):
        """Both engines normalise a cell the same way, whatever the locale."""
        app = ExcelApplication.open(WORKBOOK)
        for value in (
            2.5, 3, 1e-07, 4e-07, 1.2345678901234567, -0.5,
            "  Модуль  ", "\u00a0Модуль\u00a0", "Мод\u00a0уль", "a\tb", "a\nb", "", "\u00a0",
            1234567.5, 100, 0.000123, "-0",
        ):
            with self.subTest(value=value):
                self.assertEqual(app.run("ЧистыйТекст", value), clean_text(value))

    def test_proposal_number_in_both_engines(self):
        app = ExcelApplication.open(WORKBOOK)
        for value in ("104/1 от 16.10.2026", "№ 5", "", "  7 ", "№", "№  8"):
            with self.subTest(value=value):
                self.assertEqual(app.run("НомерПредложения", value), format_number(value))

    def test_nbsp_edges_of_a_description_do_not_reach_the_preview(self):
        vba, python, data = rows_in_both(
            [("1", "C4", "\u00a0Модуль\u00a0"), ("1", "D4", "art"), ("1", "G4", 1)]
        )
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        self.assertEqual(python[-1][1], "Модуль")

    def test_word_quantity_uses_decimal_comma(self):
        wb = openpyxl.load_workbook(WORKBOOK)
        populate_demo_workbook(wb)
        wb["1"]["G4"] = 2.5
        with TemporaryDirectory() as tmp:
            output = Path(tmp) / "result.docx"
            generate_tkp(wb, output_path=output)
            table = docx.Document(output).tables[2]
            row = next(r for r in table.rows if r.cells[2].text.strip() == "АРКС400-ДВ-32")
            self.assertEqual(row.cells[4].text.strip(), "2,5")


class SparePartsRollupTests(unittest.TestCase):
    """The Spare parts quantity: =ROUNDUP((SUMIF(...)+...)/10,0) over the cabinets.

    The preview demo overwrites every Spare parts quantity with a literal, so
    these tests leave the real formula in place: the workbook engine evaluates
    it, and the Python generator has to arrive at the same number.
    """

    @staticmethod
    def _workbooks():
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
            formulas = openpyxl.load_workbook(WORKBOOK, data_only=False)
            values = openpyxl.load_workbook(WORKBOOK, data_only=True)
        return values, formulas

    @staticmethod
    def _fill(wb, criterion, rows, row=3):
        """Write the article of the Spare parts row and the cabinet rows it sums."""
        wb["Spare parts"][f"D{row}"] = criterion
        for sheet, candidate_row, article, qty in rows:
            wb[sheet][f"D{candidate_row}"] = article
            wb[sheet][f"G{candidate_row}"] = qty

    @classmethod
    def _rollup(cls, wb, criterion, rows, row=3):
        """The Spare parts quantity of `row`, with no cached value to fall back on."""
        cls._fill(wb, criterion, rows, row)
        spare = wb["Spare parts"]
        return _eval_cell(spare, spare, wb, wb, row, 7)

    @classmethod
    def _rollup_with_cache(cls, values, formulas, criterion, rows, row=3):
        """The same quantity when the workbook carries the values Excel saved.

        A formula goes into the formula book only: the value book is what Excel
        saved, and a formula nobody calculated leaves no value behind there.
        """
        cls._fill(formulas, criterion, rows, row)
        cls._fill(
            values,
            criterion,
            [
                (sheet, candidate_row, article, qty)
                for sheet, candidate_row, article, qty in rows
                if not (str(article).startswith("=") or str(qty).startswith("="))
            ],
            row,
        )
        return _eval_cell(
            values["Spare parts"], formulas["Spare parts"], values, formulas, row, 7
        )

    def _spare_item(self, rows):
        """The preview row the Spare parts position ends up in."""
        return next(row for row in rows if row[5] == "I" and row[1] == "ART-X")

    def test_integer_quantities_across_three_cabinets(self):
        cells = [
            ("Spare parts", "D3", "ART-X"),
            ("1", "C4", "Модуль"), ("1", "D4", "ART-X"), ("1", "G4", 3),
            ("2", "C4", "Модуль"), ("2", "D4", "ART-X"), ("2", "G4", 4),
            ("3", "C4", "Модуль"), ("3", "D4", "ART-X"), ("3", "G4", 5),
        ]
        vba, python, data = rows_in_both(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        # 12 units in the cabinets make two spare sets of ten.
        self.assertEqual(self._spare_item(python)[4], 2)
        self.assertEqual([section.title for section in data.sections][-1], "ЗИП")

    def test_float_boundary_of_ten_is_one_set(self):
        """Ten units make one set, however binary floating point adds them up."""
        # 1.1 + 1.3 + 3.4 + 1.4 + 1.4 + 1.4 is exactly 10 as decimal numbers
        # and 10.000000000000002 as binary floats, which would round up to 2.
        cells = [("Spare parts", "D3", "ART-X")]
        for sheet, row, qty in (
            ("1", 4, 1.1), ("1", 5, 1.3), ("1", 6, 3.4),
            ("2", 4, 1.4), ("2", 5, 1.4), ("2", 6, 1.4),
        ):
            cells += [
                (sheet, f"C{row}", "Модуль"),
                (sheet, f"D{row}", "ART-X"),
                (sheet, f"G{row}", qty),
            ]
        vba, python, data = rows_in_both(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        self.assertEqual(self._spare_item(python)[4], 1)
        self.assertEqual([section.title for section in data.sections][-1], "ЗИП")

    def test_trailing_space_in_the_cabinet_article_does_not_match(self):
        cells = [
            ("Spare parts", "D3", "ART-X"),
            ("1", "C4", "Модуль"), ("1", "D4", "ART-X "), ("1", "G4", 5),
        ]
        vba, python, data = rows_in_both(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        # SUMIF compares the article verbatim, so nothing rolls up and the
        # empty Spare parts row does not open a section of its own.
        self.assertNotIn("ЗИП", [section.title for section in data.sections])
        self.assertEqual([row[4] for row in python if row[5] == "I"], [5])

    def test_evaluator_agrees_with_excel_on_plain_articles(self):
        rows = [("1", 4, "ART-X", 5)]
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", rows), 1)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", [("1", 4, "ART-X", 10)]), 1)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", [("1", 4, "ART-X", 11)]), 2)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", [("1", 4, "ART-X", 0)]), 0)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", [("1", 4, "OTHER", 5)]), 0)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", []), 0)
        # Case-insensitive, and the quantities of every cabinet sheet add up.
        self.assertEqual(
            self._rollup(openpyxl.load_workbook(WORKBOOK), "art-x", [("1", 4, "ART-X", 3), ("2", 4, "ART-X", 7)]),
            1,
        )
        # An article with a line break is still compared verbatim.
        self.assertEqual(
            self._rollup(openpyxl.load_workbook(WORKBOOK), "A\nB", [("1", 4, "A\nB", 5)]), 1
        )
        # The decimal sum of 0.2 + 0.2 + 0.2 + 9.4 is exactly 10.
        self.assertEqual(
            self._rollup(
                openpyxl.load_workbook(WORKBOOK),
                "ART-X",
                [("1", 4, "ART-X", 0.2), ("1", 5, "ART-X", 0.2), ("2", 4, "ART-X", 0.2), ("3", 4, "ART-X", 9.4)],
            ),
            1,
        )
        # So is 1.1 + 1.3 + 3.4 + 1.4 + 1.4 + 1.4, which binary floating
        # point adds up to 10.000000000000002.
        self.assertEqual(
            self._rollup(
                openpyxl.load_workbook(WORKBOOK),
                "ART-X",
                [
                    ("1", 4, "ART-X", 1.1), ("1", 5, "ART-X", 1.3), ("1", 6, "ART-X", 3.4),
                    ("2", 4, "ART-X", 1.4), ("2", 5, "ART-X", 1.4), ("2", 6, "ART-X", 1.4),
                ],
            ),
            1,
        )
        # Excel reads the result of =0.1+0.2 as 0.3, not as 0.30000000000000004.
        self.assertEqual(
            self._rollup(
                openpyxl.load_workbook(WORKBOOK),
                "ART-X",
                [("1", 4, "ART-X", 9.7), ("2", 4, "ART-X", 0.1 + 0.2)],
            ),
            1,
        )
        # A trailing space on either side is a different article.
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X", [("1", 4, "ART-X ", 5)]), 0)
        self.assertEqual(self._rollup(openpyxl.load_workbook(WORKBOOK), "ART-X ", [("1", 4, "ART-X", 5)]), 0)

    def test_wildcard_operator_and_numeric_criteria_are_left_to_excel(self):
        """What Excel makes of a criterion that is not plain text."""
        criteria = ["A*1", "A?1", "A~1", "=AX1", ">A", "<B", "0441504"]
        cells = [("Spare parts", f"D{row}", criterion) for row, criterion in enumerate(criteria, 3)]
        cells += [
            ("1", "C4", "Модуль"), ("1", "D4", "AX1"), ("1", "G4", 5),
            ("1", "C5", "Модуль"), ("1", "D5", "A1"), ("1", "G5", 5),
            ("1", "C6", "Модуль"), ("1", "D6", "0441504"), ("1", "G6", 5),
        ]
        vba, python, data = rows_in_both(cells)
        # A*1 and A?1 are patterns that match AX1 and A1, =AX1 compares for
        # equality, >A matches the two articles that start with A, <B all
        # three, and 0441504 is a number that finds the article looking like
        # it. A~1 matches nothing, so that row drops out. Ten units make one
        # set, fifteen make two.
        self.assertEqual([row[4] for row in vba if row[5] == "I"], [5, 5, 5, 1, 1, 1, 1, 2, 1])
        # The Python engine imitates none of that: it leaves each quantity to
        # the result Excel saved and names the cell instead.
        self.assertEqual([row[4] for row in python if row[5] == "I"], [5, 5, 5])
        self.assertEqual(
            [issue.split(":")[0] for issue in data.issues],
            [f"Spare parts!G{row}" for row in range(3, 10)],
        )

    def test_unresolved_cabinet_formulas_are_left_to_excel(self):
        cells = [
            ("Spare parts", "D3", "ART-X"),
            ("1", "C4", "Модуль"), ("1", "D4", '=UPPER("art-x")'), ("1", "G4", "=2+3"),
        ]
        vba, python, data = rows_in_both(cells, keep_formulas=True)
        # Excel resolves both cabinet formulas and rolls the five units up.
        self.assertEqual([row[4] for row in vba if row[5] == "I"], [5, 1])
        # Without a saved cache the Python engine resolves neither formula; it
        # names every cell it could not resolve rather than guess a quantity.
        self.assertEqual([row[4] for row in python if row[5] == "I"], [])
        self.assertEqual(
            [issue.split(":")[0] for issue in data.issues],
            ["1!G4", "Spare parts!G3"],
        )

    def test_wildcard_operator_and_numeric_articles_defer_to_excel(self):
        """SUMIF reads these criteria as patterns, comparisons or numbers."""
        for criterion in ("A*1", "A?1", "A~1", "=10", ">5", "<5", "0441504", "1e3", 441504, True):
            with self.subTest(criterion=criterion):
                values, formulas = self._workbooks()
                values["Spare parts"]["G3"] = None
                self.assertIs(
                    self._rollup_with_cache(values, formulas, criterion, [("1", 4, "AX1", 5)]),
                    UNRESOLVED,
                )
                # With a result Excel saved, that result is the answer.
                values["Spare parts"]["G3"] = 3
                self.assertEqual(
                    self._rollup_with_cache(values, formulas, criterion, [("1", 4, "AX1", 5)]),
                    3,
                )

    def test_unresolved_cabinet_cell_defers_to_excel(self):
        for article, qty in (("=SOMETHING()", 5), ("ART-X", "=1+1"), (True, 5)):
            with self.subTest(article=article, qty=qty):
                values, formulas = self._workbooks()
                values["Spare parts"]["G3"] = None
                self.assertIs(
                    self._rollup_with_cache(values, formulas, "ART-X", [("1", 4, article, qty)]),
                    UNRESOLVED,
                )
                values["Spare parts"]["G3"] = 2
                self.assertEqual(
                    self._rollup_with_cache(values, formulas, "ART-X", [("1", 4, article, qty)]),
                    2,
                )

    def test_row_without_an_article_rolls_nothing_up(self):
        values, formulas = self._workbooks()
        values["Spare parts"]["G3"] = None
        self.assertEqual(
            self._rollup_with_cache(values, formulas, None, [("1", 4, None, 5)]), 0
        )
        self.assertEqual(
            self._rollup_with_cache(values, formulas, "", [("1", 4, "", 5)]), 0
        )
