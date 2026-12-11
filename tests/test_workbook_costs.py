"""Regression checks for the workbook's cost links, using isolated test inputs.

These tests don't certify commercial prices or VAT; an estimator must recalculate
and review a real populated workbook in Excel before it is used.
"""

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import openpyxl
from pyopenvba.apps.excel import ExcelApplication

from tests._helpers import WORKBOOK, load_workbook_quiet


def load_formulas():
    return load_workbook_quiet(WORKBOOK)


class WorkbookCostTests(unittest.TestCase):
    def test_work_costs_align_with_all_nine_input_rows(self):
        wb = load_formulas()
        ws = wb["Сводная спецификация"]
        for index in range(9):
            self.assertEqual(ws[f"J{55 + index * 4}"].value, f"=G{21 + index}")
            group = 52 + index * 4
            self.assertEqual(ws[f"I{group}"].value, f"=I{21 + index}")
            self.assertEqual(ws[f"J{group}"].value, f"=SUM(J{group + 1}:J{group + 3})")
        self.assertEqual(ws["L52"].value, "=SUM(L53:L55)")
        self.assertIn("J68", ws["J51"].value)
        self.assertIn("J51", ws["J88"].value)

    def test_exara_costs_default_to_sixty_percent_project_profit(self):
        wb = load_formulas()
        ws = wb["Сводная спецификация"]
        self.assertEqual(ws["J40"].value, "=ROUND(K40*0.4,2)")
        self.assertEqual(ws["J41"].value, "=ROUND(K41*0.4,2)")

        app = ExcelApplication.open(WORKBOOK)
        app.sheet("1").set_value("D14", "EX-1")
        app.sheet("1").set_value("G14", 2)
        app.sheet("1").set_value("H14", 61000)
        app.sheet("Spare parts").set_value("D19", "EX-1")
        app.sheet("Spare parts").set_value("G19", 2)
        app.sheet("Spare parts").set_value("H19", 61000)
        app.application.Calculate()

        summary = app.sheet("Сводная спецификация")
        # H14 is entered without VAT now, so K40 adds the rows up as they are.
        self.assertAlmostEqual(summary.value("K40"), 122000.0, places=2)
        self.assertAlmostEqual(summary.value("J40"), 48800.0, places=2)
        self.assertAlmostEqual(summary.value("O40"), 0.6, places=4)
        # The spare-parts block mirrors the equipment sheets: H19 is entered
        # without VAT, so K41 no longer divides by 1.22.
        self.assertAlmostEqual(summary.value("K41"), 122000.0, places=2)
        self.assertAlmostEqual(summary.value("J41"), 48800.0, places=2)
        self.assertAlmostEqual(summary.value("O41"), 0.6, places=4)

        # Applying a customer discount keeps cost fixed and lowers margin honestly.
        app.sheet("Наценки-Скидки").set_value("I4", 0.2)
        app.application.Calculate()
        self.assertAlmostEqual(summary.value("J40"), 48800.0, places=2)
        self.assertAlmostEqual(summary.value("M40"), 97600.0, places=2)
        self.assertAlmostEqual(summary.value("O40"), 0.5, places=4)
        self.assertAlmostEqual(summary.value("J41"), 48800.0, places=2)
        self.assertAlmostEqual(summary.value("M41"), 97600.0, places=2)
        self.assertAlmostEqual(summary.value("O41"), 0.5, places=4)

    def test_pricebook_aio3_descriptions_match_channel_counts_and_signals(self):
        wb = load_formulas()
        book = wb["PriceBook_PLC"]
        # Read to the book's real last row, not a hard-coded 78: the list grows
        # (it went $77 -> $79 when two 160k licence rows were added), and a fixed
        # bound silently stops covering the newest articles.
        by_article = {
            book.cell(row, 2).value: book.cell(row, 3).value
            for row in range(5, book.max_row + 1)
            if book.cell(row, 2).value is not None
        }
        base_expected = {
            "АРКС400.AIO.3.00/6.CLU2": (
                "Модуль аналогового ввода-вывода 6 каналов вывода "
                "(0…20 мА, 4…20 мА, 0…5 мА, 0…10 В) "
                "в комплекте с клеммным модулем АРКС400.CLU2."
            ),
            "АРКС400.AIO.3.12/4.CLU2": (
                "Модуль аналогового ввода-вывода до 12 каналов ввода "
                "в 6 гальванически развязанных группах, в каждой: по 2 канала ТП/мВ "
                "или 1 канал ТСП/NTC/Rп; 4 канала вывода (0…20 мА, 4…20 мА, 0…5 мА, 0…10 В), "
                "в комплекте с клеммным модулем АРКС400.CLU2."
            ),
            "АРКС400.AIO.3.12/6.CLU2": (
                "Модуль аналогового ввода-вывода до 12 каналов ввода "
                "в 6 гальванически развязанных группах, в каждой: по 2 канала ТП/мВ "
                "или 1 канал ТСП/NTC/Rп; 6 каналов вывода (0…20 мА, 4…20 мА, 0…5 мА, 0…10 В), "
                "в комплекте с клеммным модулем АРКС400.CLU2."
            ),
        }
        for article, expected in base_expected.items():
            self.assertEqual(by_article[article], expected)
            # The `-variant repeats the same text with the moisture-proof note
            # appended after a semicolon, replacing the sentence's full stop.
            self.assertEqual(
                by_article[f"{article}`"],
                f"{expected[:-1]}; имеет влагозащитное покрытие",
            )

    def test_discounted_cabinet_and_license_references(self):
        wb = load_formulas()
        self.assertEqual(wb["3"]["H56"].value, "=K48")
        license_sheet = wb["Конфигуратор лицензии"]
        self.assertEqual(license_sheet["G4"].value, "=G12*(1-$F$3)")
        for row in range(5, 11):
            self.assertEqual(license_sheet[f"G{row}"].value, f"=G$4*(1-$F{row})")

    def test_workbook_requests_full_recalculation(self):
        wb = load_formulas()
        self.assertEqual(wb.calculation.calcMode, "auto")
        self.assertTrue(wb.calculation.fullCalcOnLoad)
        self.assertTrue(wb.calculation.forceFullCalc)
        with ZipFile(WORKBOOK) as z:
            self.assertNotIn("xl/calcChain.xml", z.namelist())
        cached = load_workbook_quiet(WORKBOOK, data_only=True)
        # Old total is not presented to a non-recalculating reader as a current price.
        self.assertIsNone(cached["Сводная спецификация"]["J88"].value)
        self.assertIsNone(cached["3"]["H56"].value)

    def test_recalculate_cost_scenarios_with_actual_formulas(self):
        source = load_formulas()
        wb = openpyxl.Workbook()
        summary = wb.active
        summary.title = "Сводная спецификация"
        pricing = wb.create_sheet("Наценки-Скидки")
        pricing["F7"] = 0.35
        pricing["I9"] = 0
        costs = (100, 200, 300, 400, 300000, 600, 700, 800, 900)
        for index, cost in enumerate(costs):
            row = 21 + index
            summary[f"G{row}"] = cost
            summary[f"J{row}"] = 0
            summary[f"M{row}"] = 0
        for row in range(51, 89):
            for col in "JKLMN":
                addr = f"{col}{row}"
                if source[summary.title][addr].data_type == "f":
                    summary[addr] = source[summary.title][addr].value
        for addr in ("J37", "J47", "K37", "K47", "L37", "L47", "M37", "M47", "N37", "N47"):
            summary[addr] = 0
        cab = wb.create_sheet("3")
        cab["I48"], cab["K48"], cab["I56"] = 1000, 800, 0.22
        for addr in ("H56", "J56"):
            cab[addr] = source["3"][addr].value
        lic = wb.create_sheet("Конфигуратор лицензии")
        lic["F3"], lic["G12"] = 0.1, 100
        for row in range(5, 11):
            lic[f"F{row}"] = 0.2
        for row in range(4, 11):
            lic[f"G{row}"] = source[lic.title][f"G{row}"].value
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "calculation.xlsx"
            wb.save(path)
            app = ExcelApplication.open(path)
            result = app.sheet("Сводная спецификация")
            # openpyxl writes empty caches; changing inputs marks dependent formulas
            # dirty in pyopenvba, just as editing inputs does in Excel.
            for index, cost in enumerate(costs):
                result.set_value(f"G{21 + index}", cost)
                result.set_value(f"J{21 + index}", 0)
                result.set_value(f"M{21 + index}", 0)
            for addr in ("J37", "J47", "K37", "K47", "L37", "L47", "M37", "M47", "N37", "N47"):
                result.set_value(addr, 0)
            app.sheet("Наценки-Скидки").set_value("F7", 0.35)
            app.sheet("Наценки-Скидки").set_value("I9", 0)
            app.sheet("3").set_value("K48", 800)
            app.sheet("3").set_value("I56", 0.22)
            app.sheet(lic.title).set_value("F3", 0.1)
            app.sheet(lic.title).set_value("G12", 100)
            for row in range(5, 11):
                app.sheet(lic.title).set_value(f"F{row}", 0.2)
            app.application.Calculate()
            for index, cost in enumerate(costs):
                self.assertEqual(result.value(f"J{55 + 4 * index}"), cost)
                self.assertEqual(result.value(f"J{52 + 4 * index}"), cost)
            self.assertEqual(result.value("J51"), sum(costs))
            self.assertEqual(result.value("J88"), sum(costs))
            self.assertAlmostEqual(result.value("K68"), 461538.46, places=2)
            self.assertAlmostEqual(result.value("L52"), 53.85, places=2)
            self.assertEqual(app.sheet("3").value("H56"), 800)
            self.assertAlmostEqual(app.sheet("3").value("J56"), 976, places=2)
            self.assertAlmostEqual(app.sheet(lic.title).value("G4"), 90, places=2)
            for row in range(5, 11):
                self.assertAlmostEqual(app.sheet(lic.title).value(f"G{row}"), 72, places=2)
