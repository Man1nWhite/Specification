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
        expected_j40 = "=" + "\n+".join(f"'{i}'!$O$16" for i in range(1, 18))
        self.assertEqual(ws["J40"].value, expected_j40)
        self.assertEqual(ws["J41"].value, "='Spare parts'!$O$21")

        app = ExcelApplication.open(WORKBOOK)
        app.sheet("1").set_value("D14", "EX-1")
        app.sheet("1").set_value("G14", 2)
        app.sheet("1").set_value("H14", "=ROUND(61000/1.22,2)")
        app.sheet("Spare parts").set_value("D19", "EX-1")
        app.sheet("Spare parts").set_value("H19", "=ROUND(61000/1.22,2)")
        app.application.Calculate()

        cab1 = app.sheet("1")
        self.assertAlmostEqual(cab1.value("H14"), 50000.0, places=2)
        self.assertAlmostEqual(cab1.value("N14"), 20000.0, places=2)
        self.assertAlmostEqual(cab1.value("O14"), 40000.0, places=2)
        self.assertAlmostEqual(cab1.value("H53"), 40000.0, places=2)
        self.assertAlmostEqual(cab1.value("H54"), 100000.0, places=2)
        # Delivery cost = 1% of cost = 400; customer delivery = ROUND(400/0.65,2) = 615.38 (w/ VAT 751.76).
        self.assertAlmostEqual(cab1.value("H57"), 400.0, places=2)
        self.assertAlmostEqual(cab1.value("J57"), 488.0, places=2)
        self.assertAlmostEqual(cab1.value("H58"), 615.38, places=2)
        self.assertAlmostEqual(cab1.value("J58"), 750.76, places=2)
        self.assertAlmostEqual(cab1.value("H59"), 60215.38, places=2)
        self.assertAlmostEqual(cab1.value("J60"), 122750.76, places=2)

        summary = app.sheet("Сводная спецификация")
        self.assertAlmostEqual(summary.value("K40"), 100000.0, places=2)
        self.assertAlmostEqual(summary.value("J40"), 40000.0, places=2)
        self.assertAlmostEqual(summary.value("O40"), 0.6, places=4)
        self.assertAlmostEqual(summary.value("K41"), 50000.0, places=2)
        self.assertAlmostEqual(summary.value("J41"), 20000.0, places=2)
        self.assertAlmostEqual(summary.value("O41"), 0.6, places=4)
        self.assertAlmostEqual(summary.value("J45"), 600.0, places=2)

        # Applying a customer discount keeps cost fixed and lowers margin honestly.
        app.sheet("Наценки-Скидки").set_value("I4", 0.2)
        app.application.Calculate()
        self.assertAlmostEqual(cab1.value("H53"), 40000.0, places=2)
        self.assertAlmostEqual(cab1.value("H54"), 80000.0, places=2)
        self.assertAlmostEqual(summary.value("J40"), 40000.0, places=2)
        self.assertAlmostEqual(summary.value("M40"), 80000.0, places=2)
        self.assertAlmostEqual(summary.value("O40"), 0.5, places=4)
        self.assertAlmostEqual(summary.value("J41"), 20000.0, places=2)
        self.assertAlmostEqual(summary.value("M41"), 40000.0, places=2)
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

    def test_uniform_headers_and_totals_across_sheets(self):
        wb = load_formulas()
        nvt_headers = ("H", "I", "J", "K")
        expected_headers = [wb["1"][f"{col}2"].value for col in nvt_headers]
        for sname in [str(i) for i in range(1, 18)]:
            ws = wb[sname]
            self.assertEqual(ws["C2"].value, "Наименование оборудования", sname)
            self.assertEqual(ws["D2"].value, "Позиция", sname)
            self.assertEqual(ws["C19"].value, "Наименование оборудования", sname)
            self.assertEqual(ws["D19"].value, "Позиция", sname)
            self.assertEqual([ws[f"{col}13"].value for col in nvt_headers], expected_headers, sname)
            self.assertEqual(ws["H14"].value, "=ROUND(0/1.22,2)", sname)
            self.assertEqual(ws["I14"].value, '=IFERROR(G14*H14,"")', sname)
            self.assertEqual(ws["I20"].value, '=IFERROR(G20*H20,"")', sname)
            self.assertEqual(ws["N14"].value, "=ROUND(H14*0.4,2)", sname)
            self.assertIsNone(ws["J16"].value, sname)
            self.assertEqual(ws["C53"].value, "Итоговая СЕБЕСТОИМОСТЬ оборудования Эксара для Эксары", sname)
            self.assertEqual(ws["H53"].value, "=O16", sname)
            self.assertEqual(ws["H54"].value, "=K16", sname)
            self.assertEqual(ws["J54"].value, "=H54*(1+I54)", sname)
            self.assertEqual(ws["C57"].value, "Доставка", sname)
            self.assertEqual(ws["H57"].value, "=ROUND((H51+H53+H55)*K57,2)", sname)
            self.assertEqual(ws["K57"].value, "='Сводная спецификация'!H45", sname)
            self.assertEqual(ws["C58"].value, "Доставка для Заказчика", sname)
            self.assertEqual(ws["H59"].value, "=(H52-H51)+(H54-H53)+(H56-H55)+(H58-H57)", sname)
            self.assertEqual(ws["J60"].value, "=ROUND(J52+J54+J56+J58,2)", sname)

        sp = wb["Spare parts"]
        self.assertEqual([sp[f"{col}18"].value for col in nvt_headers], expected_headers)
        self.assertEqual(sp["H19"].value, "=ROUND(0/1.22,2)")
        self.assertEqual(sp["I19"].value, '=IFERROR(G19*H19,"")')
        self.assertEqual(sp["I25"].value, '=IFERROR(G25*H25,"")')
        self.assertEqual(sp["N19"].value, "=ROUND(H19*0.4,2)")
        self.assertIsNone(sp["J21"].value)
        self.assertEqual(sp["H50"].value, "=O21")
        self.assertEqual(sp["H51"].value, "=K21")
        self.assertEqual(sp["H54"].value, "=ROUND((H48+H50+H52)*K54,2)")
        self.assertEqual(sp["K54"].value, "='Сводная спецификация'!H45")
        self.assertEqual(sp["C55"].value, "Доставка для Заказчика")
        self.assertEqual(sp["H56"].value, "=(H49-H48)+(H51-H50)+(H53-H52)+(H55-H54)")
        self.assertEqual(sp["J57"].value, "=ROUND(J49+J51+J53+J55,2)")

        sw = wb["SW(w.o.VAT)"]
        self.assertEqual([sw[f"{col}13"].value for col in nvt_headers], expected_headers)
        self.assertEqual(sw["I14"].value, '=IFERROR(G14*H14,"")')
        self.assertEqual(sw["I25"].value, '=IFERROR(G25*H25,"")')
        self.assertEqual(sw["J14"].value, "='Наценки-Скидки'!$I$7")
        for r in range(48, 54):
            self.assertEqual(sw[f"I{r}"].value, 0.22)
        self.assertEqual(sw["H50"].value, "=O21")
        self.assertEqual(sw["H51"].value, "=K21")
        self.assertEqual(sw["H54"].value, "=(H49-H48)+(H51-H50)+(H53-H52)")
        self.assertEqual(sw["J55"].value, "=ROUND(J49+J51+J53,2)")

        sv = wb["Сводная спецификация"]
        self.assertNotIn("/1.22", sv["K40"].value)
        self.assertEqual(sv["K41"].value, "='Spare parts'!I21")
        expected_j45 = "=" + "\n+".join([f"'{i}'!$H$57" for i in range(1, 18)] + ["'Spare parts'!$H$54"])
        self.assertEqual(sv["J45"].value, expected_j45)
        self.assertEqual(sv["N51"].value, "=IFERROR(SUM(N52,N56,N60,N64,N68,N72,N76,N80,N84),0)")
        self.assertEqual(sv["L89"].value, "=SUM(L37,L47,L51)*0.22")
        self.assertEqual(sv["N89"].value, "=SUM(N37,N47,N51)*0.22")
        for r in range(37, 91):
            self.assertEqual(sv[f"O{r}"].value, f"=IF(M{r}=0,0,($M{r}-$J{r})/$M{r})")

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
