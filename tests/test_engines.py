"""Differential coverage for the VBA and Python specification engines."""

import shutil
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import docx
import openpyxl
from pyopenvba.apps.excel import ExcelApplication

from generate_tkp import (
    WorkbookError,
    clean_text,
    demo_cells,
    format_number,
    format_qty,
    generate_tkp,
    populate_demo_workbook,
    read_tkp_data,
)
from tests._helpers import WORKBOOK, load_workbook_quiet, run_both_engines


def cells_map(cells):
    """Turn a (sheet, ref, value) list into the sheet -> {ref: value} mapping."""
    mapping = {}
    for sheet, ref, value in cells:
        mapping.setdefault(sheet, {})[ref] = value
    return mapping


class EngineTests(unittest.TestCase):
    def test_complete_demo(self):
        cells = [cell for cell in demo_cells() if cell[0] != "Наценки-Скидки"]
        vba, python, data = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(data.issues, [])
        self.assertEqual(data.total_items, 16)
        self.assertEqual(vba, python)

    def test_caption_order_repeats_and_rows_below_48(self):
        cells = [
            ("1", "B1", "Спецификация оборудования 3-х поставщиков"),
            ("1", "B18", "Спецификация оборудования НВТ"),
            ("1", "B24", "Спецификация оборудования НВТ"),
            ("1", "B58", "Спецификация оборудования Эксара"),
            ("1", "C4", "First"),
            ("1", "D4", "A"),
            ("1", "G4", 1),
            ("1", "C20", "Second"),
            ("1", "D20", "B"),
            ("1", "G20", 2),
            ("1", "C25", "Third"),
            ("1", "D25", "C"),
            ("1", "G25", 3),
            ("1", "C59", "Fourth"),
            ("1", "D59", "D"),
            ("1", "G59", 4),
        ]
        vba, python, _ = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(vba, python)
        self.assertEqual(
            [r[1] for r in python if r[5] == "H"],
            [
                "Шкафное оборудование ПТК (шкаф 1)",
                "Оборудование ПТК (шкаф 1)",
                "Оборудование ПТК (шкаф 1)",
                "Телекоммуникационное оборудование для АСУ ТП (шкаф 1)",
            ],
        )
        self.assertEqual([r[1] for r in python if r[5] == "I"], ["First", "Second", "Third", "Fourth"])

    def test_text_quantities_and_articles(self):
        cells = []
        values = ("3,5", "3.5", " 4 ", "1_000", "inf", "1e3", "2,5,1", "１２", ".5")
        articles = ("0441504", "1-2", "=article")
        for row, value in zip(range(20, 29), values, strict=True):
            article = articles[(row - 20) % len(articles)]
            cells.extend([("1", f"C{row}", f"Item {row}"), ("1", f"D{row}", article), ("1", f"G{row}", value)])
        vba, python, _ = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(vba, python)
        self.assertEqual([r[4] for r in python if r[5] == "I"], [3.5, 3.5, 4, 0.5])
        self.assertEqual([r[2] for r in python if r[5] == "I"], ["0441504", "1-2", "=article", "=article"])

    def test_unknown_caption_clears_vba_preview_and_rejects_python(self):
        app = ExcelApplication.open(WORKBOOK)
        wb = load_workbook_quiet(WORKBOOK)
        cells = [
            ("1", "C4", "first"),
            ("1", "D4", "A"),
            ("1", "G4", 2),
            ("1", "B18", "Спецификация оборудования 3-х поставшиков"),
        ]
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

    def test_word_quantity_uses_decimal_comma(self):
        wb = load_workbook_quiet(WORKBOOK)
        populate_demo_workbook(wb)
        wb["1"]["G4"] = 2.5
        with TemporaryDirectory() as tmp:
            output = Path(tmp) / "result.docx"
            generate_tkp(wb, output_path=output)
            doc = docx.Document(output)
            table = next(
                t for t in doc.tables if "Наименование и техническая характеристика" in t.rows[0].cells[1].text
            )
            row = next(r for r in table.rows if r.cells[2].text.strip() == "АРКС400-ДВ-32")
            self.assertEqual(row.cells[4].text.strip(), "2,5")

    def test_pricebook_lookup_matches_both_engines(self):
        """A blank or unknown article resolves to "" through the price book.

        Regression: the shipped lookups used to be broken INDEX(#REF!) formulas
        with a known empty result. They now point at PriceBook_PLC, whose price
        columns are empty until the owner pastes them back, so a lookup must
        never stop the build — and both engines must agree on every branch.
        """
        article = "АРКС400.P410"
        # Only D (article) and G (quantity) are written; C keeps the workbook's
        # own lookup formula, which is what this test is about.
        cells = [("1", "D4", article), ("1", "G4", 1), ("1", "D5", "NO-SUCH-ARTICLE"), ("1", "G5", 2)]
        vba, python, data = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        # D4 names come from the price book, D5 has no match and falls back to
        # the article (the engines' established behaviour for a blank name).
        by_article = {row[2]: row[1] for row in python if row[5] == "I"}
        self.assertTrue(by_article[article].startswith("Процессорный модуль"))
        self.assertEqual(by_article["NO-SUCH-ARTICLE"], "NO-SUCH-ARTICLE")

    # ------------------------------------------------------------------ #10
    @staticmethod
    def _zip_item_qty(rows, article):
        """The quantity of the item under the «ЗИП» group header.

        The same article also appears in the cabinet sections, so the lookup is
        anchored to the ЗИП group rather than matching the first item by article.
        """
        for index, (_, desc, _, _, _, mark) in enumerate(rows):
            if mark == "H" and desc == "ЗИП":
                item = rows[index + 1]
                assert item[5] == "I" and item[2] == article, item
                return item[4]
        raise AssertionError("no ЗИП section in the preview")

    def test_spare_parts_rollup_matches_excel(self):
        """The real ROUNDUP(SUMIF(...)/10,0) rollup agrees with the VBA engine.

        Cabinet quantities on sheets 1-3 sum to 11, so the spare-parts pack count
        is ceil(11/10) = 2. The shipped formula (all 17 cabinets) is kept intact.
        """
        article = "АРКС400-ЦП-01"
        cells = [
            ("1", "D3", article),
            ("1", "G3", 4),
            ("2", "D3", article),
            ("2", "G3", 3),
            ("3", "D3", article),
            ("3", "G3", 4),
            ("Spare parts", "D3", article),
            ("Spare parts", "F3", "шт."),
        ]
        vba, python, data = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        self.assertEqual(self._zip_item_qty(python, article), 2)
        self.assertEqual(self._zip_item_qty(vba, article), 2)

    def test_spare_parts_rollup_float_boundary(self):
        """0.2+0.2+0.2+9.4 lands on 10 and rounds up to one pack, not two."""
        article = "FLOAT-ART"
        cells = [("Spare parts", "D3", article), ("Spare parts", "F3", "шт.")]
        for row, qty in zip(range(3, 7), (0.2, 0.2, 0.2, 9.4), strict=True):
            cells += [("1", f"D{row}", article), ("1", f"G{row}", qty)]
        vba, python, data = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        self.assertEqual(self._zip_item_qty(python, article), 1)
        self.assertEqual(self._zip_item_qty(vba, article), 1)

    def test_spare_parts_rollup_does_not_trim_candidates(self):
        """A trailing-space candidate article must not match the trimmed criteria.

        Excel SUMIF compares verbatim: 'TRIM-ART ' (25) does not match 'TRIM-ART',
        so only the exact 'TRIM-ART' row (10) is summed and the pack count is 1.
        """
        article = "TRIM-ART"
        cells = [
            ("1", "D3", article + " "),
            ("1", "G3", 25),
            ("1", "D4", article),
            ("1", "G4", 10),
            ("Spare parts", "D3", article),
            ("Spare parts", "F3", "шт."),
        ]
        vba, python, data = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        self.assertEqual(self._zip_item_qty(python, article), 1)
        self.assertEqual(self._zip_item_qty(vba, article), 1)

    # ------------------------------------------------------------------ #12
    def test_proposal_number_normalisation_matches(self):
        app = ExcelApplication.open(WORKBOOK)
        for value in ("104/1", "№ 104/1", "№104/1", "№", "", "  12/3  ", "#REF!"):
            # НомерПредложения normalises via ЧистыйТекст itself, so calling it
            # directly on a raw value (including an Excel error) matches Python.
            vba = app.run("НомерПредложения", value)
            self.assertEqual(vba, format_number(value), repr(value))

    def test_clean_text_matches_across_value_kinds(self):
        app = ExcelApplication.open(WORKBOOK)
        values = (
            True,
            False,
            "#REF!",
            "#N/A",
            "#VALUE!",
            "#A-100",
            "#1 Модуль",
            "a\tb",
            "a\nb",
            "a\r\nb",
            " \u00a0 ",
            "A\u00a0B",
            "\u00a0Итого",
            12.5,
            42,
            0.5,
            "  текст  ",
        )
        for value in values:
            self.assertEqual(app.run("ЧистыйТекст", value), clean_text(value), repr(value))

    def test_tiny_positive_quantity_is_skipped_in_both_engines(self):
        # 0 < qty < 5e-7 displays as "0"; neither engine emits a zero line.
        cells = [
            ("1", "C4", "Tiny"),
            ("1", "D4", "TINY-1"),
            ("1", "G4", 0.0000001),
            ("1", "C5", "Normal"),
            ("1", "D5", "OK-1"),
            ("1", "G5", 2),
        ]
        vba, python, _ = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(vba, python)
        self.assertNotIn("TINY-1", [r[2] for r in python])
        self.assertIn("OK-1", [r[2] for r in python])

    def test_broken_description_with_empty_article_is_skipped(self):
        # G > 0 but C is a broken #REF! lookup (or "0") and D is empty: the row is
        # skipped and never opens an empty section heading.
        cells = [
            ("1", "C4", "#REF!"),
            ("1", "D4", ""),
            ("1", "G4", 3),
            ("1", "C5", "0"),
            ("1", "D5", ""),
            ("1", "G5", 4),
            ("1", "C6", "Real"),
            ("1", "D6", "R-1"),
            ("1", "G6", 1),
        ]
        vba, python, _ = run_both_engines(cells_map(cells), last_row=1000)
        self.assertEqual(vba, python)
        self.assertEqual([r[1] for r in python if r[5] == "I"], ["Real"])
        # Exactly one section heading (for the real item), no empty heading.
        self.assertEqual([r[1] for r in python if r[5] == "H"], ["Оборудование ПТК (шкаф 1)"])

    def test_sheet_aliases_and_insat_caption_in_both_engines(self):
        """Alias sheet names (ПО, Шкаф 1, ЗИП) and the ИнСАТ caption resolve alike."""
        renames = {"SW(w.o.VAT)": "ПО", "1": "Шкаф 1", "Spare parts": "ЗИП"}
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            wb = openpyxl.load_workbook(book, keep_vba=True)
            for old, new in renames.items():
                wb[old].title = new
            # Keep cross-sheet formulas valid after the rename so Calculate runs.
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f" and isinstance(cell.value, str):
                            formula = cell.value
                            for old, new in renames.items():
                                formula = formula.replace(f"'{old}'!", f"'{new}'!")
                            cell.value = formula
            wb["ПО"]["C14"], wb["ПО"]["D14"], wb["ПО"]["G14"] = "Лицензия ПО", "LIC-1", 2
            wb["Шкаф 1"]["B18"] = "Спецификация оборудования ИнСАТ"
            wb["Шкаф 1"]["C20"], wb["Шкаф 1"]["D20"], wb["Шкаф 1"]["G20"] = "Коммутатор", "SW-1", 3
            spare = wb["ЗИП"]
            for r in range(3, 55):
                if spare[f"G{r}"].data_type == "f":
                    spare[f"G{r}"] = None
            spare["C3"], spare["D3"], spare["F3"], spare["G3"] = "Реле ЗИП", "ZIP-1", "шт.", 1
            wb.save(book)
            wb.close()

            vba, python, _ = run_both_engines(book=book, last_row=30)

        self.assertEqual(vba, python)
        self.assertEqual(
            [r[1] for r in python if r[5] == "H"],
            [
                "Программное обеспечение",
                "Телекоммуникационное оборудование для АСУ ТП (шкаф 1)",
                "ЗИП",
            ],
        )


class PriceBookRangeTests(unittest.TestCase):
    """The article lookup must track the price book's real extent.

    Regression: `_PRICEBOOK_NAME_RE` hard-coded `$C$5:$C$77`. When the price
    book grew to $79 (two 160k licences), every lookup stopped matching the
    pattern, resolved to UNRESOLVED, and a clean `--demo` build aborted with
    "Формулы не вычислены" on three cells that were actually fine.
    """

    def test_shipped_lookup_range_matches_the_price_book(self):
        from generate_tkp import _pricebook_last_row

        wb = load_workbook_quiet(WORKBOOK)
        book = wb["PriceBook_PLC"]
        expected = _pricebook_last_row(book)
        wb.close()
        self.assertGreaterEqual(expected, 5)
        # Every spec sheet's INDEX/MATCH must point at exactly that row on both
        # sides of the lookup, otherwise the generator refuses to evaluate it.
        wb = load_workbook_quiet(WORKBOOK)
        for name in ("1", "17", "Spare parts", "SW(w.o.VAT)"):
            formula = wb[name]["C3"].value
            self.assertIn(f"$C$5:$C${expected}", formula, name)
            self.assertIn(f"$B$5:$B${expected}", formula, name)
        wb.close()

    def test_a_resized_price_book_row_is_still_resolved(self):
        from generate_tkp import _pricebook_last_row

        wb = load_workbook_quiet(WORKBOOK)
        book = wb["PriceBook_PLC"]
        last = _pricebook_last_row(book)
        new_article, new_name = "TEST.160k", "Тестовая лицензия 160 000 тегов"
        book.cell(last + 1, 2, new_article)
        book.cell(last + 1, 3, new_name)
        for name in ("1", "Spare parts"):
            sheet = wb[name]
            for row in range(3, 8):
                if sheet.cell(row, 3).value:
                    sheet.cell(row, 3).value = (
                        f"=IFERROR(INDEX(PriceBook_PLC!$C$5:$C${last + 1},"
                        f'MATCH(D{row},PriceBook_PLC!$B$5:$B${last + 1},0)),"")'
                    )
        sheet = wb["1"]
        sheet["D3"], sheet["G3"] = new_article, 1
        data = read_tkp_data(wb)
        wb.close()
        self.assertEqual(data.issues, [])
        names = [item.description for section in data.sections for item in section.items]
        self.assertIn(new_name, names)

    def test_a_formula_for_a_different_row_is_not_evaluated(self):
        """A lookup that searches another row's article defers to the cache."""
        wb = load_workbook_quiet(WORKBOOK)
        sheet = wb["1"]
        # D3 is the article; the formula searches D4 instead, which is not the
        # shipped shape, so it must stay UNRESOLVED rather than guess.
        sheet["C3"].value = '=IFERROR(INDEX(PriceBook_PLC!$C$5:$C$79,MATCH(D4,PriceBook_PLC!$B$5:$B$79,0)),"")'
        sheet["D3"], sheet["G3"] = "АРКС400.P410", 1
        data = read_tkp_data(wb)
        wb.close()
        self.assertTrue(any("1!C3" in issue for issue in data.issues), data.issues)


class DemoBuildTests(unittest.TestCase):
    def test_demo_build_produces_the_complete_specification(self):
        """`--demo` on the shipped workbook must build, not abort on lookups."""
        wb = load_workbook_quiet(WORKBOOK)
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "demo.docx"
            data = generate_tkp(wb, output_path=out, use_demo_if_empty=True)
            wb.close()
            self.assertTrue(data.demo)
            self.assertEqual(data.issues, [])
            self.assertEqual(data.total_items, 16)
            self.assertTrue(out.exists())

            document = docx.Document(out)
            table = next(t for t in document.tables if len(t.columns) == 5)
            rows = [[cell.text.strip() for cell in row.cells] for row in table.rows[2:]]
            # The article fallback for a row whose name lookup is blank must not
            # drop the row: this exact line vanished from the demo document.
            self.assertIn(["1.", "АРКС400-ЦП-01", "АРКС400-ЦП-01", "шт.", "2"], rows)
