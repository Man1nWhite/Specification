"""Differential coverage for the VBA and Python specification engines."""

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import docx
from _helpers import load_workbook_quiet, normalise_preview_rows, run_both_engines
from lxml import etree
from pyopenvba.apps.excel import ExcelApplication

from generate_tkp import (
    WorkbookError,
    _block_from_caption,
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
X_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def renamed_workbook(path: Path, mapping: dict[str, str]) -> None:
    """Copy the generator, renaming sheets in xl/workbook.xml only."""
    with ZipFile(WORKBOOK) as src, ZipFile(path, "w") as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "xl/workbook.xml":
                root = etree.fromstring(data)
                for sheet in root.iter(f"{{{X_NS}}}sheet"):
                    name = sheet.get("name")
                    if name in mapping:
                        sheet.set("name", mapping[name])
                data = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
            dst.writestr(info, data)


class EngineTests(unittest.TestCase):
    def test_complete_demo(self):
        cells = [cell for cell in demo_cells() if cell[0] != "Наценки-Скидки"]
        vba, python, data = run_both_engines(cells)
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
        vba, python, _ = run_both_engines(cells)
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
        vba, python, _ = run_both_engines(cells)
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

    def test_spare_parts_integer_rollup_matches_vba(self):
        cells = [("Spare parts", "D3", "ART-1")]
        for sheet, row, qty in (("1", 4, 5), ("2", 5, 5), ("3", 6, 1)):
            cells.extend([(sheet, f"D{row}", "ART-1"), (sheet, f"G{row}", qty)])
        vba, python, data = run_both_engines(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        spare = next(section for section in data.sections if section.title == "ЗИП")
        self.assertEqual([item.qty for item in spare.items], [2])

    def test_spare_parts_float_boundary_matches_vba(self):
        cells = [("Spare parts", "D3", "ART-1")]
        for sheet, row, qty in (("1", 4, 0.2), ("2", 5, 0.2), ("3", 6, 0.2), ("4", 7, 9.4)):
            cells.extend([(sheet, f"D{row}", "ART-1"), (sheet, f"G{row}", qty)])
        vba, python, data = run_both_engines(cells)
        self.assertEqual(data.issues, [])
        self.assertEqual(vba, python)
        spare = next(section for section in data.sections if section.title == "ЗИП")
        self.assertEqual([item.qty for item in spare.items], [1])

    def test_spare_parts_trailing_space_does_not_match_in_either_engine(self):
        cells = [
            ("Spare parts", "D3", "ART-1"),
            ("1", "D4", "ART-1 "),
            ("1", "G4", 10),
        ]
        vba, python, data = run_both_engines(cells)
        self.assertEqual(vba, python)
        self.assertNotIn("ЗИП", [section.title for section in data.sections])

    def test_special_sumif_criteria_use_the_excel_cache(self):
        """Wildcards, operators and numeric criteria follow Excel, not Python.

        The VBA engine recalculates the SUMIF roll-up; the saved workbook then
        supplies the cached values the Python engine uses for the same
        criteria. Comparing the two previews proves the Python fallback does
        not reinterpret Excel's criteria.
        """
        with TemporaryDirectory() as tmp:
            app = ExcelApplication.open(WORKBOOK)
            for cell, value in (
                ("D3", "A*1"),
                ("D4", "A?1"),
                ("D5", ">5"),
                ("D6", "=10"),
                ("D7", "0441504"),
            ):
                app.sheet("Spare parts").set_value(cell, value)
            for sheet, cell, value in (
                ("1", "D4", "AB1"),
                ("1", "G4", 10),
                ("2", "D5", "A?1"),
                ("2", "G5", 10),
                ("3", "D6", 10),
                ("3", "G6", 10),
                ("4", "D7", 441504),
                ("4", "G7", 10),
                ("5", "D8", "abc"),
                ("5", "G8", 10),
                # A formula Python cannot evaluate: its saved value comes from
                # the recalculated workbook, so the roll-up still matches.
                ("6", "D9", "A*1"),
                ("6", "G9", "=2+3"),
            ):
                app.sheet(sheet).set_value(cell, value)
            app.run("ОбновитьСпецификациюТКП")
            preview = app.sheet("Спец_ТКП")
            vba = []
            for row in range(2, 30):
                values = tuple(preview.value(f"{letter}{row}") for letter in "ABCDEF")
                if values[0] is None:
                    break
                vba.append(values)
            saved = Path(tmp) / "recalculated.xlsm"
            app.save(str(saved))

            data = read_tkp_data(saved)
            python = build_preview_rows(data.sections)
            self.assertEqual(data.issues, [])
            self.assertEqual(normalise_preview_rows(vba), normalise_preview_rows(python))
            spare = next(section for section in data.sections if section.title == "ЗИП")
            self.assertEqual([item.article for item in spare.items], ["A*1", "A?1", ">5", "10", "441504"])

    def test_number_normalisation_matches_vba(self):
        app = ExcelApplication.open(WORKBOOK)
        for value in ("104/1", "№ 104/1", "№104/1", "№", "", "  12/3  ", "#REF!"):
            self.assertEqual(app.run("НомерПредложения", value), format_number(value), repr(value))

    def test_clean_text_matches_vba(self):
        app = ExcelApplication.open(WORKBOOK)
        for value in (True, False, "#REF!", "#A-100", "a\tb", "a\nb", " \u00a0 ", 12.5, 12):
            self.assertEqual(app.run("ЧистыйТекст", value), clean_text(value), repr(value))

    def test_sheet_aliases_and_insat_caption_in_both_engines(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "aliases.xlsm"
            renamed_workbook(
                book,
                {"SW(w.o.VAT)": "ПО", "Spare parts": "ЗИП", "1": "Шкаф 1"},
            )
            cells = [
                ("ПО", "C3", "ПО модуль"),
                ("ПО", "D3", "PO-1"),
                ("ПО", "F3", "шт."),
                ("ПО", "G3", 1),
                ("Шкаф 1", "B1", "Спецификация оборудования ИнСАТ"),
                ("Шкаф 1", "C14", "ИнСАТ модуль"),
                ("Шкаф 1", "D14", "INS-1"),
                ("Шкаф 1", "G14", 2),
                ("ЗИП", "C3", "ЗИП модуль"),
                ("ЗИП", "D3", "ZIP-1"),
                ("ЗИП", "G3", 1),
            ]
            vba, python, data = run_both_engines(cells, workbook=book)
            self.assertEqual(vba, python)
            titles = [section.title for section in data.sections]
            self.assertIn("Программное обеспечение", titles)
            self.assertIn("ЗИП", titles)
            self.assertIn("Телекоммуникационное оборудование для АСУ ТП (шкаф 1)", titles)
            self.assertEqual(_block_from_caption("Спецификация оборудования ИнСАТ"), 2)

    def test_positive_quantity_that_rounds_to_zero_is_skipped(self):
        cells = [
            ("1", "C4", "Tiny"),
            ("1", "D4", "T-1"),
            ("1", "G4", 0.0000001),
        ]
        vba, python, _ = run_both_engines(cells)
        self.assertEqual(vba, python)
        self.assertNotIn("Tiny", [row[1] for row in python])

    def test_row_without_description_or_article_creates_no_heading(self):
        cells = [
            ("1", "C4", "#REF!"),
            ("1", "D4", ""),
            ("1", "G4", 1),
            ("1", "C5", "0"),
            ("1", "D5", ""),
            ("1", "G5", 1),
        ]
        vba, python, _ = run_both_engines(cells)
        self.assertEqual(vba, python)
        self.assertFalse([row for row in python if row[5] == "H"])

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
            table = docx.Document(output).tables[2]
            row = next(r for r in table.rows if r.cells[2].text.strip() == "АРКС400-ДВ-32")
            self.assertEqual(row.cells[4].text.strip(), "2,5")
