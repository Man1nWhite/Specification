"""Regression tests for incomplete workbooks and damaged templates."""

import contextlib
import copy
import io
import shutil
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

import docx
import openpyxl
from lxml import etree

from generate_tkp import (
    UNRESOLVED,
    SpecItem,
    SpecSection,
    TemplateError,
    WorkbookError,
    _eval_cell,
    build_preview_rows,
    find_default_workbook,
    generate_tkp,
    main,
    read_tkp_data,
    update_preview_sheet,
)
from tests._helpers import load_workbook_quiet
from tools import sync_assets

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE = ROOT / "ТКП_шаблон.dotx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


class FailLoudlyTests(unittest.TestCase):
    def test_unresolved_quantity_even_when_no_items(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "1"
        ws["C4"], ws["D4"], ws["G4"] = "Module", "A", "=2+3"
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            with self.assertRaisesRegex(WorkbookError, "1!G4"):
                generate_tkp(wb, output_path=out, use_demo_if_empty=True)
            self.assertFalse(out.exists())
            with self.assertRaisesRegex(WorkbookError, "невычисленные формулы"):
                generate_tkp(wb, output_path=out, use_demo_if_empty=True, strict=False)
            self.assertFalse(out.exists())

    def test_unresolved_description_never_emits_formula(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "1"
        ws["C4"], ws["D4"], ws["G4"] = '=D4&" kit"', "ART-1", 1
        data = read_tkp_data(wb)
        self.assertEqual(data.sections[0].items[0].description, "ART-1")
        self.assertEqual(data.issues, ['1!C4: =D4&" kit"'])

    def test_arbitrary_sumif_is_not_spare_parts_formula(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["G3"] = '=SUMIF(A1:A2,"x",B1:B2)'
        self.assertIs(_eval_cell(ws, ws, wb, wb, 3, 7), UNRESOLVED)

    def test_ref_inside_other_formula_is_not_assumed_blank(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["C3"] = '=IFERROR(IF(1,12,#REF!),"")'
        self.assertIs(_eval_cell(ws, ws, wb, wb, 3, 3), UNRESOLVED)

    def test_preview_preserves_formula_like_text(self):
        wb = openpyxl.Workbook()
        item = SpecItem("=not a formula", "0441504", "шт.", 1)
        ws = update_preview_sheet(wb, [SpecSection("test", [item])])
        self.assertEqual(ws["B3"].value, "=not a formula")
        self.assertEqual(ws["B3"].data_type, "s")
        self.assertEqual(ws["C3"].value, "0441504")
        self.assertEqual(ws["C3"].number_format, "@")

    def test_atomic_save_preserves_previous_file_on_replace_failure(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            out.write_bytes(b"previous")
            with (
                patch("generate_tkp.os.replace", side_effect=PermissionError("locked")),
                self.assertRaises(PermissionError),
            ):
                # The demo-overwrite guard is a separate concern; this test is
                # about os.replace failing, so replacing the existing file is
                # explicitly allowed here.
                generate_tkp(WORKBOOK, output_path=out, use_demo_if_empty=True, allow_overwrite_demo=True)
            self.assertEqual(out.read_bytes(), b"previous")
            self.assertEqual(list(Path(tmp).iterdir()), [out])

    def test_cached_value_and_missing_cache(self):
        formulas = openpyxl.Workbook()
        values = openpyxl.Workbook()
        wf, wv = formulas.active, values.active
        wf["G3"] = "=2+3"
        self.assertIs(_eval_cell(wv, wf, values, formulas, 3, 7), UNRESOLVED)
        wv["G3"] = 5
        self.assertEqual(_eval_cell(wv, wf, values, formulas, 3, 7), 5)
        wv["G3"] = ""
        self.assertEqual(_eval_cell(wv, wf, values, formulas, 3, 7), "")

    def test_missing_bookmark_never_replaces_existing_output(self):
        with TemporaryDirectory() as tmp:
            template = Path(tmp) / "broken.dotx"
            with ZipFile(TEMPLATE) as src, ZipFile(template, "w") as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "word/document.xml":
                        root = etree.fromstring(data)
                        for el in root.iter(f"{W}bookmarkStart"):
                            if el.get(f"{W}name") == "Customer":
                                el.getparent().remove(el)
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    dst.writestr(info, data)
            out = Path(tmp) / "out.docx"
            out.write_bytes(b"previous")
            with self.assertRaisesRegex(TemplateError, "Customer"):
                generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            self.assertEqual(out.read_bytes(), b"previous")

    def test_assets_have_no_author_metadata(self):
        dc = "{http://purl.org/dc/elements/1.1/}"
        cp = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
        for asset in (TEMPLATE, WORKBOOK):
            with ZipFile(asset) as archive:
                core = etree.fromstring(archive.read("docProps/core.xml"))
                if asset == TEMPLATE:
                    app = etree.fromstring(archive.read("docProps/app.xml"))
                    ep = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"
                    self.assertEqual(app.findtext(f"{ep}Template"), TEMPLATE.name)
            for tag in (f"{dc}creator", f"{cp}lastModifiedBy"):
                element = core.find(tag)
                self.assertTrue(element is None or not (element.text or "").strip(), asset.name)

    def test_sync_refuses_data_inside_small_preview_dimension(self):
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "book.xlsm"
            shutil.copy(WORKBOOK, book)
            with patch.object(sync_assets, "WORKBOOK", book):
                part = sync_assets.preview_sheet_part()
                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
                data = root.find(f"{ns}sheetData")
                row = next(r for r in data if r.get("r") == "2")
                cell = etree.SubElement(row, f"{ns}c", r="A2", t="inlineStr")
                etree.SubElement(etree.SubElement(cell, f"{ns}is"), f"{ns}t").text = "private data"
                sync_assets.replace_zip_part(book, {part: sync_assets.write_xml(root)})
                before = book.read_bytes()
                with self.assertRaisesRegex(ValueError, "not empty"):
                    sync_assets.patch_preview_sheet()
                self.assertEqual(book.read_bytes(), before)

    def test_empty_cli_and_explicit_demo(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            err = io.StringIO()
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                code = main(["-e", str(WORKBOOK), "-o", str(out)])
            self.assertEqual(code, 2)
            self.assertFalse(out.exists())
            self.assertIn("Нет позиций", err.getvalue())
            err = io.StringIO()
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                code = main(["-e", str(WORKBOOK), "-o", str(out), "--demo"])
            self.assertEqual(code, 0)
            self.assertIn("демонстрационных данных", err.getvalue())
            with ZipFile(TEMPLATE) as src, ZipFile(out) as dst:

                def headers(z):
                    return sorted(n for n in z.namelist() if n.startswith("word/header") and n.endswith(".xml"))

                self.assertEqual(headers(src), headers(dst))

    def test_demo_does_not_mutate_workbook(self):
        wb = load_workbook_quiet(WORKBOOK)
        before = wb["1"]["G4"].value
        with TemporaryDirectory() as tmp:
            data = generate_tkp(wb, output_path=Path(tmp) / "out.docx", use_demo_if_empty=True)
        self.assertTrue(data.demo)
        self.assertEqual(wb["1"]["G4"].value, before)

    def test_default_book_and_empty_section_numbering(self):
        with TemporaryDirectory() as tmp:
            base = Path(tmp)
            (base / "Gen_TKP.xlsx").touch()
            (base / "Gen_TKP.xlsm").touch()
            self.assertEqual(find_default_workbook(base), base / "Gen_TKP.xlsm")
        rows = build_preview_rows([SpecSection("empty"), SpecSection("full", [SpecItem("x", "a", "шт.", 1)])])
        self.assertEqual(rows[0][0], "1.")

    # ------------------------------------------------------------------ #10
    @staticmethod
    def _rollup_book(criteria):
        wb = openpyxl.Workbook()
        cab = wb.active
        cab.title = "1"
        cab["D3"], cab["G3"] = "AB1", 3
        sp = wb.create_sheet("Spare parts")
        sp["D3"] = criteria
        sp["G3"] = "=ROUNDUP((SUMIF('1'!$D$3:$D$100,D3,'1'!$G$3:$G$100))/10,0)"
        return wb, sp

    def test_wildcard_and_operator_criteria_are_unresolved_without_cache(self):
        for criteria in ("A*1", "A?1", "=10", ">5", "~A"):
            wb, sp = self._rollup_book(criteria)
            self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED, criteria)

    def test_numeric_looking_criteria_is_unresolved_without_cache(self):
        # Excel coerces numeric-text criteria to numbers; the Python evaluator
        # must not silently substitute literal matching, so it falls back.
        wb, sp = self._rollup_book("0441504")
        wb["1"]["D3"] = 441504
        self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED)

    def test_special_criteria_use_the_cached_value_when_present(self):
        formulas, values = openpyxl.Workbook(), openpyxl.Workbook()
        cf, cv = formulas.active, values.active
        cf.title = cv.title = "Spare parts"
        sf = formulas.create_sheet("1")
        values.create_sheet("1")
        sf["D3"], sf["G3"] = "AB1", 3
        cf["D3"] = "A*1"
        cf["G3"] = "=ROUNDUP((SUMIF('1'!$D$3:$D$100,D3,'1'!$G$3:$G$100))/10,0)"
        cv["G3"] = 7  # the value Excel cached before the file was saved
        self.assertEqual(_eval_cell(cv, cf, values, formulas, 3, 7), 7)

    def test_unresolved_target_cell_in_referenced_sheet_is_unresolved(self):
        wb, sp = self._rollup_book("AB1")
        wb["1"]["G3"] = "=2+3"  # a quantity formula with no saved cache
        self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED)

    def test_scientific_notation_criteria_is_unresolved_without_cache(self):
        # "1e3" is numeric to SUMIF (1000), so it must defer, not literal-match.
        wb, sp = self._rollup_book("1e3")
        self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED)

    def test_boolean_candidate_is_unresolved_without_cache(self):
        wb, sp = self._rollup_book("AB1")
        wb["1"]["D3"] = True  # a boolean in the criteria range compares differently
        self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED)

    def test_non_finite_quantity_is_unresolved_without_cache(self):
        for bad in (float("inf"), float("-inf"), float("nan")):
            wb, sp = self._rollup_book("AB1")
            wb["1"]["G3"] = bad
            self.assertIs(_eval_cell(sp, sp, wb, wb, 3, 7), UNRESOLVED, bad)

    def test_rollup_uses_excel_15_digit_precision(self):
        # A binary-float artefact just over 10 packs as 1, not 2: Excel keeps 15
        # significant digits, so 10.000000000000002 is really 10.
        wb, sp = self._rollup_book("AB1")
        wb["1"]["G3"] = 10.000000000000002
        self.assertEqual(_eval_cell(sp, sp, wb, wb, 3, 7), 1)

    def test_rollup_rounds_negative_totals_away_from_zero(self):
        wb, sp = self._rollup_book("AB1")
        wb["1"]["G3"] = -11
        self.assertEqual(_eval_cell(sp, sp, wb, wb, 3, 7), -2)

    # ------------------------------------------------------------------ #7
    @staticmethod
    def _template_without_bookmark(tmp, name, part="word/document.xml"):
        template = Path(tmp) / "broken.dotx"
        with ZipFile(TEMPLATE) as src, ZipFile(template, "w") as dst:
            for info in src.infolist():
                data = src.read(info.filename)
                if info.filename == part:
                    root = etree.fromstring(data)
                    for el in list(root.iter(f"{W}bookmarkStart")):
                        if el.get(f"{W}name") == name:
                            el.getparent().remove(el)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                dst.writestr(info, data)
        return template

    def test_spec_table_sharing_paragraph_keeps_other_bookmarks_paired(self):
        with TemporaryDirectory() as tmp:
            template = Path(tmp) / "shared.dotx"
            with ZipFile(TEMPLATE) as src, ZipFile(template, "w") as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "word/document.xml":
                        root = etree.fromstring(data)
                        spec_start = next(
                            el for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "Spec_Table"
                        )
                        paragraph = spec_start.getparent()
                        ids = [
                            int(el.get(f"{W}id"))
                            for el in root.iter(f"{W}bookmarkStart")
                            if el.get(f"{W}id", "").isdigit()
                        ]
                        keep_id = str(max(ids) + 1)
                        start = etree.SubElement(paragraph, f"{W}bookmarkStart")
                        start.set(f"{W}id", keep_id)
                        start.set(f"{W}name", "_KeepMe")
                        end = etree.SubElement(paragraph, f"{W}bookmarkEnd")
                        end.set(f"{W}id", keep_id)
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    dst.writestr(info, data)
            out = Path(tmp) / "out.docx"
            generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            with ZipFile(out) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
        starts = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkStart")]
        ends = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkEnd")]
        self.assertEqual(len(starts), len(set(starts)))
        self.assertEqual(len(ends), len(set(ends)))
        self.assertEqual(set(starts), set(ends))
        names = [el.get(f"{W}name") for el in root.iter(f"{W}bookmarkStart")]
        self.assertIn("_KeepMe", names)
        self.assertIn("Spec_Table", names)

    @staticmethod
    def _rewrite_template_document(tmp, name, transform):
        """Copy the shipped template, applying `transform` to word/document.xml."""
        template = Path(tmp) / name
        with ZipFile(TEMPLATE) as src, ZipFile(template, "w") as dst:
            for info in src.infolist():
                data = src.read(info.filename)
                if info.filename == "word/document.xml":
                    root = etree.fromstring(data)
                    transform(root)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                dst.writestr(info, data)
        return template

    def test_spec_table_nested_bookmark_is_relocated_and_paired(self):
        # An unrelated bookmark nested inside a hyperlink (a grandchild of the
        # anchor paragraph) must still be rescued, not left unpaired.
        def add_nested(root):
            spec_start = next(el for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "Spec_Table")
            paragraph = spec_start.getparent()
            ids = [int(el.get(f"{W}id")) for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}id", "").isdigit()]
            keep_id = str(max(ids) + 1)
            hyperlink = etree.SubElement(paragraph, f"{W}hyperlink")
            start = etree.SubElement(hyperlink, f"{W}bookmarkStart")
            start.set(f"{W}id", keep_id)
            start.set(f"{W}name", "_Nested")
            end = etree.SubElement(hyperlink, f"{W}bookmarkEnd")
            end.set(f"{W}id", keep_id)

        with TemporaryDirectory() as tmp:
            template = self._rewrite_template_document(tmp, "nested.dotx", add_nested)
            out = Path(tmp) / "out.docx"
            generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            with ZipFile(out) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
        starts = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkStart")]
        ends = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkEnd")]
        self.assertEqual(len(starts), len(set(starts)))
        self.assertEqual(set(starts), set(ends))
        names = [el.get(f"{W}name") for el in root.iter(f"{W}bookmarkStart")]
        self.assertIn("_Nested", names)
        self.assertIn("Spec_Table", names)

    def test_spec_table_shared_id_gets_a_fresh_unique_id(self):
        # Spec_Table's id is shared with another mark (_Toc/_Hlk style): the
        # recreated bookmark must take a fresh unique id, leaving the other paired.
        def add_shared(root):
            spec_start = next(el for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "Spec_Table")
            shared_id = spec_start.get(f"{W}id")
            first_p = root.find(f"{W}body").find(f"{W}p")
            start = etree.SubElement(first_p, f"{W}bookmarkStart")
            start.set(f"{W}id", shared_id)
            start.set(f"{W}name", "_Shared")
            end = etree.SubElement(first_p, f"{W}bookmarkEnd")
            end.set(f"{W}id", shared_id)

        with TemporaryDirectory() as tmp:
            template = self._rewrite_template_document(tmp, "shared_id.dotx", add_shared)
            out = Path(tmp) / "out.docx"
            generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            with ZipFile(out) as archive:
                root = etree.fromstring(archive.read("word/document.xml"))
        starts = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkStart")]
        ends = [el.get(f"{W}id") for el in root.iter(f"{W}bookmarkEnd")]
        self.assertEqual(len(starts), len(set(starts)))
        self.assertEqual(len(ends), len(set(ends)))
        self.assertEqual(set(starts), set(ends))
        spec_id = next(el.get(f"{W}id") for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "Spec_Table")
        shared_id = next(el.get(f"{W}id") for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "_Shared")
        self.assertNotEqual(spec_id, shared_id)

    def test_unpaired_bookmark_fails_loudly(self):
        # A dangling bookmarkStart elsewhere in the document must abort the build
        # (Word would offer to repair), leaving any existing output untouched.
        def add_dangling(root):
            first_p = root.find(f"{W}body").find(f"{W}p")
            ids = [int(el.get(f"{W}id")) for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}id", "").isdigit()]
            dangling = etree.SubElement(first_p, f"{W}bookmarkStart")
            dangling.set(f"{W}id", str(max(ids) + 1))
            dangling.set(f"{W}name", "_Dangling")

        with TemporaryDirectory() as tmp:
            template = self._rewrite_template_document(tmp, "dangling.dotx", add_dangling)
            out = Path(tmp) / "out.docx"
            out.write_bytes(b"previous")
            with self.assertRaisesRegex(TemplateError, "не закрыты"):
                generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            self.assertEqual(out.read_bytes(), b"previous")

    def test_missing_spec_table_never_replaces_existing_output(self):
        with TemporaryDirectory() as tmp:
            template = self._template_without_bookmark(tmp, "Spec_Table")
            out = Path(tmp) / "out.docx"
            out.write_bytes(b"previous")
            with self.assertRaisesRegex(TemplateError, "Spec_Table"):
                generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            self.assertEqual(out.read_bytes(), b"previous")

    def test_missing_header_num_never_replaces_existing_output(self):
        with TemporaryDirectory() as tmp:
            template = self._template_without_bookmark(tmp, "HeaderNum", part="word/header1.xml")
            out = Path(tmp) / "out.docx"
            out.write_bytes(b"previous")
            with self.assertRaisesRegex(TemplateError, "HeaderNum"):
                generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            self.assertEqual(out.read_bytes(), b"previous")

    # ------------------------------------------------------------------ #12
    def test_cli_allow_unresolved_warns_and_builds(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "book.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "1"
            ws["C4"], ws["D4"], ws["G4"] = "Module", "A-1", 2
            ws["C5"], ws["D5"], ws["G5"] = "Other", "A-2", "=2+3"  # unresolved, no cache
            wb.save(book)
            wb.close()
            out = Path(tmp) / "out.docx"
            err = io.StringIO()
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                code = main(["-e", str(book), "-o", str(out), "--allow-unresolved"])
            self.assertEqual(code, 0)
            self.assertIn("1!G5", err.getvalue())
            self.assertTrue(out.exists())
            doc = docx.Document(out)
            table = next(
                t for t in doc.tables if "Наименование и техническая характеристика" in t.rows[0].cells[1].text
            )
            self.assertIn("A-1", [c.text.strip() for c in table.rows[3].cells])

    def test_output_cannot_clobber_an_input(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "book.xlsx"
            shutil.copy(WORKBOOK, book)
            with self.assertRaisesRegex(WorkbookError, "совпадает с входным"):
                generate_tkp(book, output_path=book, use_demo_if_empty=True)

    def test_corrupt_workbook_exits_cleanly(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "corrupt.xlsx"
            book.write_bytes(b"this is not a zip")
            out = Path(tmp) / "out.docx"
            err = io.StringIO()
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                code = main(["-e", str(book), "-o", str(out)])
            # A corrupt input is reported as EXIT_CORRUPT (3), distinct from the
            # EXIT_INPUT (2) an empty or misconfigured book produces, so a caller
            # can tell "fill in the sheet" from "this file is damaged".
            self.assertEqual(code, 3)
            self.assertIn("Ошибка", err.getvalue())
            self.assertFalse(out.exists())


class DemoOverwriteTests(unittest.TestCase):
    def test_demo_refuses_to_replace_an_existing_proposal(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "proposal.docx"
            out.write_bytes(b"PREVIOUS GOOD PROPOSAL")
            wb = openpyxl.Workbook()
            wb.active.title = "1"
            with self.assertRaisesRegex(WorkbookError, "уже существует"):
                generate_tkp(wb, output_path=out, use_demo_if_empty=True)
            self.assertEqual(out.read_bytes(), b"PREVIOUS GOOD PROPOSAL")

    def test_force_replaces_it(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "proposal.docx"
            out.write_bytes(b"PREVIOUS")
            wb = openpyxl.Workbook()
            wb.active.title = "1"
            generate_tkp(wb, output_path=out, use_demo_if_empty=True, allow_overwrite_demo=True)
            self.assertNotEqual(out.read_bytes()[:4], b"PREV")


class DuplicateBookmarkTests(unittest.TestCase):
    def test_duplicate_bookmark_name_is_refused(self):
        """Two «Num» marks used to fill the first and leave a shadow duplicate."""
        with TemporaryDirectory() as tmp:
            template = Path(tmp) / "dup.dotx"
            with ZipFile(TEMPLATE) as src, ZipFile(template, "w") as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "word/document.xml":
                        root = etree.fromstring(data)
                        start = next(el for el in root.iter(f"{W}bookmarkStart") if el.get(f"{W}name") == "Num")
                        bm_id = start.get(f"{W}id")
                        clone_start = copy.deepcopy(start)
                        clone_start.set(f"{W}id", "9999")
                        clone_end = etree.Element(f"{W}bookmarkEnd")
                        clone_end.set(f"{W}id", "9999")
                        start.getparent().append(clone_start)
                        start.getparent().append(clone_end)
                        self.assertEqual(bm_id, start.get(f"{W}id"))
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    dst.writestr(info, data)
            out = Path(tmp) / "out.docx"
            with self.assertRaisesRegex(TemplateError, "повторяющиеся имена: Num"):
                generate_tkp(WORKBOOK, template, out, use_demo_if_empty=True)
            self.assertFalse(out.exists())
