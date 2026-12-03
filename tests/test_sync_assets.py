"""Regression tests for template migration, preview normalisation and OOXML helpers."""

from __future__ import annotations

import shutil
import unittest
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

from tools import sync_assets

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "ТКП_шаблон.dotx"
WORKBOOK = ROOT / "Gen_TKP.xlsm"
W = sync_assets.W
NS = sync_assets.NS


def template_document():
    with ZipFile(TEMPLATE) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def template_body():
    body = template_document().find(f".//{W}body")
    assert body is not None
    return body


def paragraph(text: str):
    node = etree.Element(W + "p")
    run = etree.SubElement(node, W + "r")
    etree.SubElement(run, W + "t").text = text
    return node


def write_document(path: Path, document) -> None:
    sync_assets.replace_zip_part(
        path,
        {"word/document.xml": etree.tostring(document, encoding="UTF-8", xml_declaration=True, standalone=True)},
    )


def texts(body):
    return [sync_assets.word_text(p).strip() for p in body.iter(W + "p")]


class GanttMigrationTests(unittest.TestCase):
    def test_legacy_heading_caption_and_chart_are_replaced_by_one_chart(self):
        body = template_body()
        plan = sync_assets.find_table(body, sync_assets.GANTT_ANCHOR)
        position = body.index(plan) + 1
        body.insert(position, paragraph(sync_assets.LEGACY_GANTT_HEADING))
        body.insert(position + 1, paragraph(sync_assets.LEGACY_GANTT_CAPTION))
        body.insert(position + 2, sync_assets.gantt_table())
        # A second stale chart is exactly the situation that used to survive:
        # the heading/caption stopped the cleanup loop before it.
        body.insert(position + 3, sync_assets.gantt_table())

        sync_assets.add_gantt(body)

        charts = [t for t in body.findall(W + "tbl") if sync_assets.is_gantt_table(t)]
        self.assertEqual(len(charts), 1)
        self.assertNotIn(sync_assets.LEGACY_GANTT_HEADING, texts(body))
        self.assertNotIn(sync_assets.LEGACY_GANTT_CAPTION, texts(body))
        chart = charts[0]
        before = chart.getprevious()
        after = chart.getnext()
        self.assertIsNotNone(before.find(f"{W}pPr/{W}sectPr"))
        self.assertIsNotNone(after.find(f"{W}pPr/{W}sectPr"))
        self.assertFalse(sync_assets.is_landscape(before.find(f"{W}pPr/{W}sectPr")))
        self.assertTrue(sync_assets.is_landscape(after.find(f"{W}pPr/{W}sectPr")))


class MountingScopeTests(unittest.TestCase):
    def test_first_work_is_inserted_before_the_anchor_once(self):
        body = template_body()
        table = sync_assets.find_table(body, sync_assets.MOUNTING_ANCHOR)
        for row in list(table.findall(W + "tr")):
            if sync_assets.row_label(row) == sync_assets.MOUNTING_FIRST_WORK:
                table.remove(row)

        sync_assets.add_mounting_scope(body)
        sync_assets.add_mounting_scope(body)

        labels = [sync_assets.row_label(row) for row in table.findall(W + "tr")]
        self.assertEqual(labels.count(sync_assets.MOUNTING_FIRST_WORK), 1)
        self.assertEqual(
            labels[labels.index(sync_assets.MOUNTING_ANCHOR) - 1],
            sync_assets.MOUNTING_FIRST_WORK,
        )


class ParameterNoteTests(unittest.TestCase):
    def test_changed_constants_rewrite_notes_and_remove_duplicates(self):
        body = template_body()
        mounting_note = sync_assets.find_paragraph(body, sync_assets.MOUNTING_NOTE_ANCHOR)
        travel = sync_assets._sync_note_after(
            mounting_note, sync_assets.TRAVEL_NOTE_PREFIX, sync_assets.TRAVEL_NOTE_MOUNTING
        )
        params = next(
            p
            for p in body.findall(W + "p")
            if sync_assets.word_text(p).strip().startswith(sync_assets.PARAMS_LEGEND_ANCHOR)
        )
        pnr_table = sync_assets.find_table(body, sync_assets.PNR_TABLE_ANCHOR)
        pnr = next(
            p
            for p in sync_assets._following_block_paragraphs(pnr_table)
            if sync_assets.word_text(p).strip().startswith(sync_assets.TRAVEL_NOTE_PREFIX)
        )

        sync_assets.set_paragraph_text(travel, "Командировочные расходы: старый монтаж")
        sync_assets.set_paragraph_text(params, "Параметры шаблона: старый текст")
        sync_assets.set_paragraph_text(pnr, "Командировочные расходы: старый ПНР")
        duplicate = deepcopy(travel)
        sync_assets.set_paragraph_text(duplicate, "Командировочные расходы: дубликат")
        travel.addnext(duplicate)

        sync_assets.add_parameter_notes(body)

        all_text = texts(body)
        self.assertEqual(all_text.count(sync_assets.TRAVEL_NOTE_MOUNTING), 1)
        self.assertEqual(all_text.count(sync_assets.TRAVEL_NOTE_PNR), 1)
        self.assertEqual(all_text.count(sync_assets.PARAMS_LEGEND), 1)
        self.assertNotIn("Командировочные расходы: старый монтаж", all_text)
        self.assertNotIn("Командировочные расходы: старый ПНР", all_text)
        self.assertNotIn("Командировочные расходы: дубликат", all_text)
        self.assertNotIn("Параметры шаблона: старый текст", all_text)
        for text in (sync_assets.TRAVEL_NOTE_MOUNTING, sync_assets.TRAVEL_NOTE_PNR):
            node = next(p for p in body.findall(W + "p") if sync_assets.word_text(p).strip() == text)
            highlights = [h.get(W + "val") for h in node.iter(W + "highlight")]
            self.assertIn("yellow", highlights)


class PreviewSheetTests(unittest.TestCase):
    def test_cleared_preview_with_enlarged_dimension_is_normalised(self):
        X = sync_assets.X
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / WORKBOOK.name
            shutil.copy(WORKBOOK, book)
            with patch.object(sync_assets, "WORKBOOK", book):
                part = sync_assets.preview_sheet_part()
                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
                data = root.find(X + "sheetData")
                dimension = root.find(X + "dimension")
                dimension.set("ref", "A1:G20")
                # Excel keeps the rows and their (now empty) cells after
                # clearing A2:F20, and the hints stay in G1:G3.
                for row_number in range(2, 21):
                    row = sync_assets._ensure_sheet_row(data, row_number, "1:7")
                    for column in "ABCDEFG":
                        cell = etree.SubElement(row, X + "c", r=f"{column}{row_number}")
                        etree.SubElement(cell, X + "v")
                sync_assets.replace_zip_part(book, {part: sync_assets.write_xml(root)})

                sync_assets.patch_preview_sheet()

                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
                data = root.find(X + "sheetData")
                self.assertEqual(root.find(X + "dimension").get("ref"), "A1:G3")
                for row in data.findall(X + "row"):
                    self.assertLess(int(row.get("r")), 4)
                    if int(row.get("r", "0")) < 2:
                        continue
                    for cell in row.findall(X + "c"):
                        address = cell.get("r", "")
                        self.assertFalse(
                            sync_assets.PREVIEW_CELL_RE.fullmatch(address) and sync_assets._cell_has_content(cell),
                            address,
                        )
                hints = ["".join(cell.itertext()) for cell in data.findall(f".//{X}c[@r='G1']/{X}is")]
                self.assertIn(sync_assets.PREVIEW_HINTS[0], hints[0])
                columns = root.find(X + "cols")
                hidden = [
                    col.get("hidden")
                    for col in columns.findall(X + "col")
                    if col.get("min") == "6" and col.get("max") == "6"
                ]
                self.assertEqual(hidden, ["1"])


class SplitParametersTests(unittest.TestCase):
    def test_valid_and_invalid_brackets(self):
        self.assertEqual(
            sync_assets.split_parameters("prefix [a] suffix"),
            [("prefix ", False), ("[a]", True), (" suffix", False)],
        )
        for broken in ("[a [b]]", "[a", "a]"):
            with self.assertRaises(ValueError, msg=broken):
                sync_assets.split_parameters(broken)


class RewordOpeningTests(unittest.TestCase):
    def test_opening_split_across_runs_is_replaced(self):
        old = "Поставка оборудования и выполнение работ по созданию АСУ ТП осуществляется"
        new = "Поставка оборудования для создания АСУ ТП осуществляется"
        body = etree.Element(W + "body")
        p = etree.SubElement(body, W + "p")
        first = etree.SubElement(p, W + "r")
        etree.SubElement(first, W + "t").text = old[:30]
        second = etree.SubElement(p, W + "r")
        props = etree.SubElement(second, W + "rPr")
        etree.SubElement(props, W + "b")
        etree.SubElement(second, W + "t").text = old[30:] + " на объекте"
        sync_assets.reword_opening(body, old, new)
        self.assertEqual(sync_assets.word_text(p), new + " на объекте")
        self.assertIsNotNone(second.find(f"{W}rPr/{W}b"))


class FontPolicyTests(unittest.TestCase):
    def test_based_on_link_and_numbering_are_covered(self):
        styles = etree.fromstring(
            f"""<w:styles xmlns:w="{sync_assets.W_NS}">
            <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:styleId="Used"><w:basedOn w:val="Parent"/><w:link w:val="Linked"/></w:style>
            <w:style w:styleId="Parent"><w:rPr><w:sz w:val="22"/></w:rPr></w:style>
            <w:style w:styleId="Linked"><w:rPr><w:szCs w:val="22"/></w:rPr></w:style>
            <w:style w:styleId="Unused"><w:rPr><w:sz w:val="20"/></w:rPr></w:style>
            </w:styles>""".encode()
        )
        numbering = etree.fromstring(
            f"""<w:numbering xmlns:w="{sync_assets.W_NS}">
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            <w:abstractNum w:abstractNumId="0">
              <w:lvl w:ilvl="0"><w:rPr><w:sz w:val="22"/></w:rPr></w:lvl>
            </w:abstractNum>
            </w:numbering>""".encode()
        )
        document = etree.fromstring(
            f"""<w:document xmlns:w="{sync_assets.W_NS}"><w:body>
            <w:p><w:pPr><w:pStyle w:val="Used"/><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:p>
            </w:body></w:document>""".encode()
        )
        sync_assets.apply_font_policy(document, styles, numbering)
        for style_id in ("Used", "Parent", "Linked"):
            style = styles.xpath(f".//w:style[@w:styleId='{style_id}']", namespaces=NS)[0]
            self.assertEqual(
                {size.get(W + "val") for tag in ("sz", "szCs") for size in style.iter(W + tag)} & {"20", "22"},
                set(),
                style_id,
            )
        self.assertEqual(
            {size.get(W + "val") for size in numbering.iter(W + "sz")} & {"20", "22"},
            set(),
        )
        self.assertEqual(
            styles.find(f".//{W}docDefaults").find(f".//{W}sz").get(W + "val"),
            "24",
        )


class LegacyTemplateMigrationTests(unittest.TestCase):
    def test_patch_template_migrates_legacy_blocks_without_duplicates(self):
        with TemporaryDirectory() as tmp:
            copy = Path(tmp) / TEMPLATE.name
            shutil.copy(TEMPLATE, copy)
            document = template_document()
            body = document.find(f".//{W}body")
            assert body is not None

            # Legacy page-two headings are renamed in place.
            basis = sync_assets.find_paragraph(body, sync_assets.BASIS_HEADING)
            sync_assets.set_paragraph_text(basis, sync_assets.LEGACY_NOTE_HEADING)
            exclusions = sync_assets.find_paragraph(body, sync_assets.EXCLUSIONS_HEADING)
            sync_assets.set_paragraph_text(exclusions, sync_assets.LEGACY_EXCLUSIONS_HEADING)

            # A removed customer-duties block must disappear.
            duties = sync_assets.paragraph_text_of(basis, sync_assets.LEGACY_DUTIES_HEADING, bold=True)
            sync_assets.last_of_block(exclusions).addnext(duties)
            duties.addnext(sync_assets.bullet_paragraph("Освободить площадку"))

            # A removed site-readiness heading must disappear too.
            readiness = sync_assets.find_paragraph(body, sync_assets.SITE_READINESS_INTRO)
            readiness.addprevious(
                sync_assets.paragraph_text_of(readiness, sync_assets.LEGACY_SITE_READINESS_HEADING, bold=True)
            )

            # The old Gantt heading, caption and chart sit between the stage
            # table and the chart that is already in the template.
            plan = sync_assets.find_table(body, sync_assets.GANTT_ANCHOR)
            position = body.index(plan) + 1
            body.insert(position, paragraph(sync_assets.LEGACY_GANTT_HEADING))
            body.insert(position + 1, paragraph(sync_assets.LEGACY_GANTT_CAPTION))
            body.insert(position + 2, sync_assets.gantt_table())

            # An unnumbered legacy appendix-list row is removed.
            appendix = sync_assets.find_table(body, sync_assets.APPENDIX_LIST_ANCHOR)
            row = deepcopy(appendix.findall(W + "tr")[-1])
            sync_assets.set_cell_text(row.findall(W + "tc")[-1], sync_assets.LEGACY_INFORMATION_GROUP)
            appendix.append(row)

            # A stage paragraph carrying the old name is renamed.
            stage = next(p for p in body.iter(W + "p") if sync_assets.word_text(p).strip() == "Доставка оборудования")
            sync_assets.set_paragraph_text(stage, "Доставка")

            write_document(copy, document)
            with patch.object(sync_assets, "TEMPLATE_DOTX", copy):
                sync_assets.patch_template()
                with ZipFile(copy) as archive:
                    migrated = etree.fromstring(archive.read("word/document.xml"))
                # A second run must be a no-op on the migrated template.
                sync_assets.patch_template()
                with ZipFile(copy) as archive:
                    again = etree.fromstring(archive.read("word/document.xml"))

            body = migrated.find(f".//{W}body")
            assert body is not None
            all_text = texts(body)
            for legacy in (
                sync_assets.LEGACY_NOTE_HEADING,
                sync_assets.LEGACY_EXCLUSIONS_HEADING,
                sync_assets.LEGACY_DUTIES_HEADING,
                sync_assets.LEGACY_SITE_READINESS_HEADING,
                sync_assets.LEGACY_GANTT_HEADING,
                sync_assets.LEGACY_GANTT_CAPTION,
                sync_assets.LEGACY_INFORMATION_GROUP,
            ):
                self.assertNotIn(legacy, all_text)
            self.assertEqual(all_text.count(sync_assets.BASIS_HEADING), 1)
            self.assertEqual(all_text.count(sync_assets.EXCLUSIONS_HEADING), 1)
            self.assertEqual(all_text.count("Доставка"), 0)
            self.assertIn("Доставка оборудования", all_text)
            charts = [t for t in body.findall(W + "tbl") if sync_assets.is_gantt_table(t)]
            self.assertEqual(len(charts), 1)
            starts = [s.get(W + "id") for s in migrated.iter(W + "bookmarkStart")]
            ends = [e.get(W + "id") for e in migrated.iter(W + "bookmarkEnd")]
            self.assertEqual(len(starts), len(set(starts)))
            self.assertEqual(set(starts), set(ends))
            self.assertEqual(sync_assets.write_xml(migrated), sync_assets.write_xml(again))


class OoxmlHelperTests(unittest.TestCase):
    def test_page_orientation_from_scratch_defaults_to_a4(self):
        sect = etree.Element(W + "sectPr")
        sync_assets.set_page_orientation(sect, landscape=True)
        page = sect.find(W + "pgSz")
        self.assertEqual(page.get(W + "w"), "16838")
        self.assertEqual(page.get(W + "h"), "11906")
        self.assertEqual(page.get(W + "orient"), "landscape")

    def test_section_break_drops_title_page_and_page_number_restart(self):
        body = template_body()
        source = body.find(W + "sectPr")
        etree.SubElement(source, W + "titlePg")
        numbering = etree.SubElement(source, W + "pgNumType")
        numbering.set(W + "start", "1")
        paragraph = sync_assets.section_break_paragraph(body, landscape=True)
        clone = paragraph.find(f"{W}pPr/{W}sectPr")
        self.assertIsNone(clone.find(W + "titlePg"))
        self.assertIsNone(clone.find(W + "pgNumType"))

    def test_replace_zip_part_writes_new_members(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "asset.zip"
            with ZipFile(path, "w") as archive:
                archive.writestr("old.xml", b"old")
            sync_assets.replace_zip_part(path, {"new.xml": b"new"})
            with ZipFile(path) as archive:
                self.assertEqual(archive.read("old.xml"), b"old")
                self.assertEqual(archive.read("new.xml"), b"new")


class FullSyncIdempotencyTests(unittest.TestCase):
    def test_shipped_assets_survive_two_sync_runs_byte_for_byte(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            template = folder / TEMPLATE.name
            workbook = folder / WORKBOOK.name
            shutil.copy(TEMPLATE, template)
            shutil.copy(WORKBOOK, workbook)
            with (
                patch.object(sync_assets, "TEMPLATE_DOTX", template),
                patch.object(sync_assets, "WORKBOOK", workbook),
            ):
                before = (sync_assets._archive_signature(template), sync_assets._archive_signature(workbook))
                sync_assets.patch_template()
                sync_assets._sync_workbook()
                first = (sync_assets._archive_signature(template), sync_assets._archive_signature(workbook))
                sync_assets.patch_template()
                sync_assets._sync_workbook()
                second = (sync_assets._archive_signature(template), sync_assets._archive_signature(workbook))
            self.assertEqual(before, first)
            self.assertEqual(first, second)


class CheckModeTests(unittest.TestCase):
    def test_check_is_clean_and_detects_template_drift(self):
        self.assertEqual(sync_assets.check_assets(), [])
        with TemporaryDirectory() as tmp:
            copy = Path(tmp) / TEMPLATE.name
            shutil.copy(TEMPLATE, copy)
            document = template_document()
            note = next(
                p
                for p in document.iter(W + "p")
                if sync_assets.word_text(p).strip() == sync_assets.TRAVEL_NOTE_MOUNTING
            )
            first_text = next(note.iter(W + "t"))
            first_text.text = (first_text.text or "") + "drift"
            write_document(copy, document)
            with patch.object(sync_assets, "TEMPLATE_DOTX", copy):
                self.assertEqual(sync_assets.check_assets(), [TEMPLATE.name])

    def test_check_reports_a_damaged_template_as_drift(self):
        with TemporaryDirectory() as tmp:
            copy = Path(tmp) / TEMPLATE.name
            shutil.copy(TEMPLATE, copy)
            sync_assets.replace_zip_part(copy, {"word/document.xml": b"<w:document"})
            with patch.object(sync_assets, "TEMPLATE_DOTX", copy):
                self.assertEqual(sync_assets.check_assets(), [TEMPLATE.name])

    def test_check_detects_macro_drift(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = (ROOT / "Module1.bas").read_text(encoding="utf-8")
            (root / "Module1.bas").write_text(
                source.replace("Option Explicit", "Option Explicit ' drift"),
                encoding="utf-8",
            )
            with patch.object(sync_assets, "ROOT", root):
                self.assertEqual(sync_assets.check_assets(), [WORKBOOK.name])


if __name__ == "__main__":
    unittest.main()
