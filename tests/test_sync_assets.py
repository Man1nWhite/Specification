"""Regression tests for the asset synchronization step (tools/sync_assets.py).

These cover the legacy-template migration, the parameter-note deduplication, the
preview-sheet normalization after the documented clear, and the bracket parser.
They build throwaway copies of the shipped assets; nothing here writes to the
committed files.
"""

import shutil
import unittest
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import openpyxl
from lxml import etree

from tools import sync_assets as sa

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE = ROOT / "ТКП_шаблон.dotx"
W = sa.W
NS = sa.NS


def body_text(body) -> str:
    return "".join(t.text or "" for t in body.iter(f"{W}t"))


def paragraph_texts(body) -> list[str]:
    return [sa.word_text(p).strip() for p in body.findall(f"{W}p")]


def gantt_tables(body) -> list:
    return [t for t in body.findall(f"{W}tbl") if sa.is_gantt_table(t)]


def set_paragraph(body, needle: str, new_text: str):
    """Rewrite the first body paragraph whose text starts with `needle`."""
    paragraph = sa.find_paragraph(body, needle)
    sa.set_paragraph_text(paragraph, new_text)
    return paragraph


class SyncAssetsTest(unittest.TestCase):
    def patch_copy(self, tmp, transform=None):
        """Copy the template, optionally make it 'legacy', then synchronize it.

        Returns the parsed ``word/document.xml`` root (in memory, so it outlives
        the temporary directory).
        """
        copy = Path(tmp) / TEMPLATE.name
        shutil.copy(TEMPLATE, copy)
        if transform is not None:
            with ZipFile(copy) as archive:
                parts = {name: archive.read(name) for name in archive.namelist()}
            document = etree.fromstring(parts["word/document.xml"])
            body = document.find(f"{W}body")
            transform(body, document)
            parts["word/document.xml"] = sa.write_xml(document)
            sa.replace_zip_part(copy, parts)
        original = sa.TEMPLATE_DOTX
        sa.TEMPLATE_DOTX = copy
        try:
            sa.patch_template()
        finally:
            sa.TEMPLATE_DOTX = original
        with ZipFile(copy) as archive:
            return etree.fromstring(archive.read("word/document.xml"))

    # ------------------------------------------------------------------ #1
    def test_legacy_gantt_migration_leaves_exactly_one_chart(self):
        """The heading/caption/old chart between the plan and the new chart go.

        Regression: the cleanup sweep stopped at the first prose paragraph, so a
        legacy «Диаграмма Ганта:» heading and caption left the old chart behind
        and the document ended up with two charts.
        """
        def make_legacy(body, document):
            plan = sa.find_table(body, sa.GANTT_ANCHOR)
            old_chart = next(t for t in body.findall(f"{W}tbl") if sa.is_gantt_table(t))
            stale_chart = sa.drop_para_ids(deepcopy(old_chart))
            heading = sa.paragraph_text_of(sa.find_paragraph(body, "Календарный план"), sa.LEGACY_GANTT_HEADING)
            caption = sa.note_paragraph(sa.LEGACY_GANTT_CAPTION)
            plan.addnext(stale_chart)
            plan.addnext(caption)
            plan.addnext(heading)

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        self.assertEqual(len(gantt_tables(body)), 1)
        texts = paragraph_texts(body)
        self.assertNotIn(sa.LEGACY_GANTT_HEADING, texts)
        self.assertNotIn(sa.LEGACY_GANTT_CAPTION, texts)
        # The single chart is fenced by the portrait/landscape section breaks.
        plan = sa.find_table(body, sa.GANTT_ANCHOR)
        chart = gantt_tables(body)[0]
        self.assertEqual(body.index(plan) + 2, body.index(chart))
        opening = body[body.index(plan) + 1]
        closing = body[body.index(chart) + 1]
        self.assertIsNotNone(opening.find(f"{W}pPr/{W}sectPr"))
        self.assertIsNotNone(closing.find(f"{W}pPr/{W}sectPr"))
        self.assertFalse(sa.is_landscape(opening.find(f"{W}pPr/{W}sectPr")))
        self.assertTrue(sa.is_landscape(closing.find(f"{W}pPr/{W}sectPr")))

    # ------------------------------------------------------------------ #2
    def test_parameter_notes_are_rewritten_in_place_not_duplicated(self):
        """Edited travel notes and legend are brought back to the constants once."""
        def make_legacy(body, document):
            set_paragraph(body, sa.TRAVEL_NOTE_PREFIX, "Командировочные расходы: [старая формулировка монтажа].")
            # A second, accidental copy right after the first one.
            mounting = sa.find_paragraph(body, sa.MOUNTING_NOTE_ANCHOR)
            travel = sa.notes_after(mounting, sa.TRAVEL_NOTE_PREFIX)[0]
            travel.addnext(sa.note_paragraph("Командировочные расходы: [дубликат]."))
            set_paragraph(body, sa.PARAMS_LEGEND_ANCHOR, "Параметры шаблона: старая легенда.")
            pnr_table = sa.find_table(body, sa.PNR_TABLE_ANCHOR)
            pnr_note = sa.notes_after(pnr_table, sa.TRAVEL_NOTE_PREFIX)[0]
            sa.set_paragraph_text(pnr_note, "Командировочные расходы: [старая формулировка ПНР].")

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        texts = paragraph_texts(body)
        self.assertEqual(texts.count(sa.TRAVEL_NOTE_MOUNTING), 1)
        self.assertEqual(texts.count(sa.TRAVEL_NOTE_PNR), 1)
        self.assertEqual(texts.count(sa.PARAMS_LEGEND), 1)
        self.assertNotIn("Командировочные расходы: [дубликат].", texts)
        self.assertNotIn("Командировочные расходы: [старая формулировка монтажа].", texts)
        # The yellow parameter runs survive the in-place rewrite.
        for constant in (sa.TRAVEL_NOTE_MOUNTING, sa.TRAVEL_NOTE_PNR):
            paragraph = next(p for p in body.findall(f"{W}p") if sa.word_text(p).strip() == constant)
            yellow = [h for h in paragraph.iter(f"{W}highlight") if h.get(f"{W}val") == "yellow"]
            self.assertTrue(yellow, constant)

    # ------------------------------------------------------------------ #11
    def test_full_legacy_template_migration_is_clean(self):
        """A template of the previous revision is brought to the current content."""
        def make_legacy(body, document):
            # Page-two headings of the earlier revision.
            set_paragraph(body, sa.BASIS_HEADING, sa.LEGACY_NOTE_HEADING)
            set_paragraph(body, sa.EXCLUSIONS_HEADING, sa.LEGACY_EXCLUSIONS_HEADING)
            # The legacy introduction was a plain paragraph (not a bullet).
            sa.find_paragraph(body, sa.LEGACY_EXCLUSIONS_HEADING).addnext(
                sa.note_paragraph("В объём и стоимость настоящего предложения не входят:"))
            # A «Обязательства Заказчика» block that the review cut.
            warranty = sa.find_paragraph(body, "Гарантийные обязательства:")
            duties = sa.paragraph_text_of(sa.find_paragraph(body, sa.LEGACY_EXCLUSIONS_HEADING),
                                          sa.LEGACY_DUTIES_HEADING, bold=True)
            warranty.addprevious(duties)
            item = sa.bullet_paragraph("подготовить площадку к монтажу;")
            duties.addnext(item)
            item2 = sa.bullet_paragraph("обеспечить доступ персонала.")
            item.addnext(item2)
            # The site-readiness heading the review removed.
            intro = sa.find_paragraph(body, sa.SITE_READINESS_INTRO)
            intro.addprevious(sa.paragraph_text_of(intro, sa.LEGACY_SITE_READINESS_HEADING, bold=True))
            # The legacy Gantt heading, caption and old chart.
            plan = sa.find_table(body, sa.GANTT_ANCHOR)
            old_chart = next(t for t in body.findall(f"{W}tbl") if sa.is_gantt_table(t))
            stale_chart = sa.drop_para_ids(deepcopy(old_chart))
            heading = sa.note_paragraph(sa.LEGACY_GANTT_HEADING)
            caption = sa.note_paragraph(sa.LEGACY_GANTT_CAPTION)
            plan.addnext(stale_chart)
            plan.addnext(caption)
            plan.addnext(heading)
            # The reference pages listed as an unnumbered information group.
            appendix_list = sa.find_table(body, sa.APPENDIX_LIST_ANCHOR)
            rows = appendix_list.findall(f"{W}tr")
            for row in rows:
                if sa.row_label(row) in {title for title, _ in sa.REFERENCE_APPENDICES}:
                    appendix_list.remove(row)
            example = appendix_list.findall(f"{W}tr")[-1]
            group = sa.item_row(example, sa.LEGACY_INFORMATION_GROUP)
            appendix_list.append(group)
            # An old stage name in the parameters table.
            parameters = sa.find_table(body, sa.DURATION_ANCHOR)
            for paragraph in parameters.iter(f"{W}p"):
                if sa.word_text(paragraph).strip() == "Пусконаладочные работы":
                    sa.set_paragraph_text(paragraph, "Наладка ПТК и комплексная наладка системы")
                    break

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        texts = paragraph_texts(body)
        text = body_text(body)
        # No legacy heading survives as a paragraph of its own.
        for legacy in (
            sa.LEGACY_NOTE_HEADING, sa.LEGACY_EXCLUSIONS_HEADING, sa.LEGACY_DUTIES_HEADING,
            sa.LEGACY_SITE_READINESS_HEADING, sa.LEGACY_GANTT_HEADING, sa.LEGACY_GANTT_CAPTION,
        ):
            self.assertNotIn(legacy, texts, legacy)
        self.assertNotIn(sa.LEGACY_INFORMATION_GROUP, text)
        self.assertNotIn("Наладка ПТК и комплексная наладка", text)
        self.assertNotIn("В объём и стоимость настоящего предложения не входят:", texts)
        # The current headings are back, exactly once.
        self.assertEqual(texts.count(sa.BASIS_HEADING), 1)
        self.assertEqual(texts.count(sa.EXCLUSIONS_HEADING), 1)
        # One chart, one of each parameter note.
        self.assertEqual(len(gantt_tables(body)), 1)
        self.assertEqual(texts.count(sa.TRAVEL_NOTE_MOUNTING), 1)
        self.assertEqual(texts.count(sa.TRAVEL_NOTE_PNR), 1)
        self.assertEqual(texts.count(sa.PARAMS_LEGEND), 1)
        # The reference appendices are listed and numbered again.
        appendix_list = sa.find_table(body, sa.APPENDIX_LIST_ANCHOR)
        labels = [sa.row_label(row) for row in appendix_list.findall(f"{W}tr")]
        for title, _ in sa.REFERENCE_APPENDICES:
            self.assertIn(title, labels)
        # Bookmarks stay unique and paired after the migration.
        starts = [s.get(f"{W}id") for s in document.iter(f"{W}bookmarkStart")]
        ends = [e.get(f"{W}id") for e in document.iter(f"{W}bookmarkEnd")]
        self.assertEqual(len(starts), len(set(starts)))
        self.assertEqual(set(starts), set(ends))

    # ------------------------------------------------------------------ #11 split_parameters
    def test_split_parameters_plain_and_marked_segments(self):
        self.assertEqual(
            sa.split_parameters("сети ~220 В (1ф) и [~380 В (3ф)] частотой 50 Гц"),
            [("сети ~220 В (1ф) и ", False), ("[~380 В (3ф)]", True), (" частотой 50 Гц", False)],
        )
        self.assertEqual(
            sa.split_parameters("[a] и [b]"),
            [("[a]", True), (" и ", False), ("[b]", True)],
        )
        self.assertEqual(sa.split_parameters("без параметров"), [("без параметров", False)])
        self.assertEqual(sa.split_parameters(""), [])

    def test_split_parameters_rejects_nested_brackets(self):
        with self.assertRaises(ValueError):
            sa.split_parameters("[a [b]]")

    def test_split_parameters_rejects_unbalanced_brackets(self):
        for broken in ("[a", "a]", "текст [не закрыт"):
            with self.assertRaises(ValueError):
                sa.split_parameters(broken)

    # ------------------------------------------------------------------ #3 / #11
    def test_preview_normalizes_after_clearing_a2f(self):
        """Clearing A2:F with a grown dimension still synchronizes cleanly."""
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            wb = openpyxl.load_workbook(book, keep_vba=True)
            preview = wb["Спец_ТКП"]
            # Populate preview rows up to row 20, then clear A2:F as the README
            # instructs. Excel/openpyxl keep the dimension grown and the G hints.
            for row in range(2, 21):
                for col in range(1, 7):
                    preview.cell(row, col, f"data{row}-{col}")
            for row in range(2, 21):
                for col in range(1, 7):
                    preview.cell(row, col).value = None
            wb.save(book)
            wb.close()

            original = sa.WORKBOOK
            sa.WORKBOOK = book
            try:
                part = sa.preview_sheet_part()
                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
                self.assertNotEqual(root.find(f"{sa.X}dimension").get("ref"), "A1:G3")
                sa.patch_preview_sheet()
                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
            finally:
                sa.WORKBOOK = original

        self.assertEqual(root.find(f"{sa.X}dimension").get("ref"), "A1:G3")
        data = root.find(f"{sa.X}sheetData")
        for row in data.findall(f"{sa.X}row"):
            for cell in row.findall(f"{sa.X}c"):
                match = sa._PREVIEW_CELL_RE.match(cell.get("r", ""))
                if match and int(match.group(2)) >= 2:
                    self.fail(f"preview cell {cell.get('r')} survived the clear")
        cols = root.find(f"{sa.X}cols")
        hidden = [c for c in cols.findall(f"{sa.X}col") if c.get("min") == "6"]
        self.assertEqual(hidden[0].get("hidden"), "1")
        # The hints in G1:G3 are preserved.
        hints = [c for c in data.iter(f"{sa.X}c") if c.get("r") in ("G1", "G2", "G3")]
        self.assertEqual(len(hints), 3)

    def test_preview_refuses_real_data(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            wb = openpyxl.load_workbook(book, keep_vba=True)
            wb["Спец_ТКП"]["B2"] = "real data"
            wb.save(book)
            wb.close()
            original = sa.WORKBOOK
            sa.WORKBOOK = book
            try:
                with self.assertRaisesRegex(ValueError, "not empty"):
                    sa.patch_preview_sheet()
            finally:
                sa.WORKBOOK = original

    # ------------------------------------------------------------------ #4
    def test_check_assets_passes_on_clean_repo(self):
        self.assertEqual(sa.check_assets(), 0)

    def test_check_assets_detects_template_drift(self):
        with TemporaryDirectory() as tmp:
            copy = Path(tmp) / TEMPLATE.name
            shutil.copy(TEMPLATE, copy)
            with ZipFile(copy) as archive:
                parts = {name: archive.read(name) for name in archive.namelist()}
            doc = parts["word/document.xml"].decode("utf-8")
            parts["word/document.xml"] = doc.replace("24 месяца", "25 месяца", 1).encode("utf-8")
            sa.replace_zip_part(copy, parts)
            original = sa.TEMPLATE_DOTX
            sa.TEMPLATE_DOTX = copy
            try:
                self.assertEqual(sa.check_assets(), 1)
            finally:
                sa.TEMPLATE_DOTX = original

    def test_check_assets_detects_module_drift(self):
        with TemporaryDirectory() as tmp:
            bas = Path(tmp) / "Module1.bas"
            bas.write_text((ROOT / "Module1.bas").read_text(encoding="utf-8") + "\n' drift\n",
                           encoding="utf-8")
            original = sa.MODULE_BAS
            sa.MODULE_BAS = bas
            try:
                self.assertEqual(sa.check_assets(), 1)
            finally:
                sa.MODULE_BAS = original


if __name__ == "__main__":
    unittest.main()
