"""Regression tests for the asset synchronization step (tools/sync_assets.py).

These cover the legacy-template migration, the parameter-note deduplication, the
preview-sheet normalization after the documented clear, and the bracket parser.
They build throwaway copies of the shipped assets; nothing here writes to the
committed files.
"""

import contextlib
import io
import itertools
import shutil
import unittest
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

import openpyxl
from lxml import etree

from tools import ooxml_utils as ox
from tools import sync_assets as sa
from tools import template_content as tc

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE = ROOT / "ТКП_шаблон.dotx"
W = ox.W
NS = ox.NS


def body_text(body) -> str:
    return "".join(t.text or "" for t in body.iter(f"{W}t"))


def paragraph_texts(body) -> list[str]:
    return [ox.word_text(p).strip() for p in body.findall(f"{W}p")]


def gantt_tables(body) -> list:
    return [t for t in body.findall(f"{W}tbl") if ox.is_gantt_table(t)]


def set_paragraph(body, needle: str, new_text: str):
    """Rewrite the first body paragraph whose text starts with `needle`."""
    paragraph = ox.find_paragraph(body, needle)
    ox.set_paragraph_text(paragraph, new_text)
    return paragraph


def schema_problems(root) -> list[str]:
    """OOXML child-order violations in the property containers the sync builds.

    headerReference/footerReference form a repeating choice group
    (EG_HdrFtrReferences), so their relative order is free; every other recognised
    child must follow the canonical sequence Word writes.
    """
    orders = {"pPr": ox.PPR_ORDER, "tcPr": ox.TCPR_ORDER, "rPr": ox.RPR_ORDER, "sectPr": ox.SECTPR_ORDER}

    def rank(order, name):
        if name in ("headerReference", "footerReference"):
            return order.index("headerReference")
        return order.index(name)

    problems = []
    for tag, order in orders.items():
        for container in root.iter(f"{W}{tag}"):
            ranks = [
                (rank(order, etree.QName(child).localname), etree.QName(child).localname)
                for child in container
                if etree.QName(child).localname in order
            ]
            for (a_rank, a_name), (b_rank, b_name) in itertools.pairwise(ranks):
                if a_rank > b_rank:
                    problems.append(f"{tag}: {a_name} before {b_name}")
    return problems


def para_id_problems(root) -> list[str]:
    """Duplicate w14:paraId values within a part (Word requires them unique)."""
    seen = set()
    problems = []
    for paragraph in root.iter(f"{W}p"):
        pid = paragraph.get(f"{{{ox.W14_NS}}}paraId")
        if pid is None:
            continue
        if pid in seen:
            problems.append(f"duplicate w14:paraId {pid}")
        seen.add(pid)
    return problems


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
            parts["word/document.xml"] = ox.write_xml(document)
            ox.replace_zip_part(copy, parts)
        sa.patch_template(copy)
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
            plan = ox.find_table(body, tc.GANTT_ANCHOR)
            old_chart = next(t for t in body.findall(f"{W}tbl") if ox.is_gantt_table(t))
            stale_chart = ox.drop_para_ids(deepcopy(old_chart))
            heading = ox.paragraph_text_of(ox.find_paragraph(body, "Календарный план"), tc.LEGACY_GANTT_HEADING)
            caption = ox.note_paragraph(tc.LEGACY_GANTT_CAPTION)
            plan.addnext(stale_chart)
            plan.addnext(caption)
            plan.addnext(heading)

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        self.assertEqual(len(gantt_tables(body)), 1)
        texts = paragraph_texts(body)
        self.assertNotIn(tc.LEGACY_GANTT_HEADING, texts)
        self.assertNotIn(tc.LEGACY_GANTT_CAPTION, texts)
        # The single chart is fenced by the portrait/landscape section breaks.
        plan = ox.find_table(body, tc.GANTT_ANCHOR)
        chart = gantt_tables(body)[0]
        self.assertEqual(body.index(plan) + 2, body.index(chart))
        opening = body[body.index(plan) + 1]
        closing = body[body.index(chart) + 1]
        self.assertIsNotNone(opening.find(f"{W}pPr/{W}sectPr"))
        self.assertIsNotNone(closing.find(f"{W}pPr/{W}sectPr"))
        self.assertFalse(ox.is_landscape(opening.find(f"{W}pPr/{W}sectPr")))
        self.assertTrue(ox.is_landscape(closing.find(f"{W}pPr/{W}sectPr")))

    # ------------------------------------------------------------------ #2
    def test_parameter_notes_are_rewritten_in_place_not_duplicated(self):
        """Edited travel notes and legend are brought back to the constants once."""

        def make_legacy(body, document):
            set_paragraph(body, tc.TRAVEL_NOTE_PREFIX, "Командировочные расходы: [старая формулировка монтажа].")
            # A second, accidental copy right after the first one.
            mounting = ox.find_paragraph(body, tc.MOUNTING_NOTE_ANCHOR)
            travel = ox.notes_after(mounting, tc.TRAVEL_NOTE_PREFIX)[0]
            travel.addnext(ox.note_paragraph("Командировочные расходы: [дубликат]."))
            set_paragraph(body, tc.PARAMS_LEGEND_ANCHOR, "Параметры шаблона: старая легенда.")
            pnr_table = ox.find_table(body, tc.PNR_TABLE_ANCHOR)
            pnr_note = ox.notes_after(pnr_table, tc.TRAVEL_NOTE_PREFIX)[0]
            ox.set_paragraph_text(pnr_note, "Командировочные расходы: [старая формулировка ПНР].")

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        texts = paragraph_texts(body)
        self.assertEqual(texts.count(tc.TRAVEL_NOTE_MOUNTING), 1)
        self.assertEqual(texts.count(tc.TRAVEL_NOTE_PNR), 1)
        self.assertEqual(texts.count(tc.PARAMS_LEGEND), 1)
        self.assertNotIn("Командировочные расходы: [дубликат].", texts)
        self.assertNotIn("Командировочные расходы: [старая формулировка монтажа].", texts)
        # The yellow parameter runs survive the in-place rewrite.
        for constant in (tc.TRAVEL_NOTE_MOUNTING, tc.TRAVEL_NOTE_PNR):
            paragraph = next(p for p in body.findall(f"{W}p") if ox.word_text(p).strip() == constant)
            yellow = [h for h in paragraph.iter(f"{W}highlight") if h.get(f"{W}val") == "yellow"]
            self.assertTrue(yellow, constant)

    # ------------------------------------------------------------------ #11
    def test_full_legacy_template_migration_is_clean(self):
        """A template of the previous revision is brought to the current content."""

        def make_legacy(body, document):
            # Page-two headings of the earlier revision.
            set_paragraph(body, tc.BASIS_HEADING, tc.LEGACY_NOTE_HEADING)
            set_paragraph(body, tc.EXCLUSIONS_HEADING, tc.LEGACY_EXCLUSIONS_HEADING)
            # The legacy introduction was a plain paragraph (not a bullet).
            ox.find_paragraph(body, tc.LEGACY_EXCLUSIONS_HEADING).addnext(
                ox.note_paragraph("В объём и стоимость настоящего предложения не входят:")
            )
            # A «Обязательства Заказчика» block that the review cut.
            warranty = ox.find_paragraph(body, "Гарантийные обязательства:")
            duties = ox.paragraph_text_of(
                ox.find_paragraph(body, tc.LEGACY_EXCLUSIONS_HEADING), tc.LEGACY_DUTIES_HEADING, bold=True
            )
            warranty.addprevious(duties)
            item = ox.bullet_paragraph("подготовить площадку к монтажу;")
            duties.addnext(item)
            item2 = ox.bullet_paragraph("обеспечить доступ персонала.")
            item.addnext(item2)
            # The site-readiness heading the review removed.
            intro = ox.find_paragraph(body, tc.SITE_READINESS_INTRO)
            intro.addprevious(ox.paragraph_text_of(intro, tc.LEGACY_SITE_READINESS_HEADING, bold=True))
            # The legacy Gantt heading, caption and old chart.
            plan = ox.find_table(body, tc.GANTT_ANCHOR)
            old_chart = next(t for t in body.findall(f"{W}tbl") if ox.is_gantt_table(t))
            stale_chart = ox.drop_para_ids(deepcopy(old_chart))
            heading = ox.note_paragraph(tc.LEGACY_GANTT_HEADING)
            caption = ox.note_paragraph(tc.LEGACY_GANTT_CAPTION)
            plan.addnext(stale_chart)
            plan.addnext(caption)
            plan.addnext(heading)
            # The reference pages listed as an unnumbered information group.
            appendix_list = ox.find_table(body, tc.APPENDIX_LIST_ANCHOR)
            rows = appendix_list.findall(f"{W}tr")
            for row in rows:
                if ox.row_label(row) in {title for title, _ in tc.REFERENCE_APPENDICES}:
                    appendix_list.remove(row)
            example = appendix_list.findall(f"{W}tr")[-1]
            group = ox.item_row(example, tc.LEGACY_INFORMATION_GROUP)
            appendix_list.append(group)
            # An old stage name in the parameters table.
            parameters = ox.find_table(body, tc.DURATION_ANCHOR)
            for paragraph in parameters.iter(f"{W}p"):
                if ox.word_text(paragraph).strip() == "Пусконаладочные работы":
                    ox.set_paragraph_text(paragraph, "Наладка ПТК и комплексная наладка системы")
                    break

        with TemporaryDirectory() as tmp:
            document = self.patch_copy(tmp, make_legacy)
        body = document.find(f"{W}body")
        texts = paragraph_texts(body)
        text = body_text(body)
        # No legacy heading survives as a paragraph of its own.
        for legacy in (
            tc.LEGACY_NOTE_HEADING,
            tc.LEGACY_EXCLUSIONS_HEADING,
            tc.LEGACY_DUTIES_HEADING,
            tc.LEGACY_SITE_READINESS_HEADING,
            tc.LEGACY_GANTT_HEADING,
            tc.LEGACY_GANTT_CAPTION,
        ):
            self.assertNotIn(legacy, texts, legacy)
        self.assertNotIn(tc.LEGACY_INFORMATION_GROUP, text)
        self.assertNotIn("Наладка ПТК и комплексная наладка", text)
        self.assertNotIn("В объём и стоимость настоящего предложения не входят:", texts)
        # The current headings are back, exactly once.
        self.assertEqual(texts.count(tc.BASIS_HEADING), 1)
        self.assertEqual(texts.count(tc.EXCLUSIONS_HEADING), 1)
        # One chart, one of each parameter note.
        self.assertEqual(len(gantt_tables(body)), 1)
        self.assertEqual(texts.count(tc.TRAVEL_NOTE_MOUNTING), 1)
        self.assertEqual(texts.count(tc.TRAVEL_NOTE_PNR), 1)
        self.assertEqual(texts.count(tc.PARAMS_LEGEND), 1)
        # The reference appendices are listed and numbered again.
        appendix_list = ox.find_table(body, tc.APPENDIX_LIST_ANCHOR)
        labels = [ox.row_label(row) for row in appendix_list.findall(f"{W}tr")]
        for title, _ in tc.REFERENCE_APPENDICES:
            self.assertIn(title, labels)
        # Bookmarks stay unique and paired after the migration.
        starts = [s.get(f"{W}id") for s in document.iter(f"{W}bookmarkStart")]
        ends = [e.get(f"{W}id") for e in document.iter(f"{W}bookmarkEnd")]
        self.assertEqual(len(starts), len(set(starts)))
        self.assertEqual(set(starts), set(ends))
        # OOXML child order and paragraph ids stay valid through the migration.
        self.assertEqual(schema_problems(document), [])
        self.assertEqual(para_id_problems(document), [])

    # ------------------------------------------------------------------ #11 split_parameters
    def test_split_parameters_plain_and_marked_segments(self):
        self.assertEqual(
            ox.split_parameters("сети ~220 В (1ф) и [~380 В (3ф)] частотой 50 Гц"),
            [("сети ~220 В (1ф) и ", False), ("[~380 В (3ф)]", True), (" частотой 50 Гц", False)],
        )
        self.assertEqual(
            ox.split_parameters("[a] и [b]"),
            [("[a]", True), (" и ", False), ("[b]", True)],
        )
        self.assertEqual(ox.split_parameters("без параметров"), [("без параметров", False)])
        self.assertEqual(ox.split_parameters(""), [])

    def test_split_parameters_rejects_nested_brackets(self):
        with self.assertRaises(ValueError):
            ox.split_parameters("[a [b]]")

    def test_split_parameters_rejects_unbalanced_brackets(self):
        for broken in ("[a", "a]", "текст [не закрыт"):
            with self.assertRaises(ValueError):
                ox.split_parameters(broken)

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
                self.assertNotEqual(root.find(f"{ox.X}dimension").get("ref"), "A1:G3")
                sa.patch_preview_sheet()
                with ZipFile(book) as archive:
                    root = etree.fromstring(archive.read(part))
            finally:
                sa.WORKBOOK = original

        self.assertEqual(root.find(f"{ox.X}dimension").get("ref"), "A1:G3")
        data = root.find(f"{ox.X}sheetData")
        for row in data.findall(f"{ox.X}row"):
            for cell in row.findall(f"{ox.X}c"):
                match = tc._PREVIEW_CELL_RE.match(cell.get("r", ""))
                if match and int(match.group(2)) >= 2:
                    self.fail(f"preview cell {cell.get('r')} survived the clear")
        cols = root.find(f"{ox.X}cols")
        hidden = [c for c in cols.findall(f"{ox.X}col") if c.get("min") == "6"]
        self.assertEqual(hidden[0].get("hidden"), "1")
        # The hints in G1:G3 are preserved.
        hints = [c for c in data.iter(f"{ox.X}c") if c.get("r") in ("G1", "G2", "G3")]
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
            ox.replace_zip_part(copy, parts)
            original = sa.TEMPLATE_DOTX
            sa.TEMPLATE_DOTX = copy
            try:
                self.assertEqual(sa.check_assets(), 1)
            finally:
                sa.TEMPLATE_DOTX = original

    def test_check_assets_detects_module_drift(self):
        with TemporaryDirectory() as tmp:
            bas = Path(tmp) / "Module1.bas"
            bas.write_text((ROOT / "Module1.bas").read_text(encoding="utf-8") + "\n' drift\n", encoding="utf-8")
            original = sa.MODULE_BAS
            sa.MODULE_BAS = bas
            try:
                self.assertEqual(sa.check_assets(), 1)
            finally:
                sa.MODULE_BAS = original


class OoxmlHelperTests(unittest.TestCase):
    """Unit tests for the low-level OOXML helpers (acceptance #8)."""

    def test_replace_zip_part_rejects_an_unknown_member(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "doc.zip"
            with ZipFile(path, "w") as z:
                z.writestr("a.xml", "<a/>")
            # Appending an unreferenced part would orphan it (no [Content_Types].xml
            # or .rels entry); refuse and leave the archive byte-for-byte untouched.
            with self.assertRaises(KeyError):
                ox.replace_zip_part(path, {"b.xml": b"<b/>"})
            with ZipFile(path) as z:
                self.assertEqual(z.namelist(), ["a.xml"])
                self.assertEqual(z.read("a.xml"), b"<a/>")

    def test_replace_zip_part_removes_a_member(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "doc.zip"
            with ZipFile(path, "w") as z:
                z.writestr("a.xml", "<a/>")
                z.writestr("b.xml", "<b/>")
            ox.replace_zip_part(path, {"a.xml": b"<a2/>"}, remove_members={"b.xml"})
            with ZipFile(path) as z:
                self.assertEqual(z.read("a.xml"), b"<a2/>")
                self.assertNotIn("b.xml", z.namelist())

    def test_set_page_orientation_builds_a4_without_pg_sz(self):
        sectPr = etree.Element(f"{W}sectPr")
        ox.set_page_orientation(sectPr, landscape=True)
        page = sectPr.find(f"{W}pgSz")
        self.assertEqual(page.get(f"{W}w"), "16838")
        self.assertEqual(page.get(f"{W}h"), "11906")
        self.assertEqual(page.get(f"{W}orient"), "landscape")

    def test_set_page_orientation_defaults_missing_paper_dimensions(self):
        # An existing <w:pgSz> may omit w/h; default to A4 instead of int(None).
        sectPr = etree.Element(f"{W}sectPr")
        page = etree.SubElement(sectPr, f"{W}pgSz")
        ox.set_page_orientation(sectPr, landscape=True)
        self.assertEqual(page.get(f"{W}w"), "16838")
        self.assertEqual(page.get(f"{W}h"), "11906")
        self.assertFalse(ox.is_landscape(etree.Element(f"{W}sectPr")))

    def test_section_break_drops_title_pg_and_page_numbers(self):
        body = etree.Element(f"{W}body")
        sectPr = etree.SubElement(body, f"{W}sectPr")
        etree.SubElement(sectPr, f"{W}titlePg")
        pgnum = etree.SubElement(sectPr, f"{W}pgNumType")
        pgnum.set(f"{W}start", "1")
        paragraph = ox.section_break_paragraph(body, landscape=True)
        clone = paragraph.find(f"{W}pPr/{W}sectPr")
        self.assertIsNone(clone.find(f"{W}titlePg"))
        self.assertIsNone(clone.find(f"{W}pgNumType"))
        # The original section keeps its own settings.
        self.assertIsNotNone(sectPr.find(f"{W}titlePg"))

    def test_reword_opening_spans_runs_and_keeps_trailing(self):
        body = etree.Element(f"{W}body")
        p = etree.SubElement(body, f"{W}p")
        run = etree.SubElement(p, f"{W}r")
        t = etree.SubElement(run, f"{W}t")
        t.text = "Настоящее "
        run2 = etree.SubElement(p, f"{W}r")
        t2 = etree.SubElement(run2, f"{W}t")
        t2.text = "предложение описывает"
        run3 = etree.SubElement(p, f"{W}r")
        t3 = etree.SubElement(run3, f"{W}t")
        t3.text = " решение"
        t3.set(ox.XML_SPACE, "preserve")
        ox.reword_opening(body, "Настоящее предложение", "Данное предложение")
        self.assertEqual(ox.word_text(p), "Данное предложение описывает решение")
        self.assertEqual(t3.get(ox.XML_SPACE), "preserve")

    def test_reword_opening_preserves_leading_whitespace(self):
        # find_paragraph matches on the stripped text, so a paragraph may begin
        # with spaces that are not part of `old`; they must survive, and the whole
        # of `old` must be consumed (no stray trailing character left behind).
        body = etree.Element(f"{W}body")
        p = etree.SubElement(body, f"{W}p")
        r = etree.SubElement(p, f"{W}r")
        t = etree.SubElement(r, f"{W}t")
        t.text = "  Настоящее предложение описывает решение"
        ox.reword_opening(body, "Настоящее предложение", "Данное предложение")
        self.assertEqual(ox.word_text(p), "  Данное предложение описывает решение")
        self.assertEqual(t.get(ox.XML_SPACE), "preserve")

    def test_font_policy_reaches_indirect_parents(self):
        styles = etree.Element(f"{W}styles")

        def style(style_id, size, based_on=None):
            s = etree.SubElement(styles, f"{W}style")
            s.set(f"{W}styleId", style_id)
            if based_on:
                b = etree.SubElement(s, f"{W}basedOn")
                b.set(f"{W}val", based_on)
            rpr = etree.SubElement(s, f"{W}rPr")
            sz = etree.SubElement(rpr, f"{W}sz")
            sz.set(f"{W}val", size)
            return s

        style("Child", "24", based_on="Parent")
        parent = style("Parent", "22")
        document = etree.Element(f"{W}document")
        p = etree.SubElement(document, f"{W}p")
        ppr = etree.SubElement(p, f"{W}pPr")
        pstyle = etree.SubElement(ppr, f"{W}pStyle")
        pstyle.set(f"{W}val", "Child")
        numbering = etree.Element(f"{W}numbering")
        tc.apply_font_policy(document, styles, numbering)
        self.assertEqual(parent.find(f"{W}rPr/{W}sz").get(f"{W}val"), "24")

    def test_font_policy_raises_numbering_sizes(self):
        # A bullet/number level inherits its run size from word/numbering.xml; the
        # 12 pt rule must reach the abstract numbering the document actually uses.
        document = etree.Element(f"{W}document")
        p = etree.SubElement(document, f"{W}p")
        ppr = etree.SubElement(p, f"{W}pPr")
        numpr = etree.SubElement(ppr, f"{W}numPr")
        numid = etree.SubElement(numpr, f"{W}numId")
        numid.set(f"{W}val", "1")
        styles = etree.Element(f"{W}styles")
        numbering = etree.Element(f"{W}numbering")
        num = etree.SubElement(numbering, f"{W}num")
        num.set(f"{W}numId", "1")
        absref = etree.SubElement(num, f"{W}abstractNumId")
        absref.set(f"{W}val", "0")
        abstract = etree.SubElement(numbering, f"{W}abstractNum")
        abstract.set(f"{W}abstractNumId", "0")
        lvl = etree.SubElement(abstract, f"{W}lvl")
        rpr = etree.SubElement(lvl, f"{W}rPr")
        sz = etree.SubElement(rpr, f"{W}sz")
        sz.set(f"{W}val", "20")
        szcs = etree.SubElement(rpr, f"{W}szCs")
        szcs.set(f"{W}val", "22")
        tc.apply_font_policy(document, styles, numbering)
        self.assertEqual(sz.get(f"{W}val"), "24")
        self.assertEqual(szcs.get(f"{W}val"), "24")

    def test_shipped_template_numbering_uses_house_size(self):
        with ZipFile(TEMPLATE) as archive:
            document = etree.fromstring(archive.read("word/document.xml"))
            numbering = etree.fromstring(archive.read("word/numbering.xml"))
        used = {n.get(f"{W}val") for n in document.iter(f"{W}numId")}
        used_abstract = {
            n.find(f"{W}abstractNumId").get(f"{W}val")
            for n in numbering.findall(f"{W}num")
            if n.get(f"{W}numId") in used
        }
        self.assertTrue(used_abstract, "the template uses no numbered lists")
        for abstract in numbering.findall(f"{W}abstractNum"):
            if abstract.get(f"{W}abstractNumId") in used_abstract:
                for tag in ("sz", "szCs"):
                    for size in abstract.iter(f"{W}{tag}"):
                        self.assertNotIn(size.get(f"{W}val"), ox.RETIRED_SIZES)

    def test_mounting_scope_keeps_labels_aligned_when_anchor_is_absent(self):
        body = etree.Element(f"{W}body")
        tbl = etree.SubElement(body, f"{W}tbl")
        header = etree.SubElement(tbl, f"{W}tr")
        htc = etree.SubElement(header, f"{W}tc")
        hp = etree.SubElement(htc, f"{W}p")
        hr = etree.SubElement(hp, f"{W}r")
        ht = etree.SubElement(hr, f"{W}t")
        ht.text = "Anchor"
        row = etree.SubElement(tbl, f"{W}tr")
        cell = etree.SubElement(row, f"{W}tc")
        p = etree.SubElement(cell, f"{W}p")
        r = etree.SubElement(p, f"{W}r")
        t = etree.SubElement(r, f"{W}t")
        t.text = "Existing work"
        note = etree.SubElement(body, f"{W}p")
        nr = etree.SubElement(note, f"{W}r")
        nt = etree.SubElement(nr, f"{W}t")
        nt.text = tc.MOUNTING_NOTE
        with (
            patch.object(tc, "MOUNTING_ANCHOR", "Anchor"),
            patch.object(tc, "MOUNTING_FIRST_WORK", "First work"),
            patch.object(tc, "MOUNTING_EXTRA_WORKS", ("Extra work",)),
            patch.object(tc, "MOUNTING_NOTE", tc.MOUNTING_NOTE),
        ):
            tc.add_mounting_scope(body)
        labels = [ox.row_label(tr) for tr in tbl.findall(f"{W}tr")]
        self.assertIn("First work", labels)
        self.assertIn("Extra work", labels)


class CliScopeTests(unittest.TestCase):
    """The --only-template / --only-workbook flags narrow what main() writes."""

    def _run_scoped(self, flag):
        with TemporaryDirectory() as tmp:
            template = Path(tmp) / TEMPLATE.name
            book = Path(tmp) / WORKBOOK.name
            shutil.copy(TEMPLATE, template)
            shutil.copy(WORKBOOK, book)
            before_template = sa._zip_snapshot(template)
            before_book = sa._zip_snapshot(book)
            orig_template, orig_book = sa.TEMPLATE_DOTX, sa.WORKBOOK
            sa.TEMPLATE_DOTX, sa.WORKBOOK = template, book
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    code = sa.main([flag])
            finally:
                sa.TEMPLATE_DOTX, sa.WORKBOOK = orig_template, orig_book
            self.assertEqual(code, 0)
            return before_template, before_book, sa._zip_snapshot(template), sa._zip_snapshot(book)

    def test_only_template_leaves_workbook_untouched(self):
        bt, bb, at, ab = self._run_scoped("--only-template")
        self.assertEqual(bb, ab)  # workbook byte-for-byte unchanged
        self.assertEqual(bt, at)  # template already in sync, stays in sync

    def test_only_workbook_leaves_template_untouched(self):
        bt, bb, at, ab = self._run_scoped("--only-workbook")
        self.assertEqual(bt, at)  # template byte-for-byte unchanged
        self.assertEqual(bb, ab)  # workbook already in sync, stays in sync

    def test_check_flag_honors_scope(self):
        # --check is read-only, so it can run against the committed assets.
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(sa.main(["--check", "--only-template"]), 0)
            self.assertEqual(sa.main(["--check", "--only-workbook"]), 0)

    def test_scope_flags_are_mutually_exclusive(self):
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as caught:
            sa.main(["--only-template", "--only-workbook"])
        self.assertEqual(caught.exception.code, 2)


if __name__ == "__main__":
    unittest.main()


class PreviewMergeTests(unittest.TestCase):
    """The preview must never ship merges that only partly cover A1:F.

    Regression for the state a re-uploaded workbook arrives in: header cells
    merged A3:A4 … E3:E4 make Range.ClearContents raise Excel error 1004
    ("Cannot change part of a merged cell") in both macro entry points, and the
    merged cells cannot hold the generated rows.
    """

    def _patched(self, mutate):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            mutate(book)
            sa.patch_preview_sheet(book, force=True)
            part = sa.preview_sheet_part(path=book)
            with ZipFile(book) as archive:
                return etree.fromstring(archive.read(part))

    def test_header_merges_over_the_preview_are_dissolved(self):
        def mutate(book):
            wb = openpyxl.load_workbook(book, keep_vba=True)
            preview = wb["Спец_ТКП"]
            preview.merge_cells("A3:E4")
            preview.merge_cells("I3:K3")
            wb.save(book)
            wb.close()

        root = self._patched(mutate)
        refs = [m.get("ref") for m in root.iter(f"{ox.X}mergeCell")]
        # A merge reaching into A1:F is gone; the shipped helper-column merges
        # to the right of the preview (I3:K3, L3:N3) survive.
        self.assertEqual(refs, ["I3:K3", "L3:N3"])

    def test_merge_count_matches_the_kept_merges(self):
        def mutate(book):
            wb = openpyxl.load_workbook(book, keep_vba=True)
            preview = wb["Спец_ТКП"]
            preview.merge_cells("A3:C4")
            preview.merge_cells("D3:F4")
            preview.merge_cells("L3:N3")
            wb.save(book)
            wb.close()

        root = self._patched(mutate)
        merges = root.find(f"{ox.X}mergeCells")
        self.assertIsNotNone(merges)
        kept = [m.get("ref") for m in merges.findall(f"{ox.X}mergeCell")]
        # The two A1:F merges are gone; the shipped helper merges remain.
        self.assertEqual(kept, ["I3:K3", "L3:N3"])
        self.assertEqual(merges.get("count"), str(len(kept)))

    def test_all_merges_removed_drops_the_container(self):
        def mutate(book):
            wb = openpyxl.load_workbook(book, keep_vba=True)
            preview = wb["Спец_ТКП"]
            for ref in ("I3:K3", "L3:N3"):
                preview.unmerge_cells(ref)
            preview.merge_cells("A3:E4")
            wb.save(book)
            wb.close()

        root = self._patched(mutate)
        # No merge survives, so the now-empty container is dropped rather than
        # left behind with count="0".
        self.assertIsNone(root.find(f"{ox.X}mergeCells"))

    def test_shipped_workbook_has_no_merges_over_the_preview(self):
        part = sa.preview_sheet_part()
        with ZipFile(WORKBOOK) as archive:
            root = etree.fromstring(archive.read(part))
        for merge in root.iter(f"{ox.X}mergeCell"):
            area = sa._preview_merge_area(merge.get("ref"))
            if area is not None:
                self.assertGreater(area[0], sa.PREVIEW_LAST_COLUMN, merge.get("ref"))


class ForcePreviewTests(unittest.TestCase):
    def test_force_discards_generated_rows(self):
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / "Gen_TKP.xlsm"
            shutil.copy(WORKBOOK, book)
            wb = openpyxl.load_workbook(book, keep_vba=True)
            wb["Спец_ТКП"]["B2"] = "stale generated row"
            wb.save(book)
            wb.close()
            with self.assertRaisesRegex(ValueError, "not empty"):
                sa.patch_preview_sheet(book)
            sa.patch_preview_sheet(book, force=True)
            part = sa.preview_sheet_part(path=book)
            with ZipFile(book) as archive:
                root = etree.fromstring(archive.read(part))
            values = {c.get("r"): c for c in root.iter(f"{ox.X}c")}
            self.assertNotIn("B2", values)
            self.assertEqual(root.find(f"{ox.X}dimension").get("ref"), "A1:G3")
