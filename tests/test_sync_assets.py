"""Regression tests for tools/sync_assets.py.

The tool owns the template: a template of the previous revision has to come out
of a run as a clean, schema-valid document with nothing of the old revision
left behind, and a template that is already in sync must not change by a single
byte — in the template, in the preview sheet or in the embedded macro.
"""

import contextlib
import io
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
X = sync_assets.X
NS = sync_assets.NS


def read_part(path: Path, name: str) -> etree._Element:
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read(name))


def body_of(document: etree._Element) -> etree._Element:
    body = document.find(".//w:body", NS)
    assert body is not None
    return body


def text_of(element: etree._Element) -> str:
    return sync_assets.word_text(element).strip()


def paragraph_texts(body: etree._Element) -> list[str]:
    return [text_of(paragraph) for paragraph in body.findall(W + "p")]


def schema_problems(root: etree._Element) -> list[str]:
    """Where a part breaks the child order the OOXML content model asks for."""
    problems = []
    for tag, order in (
        ("pPr", sync_assets.PPR_ORDER),
        ("rPr", sync_assets.RPR_ORDER),
        ("tcPr", sync_assets.TCPR_ORDER),
        ("sectPr", sync_assets.SECTPR_ORDER),
    ):
        for element in root.iter(W + tag):
            names = [etree.QName(child).localname for child in element]
            # Header and footer references share one slot: the schema lets them
            # repeat in any order, as long as they all come first.
            ranks = [
                0 if name in ("headerReference", "footerReference") else order.index(name)
                for name in names
                if name in order
            ]
            if ranks != sorted(ranks):
                problems.append(f"{tag}: {names}")
    for table in root.iter(W + "tbl"):
        names = [etree.QName(child).localname for child in table]
        if names[:2] != ["tblPr", "tblGrid"]:
            problems.append(f"tbl: {names[:2]}")
        if "tr" not in names[2:]:
            problems.append("tbl: no rows")
    return problems


def bookmark_problems(root: etree._Element) -> list[str]:
    """Duplicate or unpaired bookmark ids: Word offers to repair the file."""
    starts = [element.get(W + "id") for element in root.iter(W + "bookmarkStart")]
    ends = [element.get(W + "id") for element in root.iter(W + "bookmarkEnd")]
    problems = []
    if len(starts) != len(set(starts)):
        problems.append("duplicate bookmarkStart ids")
    if len(ends) != len(set(ends)):
        problems.append("duplicate bookmarkEnd ids")
    if set(starts) != set(ends):
        problems.append("unpaired bookmarks")
    return problems


def para_id_problems(root: etree._Element) -> list[str]:
    """A cloned paragraph keeps its id, and two paragraphs share one."""
    ids = [
        element.get(f"{{{sync_assets.W14_NS}}}paraId")
        for element in root.iter(W + "p")
    ]
    ids = [value for value in ids if value]
    return ["duplicate w14:paraId"] if len(ids) != len(set(ids)) else []


@contextlib.contextmanager
def template_copy(tmp: str):
    """A private copy of the template that the sync step writes to."""
    copy = Path(tmp) / TEMPLATE.name
    shutil.copy(TEMPLATE, copy)
    with patch.object(sync_assets, "TEMPLATE_DOTX", copy):
        yield copy


@contextlib.contextmanager
def workbook_copy(tmp: str):
    """A private copy of the workbook that the sync step writes to."""
    copy = Path(tmp) / WORKBOOK.name
    shutil.copy(WORKBOOK, copy)
    with patch.object(sync_assets, "WORKBOOK", copy):
        yield copy


def downgrade_to_legacy(document: etree._Element) -> None:
    """Roll the shipped template back to the revision the review replaced."""
    body = body_of(document)

    def paragraph(text: str) -> etree._Element:
        return next(p for p in body.findall(W + "p") if text_of(p) == text)

    basis = paragraph(sync_assets.BASIS_HEADING)
    basis_intro = basis.getnext()
    exclusions = paragraph(sync_assets.EXCLUSIONS_HEADING)
    sync_assets.set_paragraph_text(basis, sync_assets.LEGACY_NOTE_HEADING)
    sync_assets.set_paragraph_text(exclusions, sync_assets.LEGACY_EXCLUSIONS_HEADING)

    # Page two used to repeat the customer's duties.
    anchor = sync_assets.last_of_block(exclusions)
    for element in (
        sync_assets.paragraph_text_of(
            exclusions, sync_assets.LEGACY_DUTIES_HEADING, bold=True
        ),
        sync_assets.paragraph_text_of(basis_intro, "Заказчик обеспечивает:"),
        sync_assets.bullet_paragraph("основания под шкафы;"),
        sync_assets.bullet_paragraph("электропитание шкафов;"),
    ):
        anchor.addnext(element)
        anchor = element

    # The readiness block used to have a heading of its own.
    readiness = paragraph(sync_assets.SITE_READINESS_INTRO)
    readiness.addprevious(
        sync_assets.paragraph_text_of(
            readiness, sync_assets.LEGACY_SITE_READINESS_HEADING, bold=True
        )
    )

    # The chart used to stand under a heading and a caption, without its total.
    plan = sync_assets.find_table(body, sync_assets.GANTT_ANCHOR)
    chart = next(
        table for table in body.findall(W + "tbl") if sync_assets.is_gantt_table(table)
    )
    legacy_chart = sync_assets.drop_para_ids(deepcopy(chart))
    legacy_chart.remove(legacy_chart.findall(W + "tr")[-1])
    example = paragraph("Календарный план")
    anchor = plan
    for element in (
        sync_assets.paragraph_text_of(example, sync_assets.LEGACY_GANTT_HEADING),
        sync_assets.paragraph_text_of(example, sync_assets.LEGACY_GANTT_CAPTION),
        legacy_chart,
    ):
        anchor.addnext(element)
        anchor = element

    # The reference pages used to be listed as unnumbered information material.
    appendices = sync_assets.find_table(body, sync_assets.APPENDIX_LIST_ANCHOR)
    row = next(
        row
        for row in appendices.findall(W + "tr")
        if sync_assets.row_label(row) == "Описание ПТК АРКС400"
    )
    sync_assets.set_cell_text(
        row.findall(W + "tc")[-1], sync_assets.LEGACY_INFORMATION_GROUP, numbered=False
    )

    # The stages carried the names of the previous revision.
    for old, new in sync_assets.STAGE_RENAMES:
        for element in body.iter(W + "p"):
            if text_of(element) == new:
                sync_assets.set_paragraph_text(element, old)


def dirty_preview(path: Path, *, rows: int = 20) -> None:
    """Fill the preview the way a run of the macro in Excel does."""
    part = sync_assets.preview_sheet_part()
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read(part))
    data = root.find(X + "sheetData")
    for number in range(2, rows + 1):
        row = next(
            (row for row in data.findall(X + "row") if row.get("r") == str(number)), None
        )
        if row is None:
            row = etree.SubElement(data, X + "row", r=str(number), spans="1:7")
        for letter in "ABCDEF":
            cell = etree.SubElement(row, X + "c", r=f"{letter}{number}", t="inlineStr")
            etree.SubElement(etree.SubElement(cell, X + "is"), X + "t").text = "private data"
    root.find(X + "dimension").set("ref", f"A1:G{rows}")
    sync_assets.replace_zip_part(path, {part: sync_assets.write_xml(root)})


def clear_preview_data(path: Path) -> None:
    """ClearContents on A2:F: the cells and the rows stay, their content goes."""
    part = sync_assets.preview_sheet_part()
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read(part))
    data = root.find(X + "sheetData")
    for row in data.findall(X + "row"):
        if int(row.get("r", "0")) < 2:
            continue
        for cell in row.findall(X + "c"):
            address = cell.get("r", "")
            if sync_assets.PREVIEW_DATA_CELL_RE.fullmatch(address):
                cell.clear()
                cell.set("r", address)
    sync_assets.replace_zip_part(path, {part: sync_assets.write_xml(root)})


class LegacyTemplateMigrationTests(unittest.TestCase):
    def test_legacy_template_is_migrated_without_leftovers(self):
        with TemporaryDirectory() as tmp, template_copy(tmp) as copy:
            document = read_part(copy, "word/document.xml")
            downgrade_to_legacy(document)
            sync_assets.replace_zip_part(
                copy, {"word/document.xml": sync_assets.write_xml(document)}
            )
            # The fixture really is the previous revision.
            legacy_texts = paragraph_texts(body_of(document))
            for legacy in (
                sync_assets.LEGACY_NOTE_HEADING,
                sync_assets.LEGACY_EXCLUSIONS_HEADING,
                sync_assets.LEGACY_DUTIES_HEADING,
                sync_assets.LEGACY_SITE_READINESS_HEADING,
                sync_assets.LEGACY_GANTT_HEADING,
                sync_assets.LEGACY_GANTT_CAPTION,
            ):
                self.assertIn(legacy, legacy_texts)
            self.assertEqual(
                sum(
                    1
                    for table in body_of(document).findall(W + "tbl")
                    if sync_assets.is_gantt_table(table)
                ),
                2,
            )

            sync_assets.patch_template()
            with ZipFile(copy) as archive:
                first = {name: archive.read(name) for name in archive.namelist()}
            migrated = read_part(copy, "word/document.xml")

            # One chart, between the portrait break before it and the landscape
            # one after it: the heading and the caption of the old chart did not
            # stop the scan that clears the space behind the table of stages.
            charts = [
                table for table in body_of(migrated).findall(W + "tbl")
                if sync_assets.is_gantt_table(table)
            ]
            self.assertEqual(len(charts), 1)

            sync_assets.patch_template()
            with ZipFile(copy) as archive:
                second = {name: archive.read(name) for name in archive.namelist()}

        # A second run changes nothing: the migration is complete.
        self.assertEqual(sorted(first), sorted(second))
        self.assertEqual([name for name in first if first[name] != second[name]], [])

        self.assertEqual(schema_problems(migrated), [])
        self.assertEqual(bookmark_problems(migrated), [])
        self.assertEqual(para_id_problems(migrated), [])

        body = body_of(migrated)
        texts = paragraph_texts(body)
        for gone in (
            sync_assets.LEGACY_NOTE_HEADING,
            sync_assets.LEGACY_EXCLUSIONS_HEADING,
            sync_assets.LEGACY_DUTIES_HEADING,
            sync_assets.LEGACY_SITE_READINESS_HEADING,
            sync_assets.LEGACY_GANTT_HEADING,
            sync_assets.LEGACY_GANTT_CAPTION,
            "Заказчик обеспечивает:",
        ):
            self.assertNotIn(gone, texts)
        for once in (
            sync_assets.BASIS_HEADING,
            sync_assets.EXCLUSIONS_HEADING,
            sync_assets.SITE_READINESS_INTRO,
            sync_assets.TRAVEL_NOTE_MOUNTING,
            sync_assets.TRAVEL_NOTE_PNR,
            sync_assets.PARAMS_LEGEND,
        ):
            self.assertEqual(texts.count(once), 1, once)

        # The chart stands where it belongs.
        plan = sync_assets.find_table(body, sync_assets.GANTT_ANCHOR)
        self.assertEqual(body.index(plan) + 2, body.index(charts[0]))
        opening = body[body.index(charts[0]) - 1]
        closing = body[body.index(charts[0]) + 1]
        self.assertFalse(
            sync_assets.is_landscape(opening.find(f"{W}pPr/{W}sectPr"))
        )
        self.assertTrue(
            sync_assets.is_landscape(closing.find(f"{W}pPr/{W}sectPr"))
        )

        # The appendix list names the two reference pages again.
        appendices = sync_assets.find_table(body, sync_assets.APPENDIX_LIST_ANCHOR)
        labels = [sync_assets.row_label(row) for row in appendices.findall(W + "tr")]
        self.assertNotIn(sync_assets.LEGACY_INFORMATION_GROUP, labels)
        self.assertEqual(labels.count("Описание ПТК АРКС400"), 1)
        self.assertEqual(labels.count("О компании «ЭКСАРА»"), 1)

        # The stages carry the current names, in the tables as well.
        shipped = {text_of(p) for p in body_of(read_part(TEMPLATE, "word/document.xml")).iter(W + "p")}
        names = {text_of(p) for p in body.iter(W + "p")}
        for old, new in sync_assets.STAGE_RENAMES:
            self.assertNotIn(old, names)
            if new in shipped:
                self.assertIn(new, names)

    def test_parameter_notes_are_reworded_in_place(self):
        """Editing a constant re-words the note instead of doubling it."""
        stale_wording = {
            sync_assets.TRAVEL_NOTE_MOUNTING: sync_assets.TRAVEL_NOTE_MOUNTING.replace(
                "расходов", "затрат", 1
            ),
            sync_assets.TRAVEL_NOTE_PNR: sync_assets.TRAVEL_NOTE_PNR.replace(
                "расходов", "затрат", 1
            ),
            sync_assets.PARAMS_LEGEND: sync_assets.PARAMS_LEGEND.replace(
                "по проекту", "по объекту"
            ),
        }
        with TemporaryDirectory() as tmp, template_copy(tmp) as copy:
            document = read_part(copy, "word/document.xml")
            body = body_of(document)
            for paragraph in body.findall(W + "p"):
                text = text_of(paragraph)
                if text in stale_wording:
                    sync_assets.set_paragraph_text(paragraph, stale_wording[text])
            # A hand edit that left a second copy of the mounting note behind.
            mounting = sync_assets.find_paragraph(body, sync_assets.MOUNTING_NOTE_ANCHOR)
            mounting.addnext(
                sync_assets.note_paragraph(
                    stale_wording[sync_assets.TRAVEL_NOTE_MOUNTING]
                )
            )
            sync_assets.replace_zip_part(
                copy, {"word/document.xml": sync_assets.write_xml(document)}
            )

            sync_assets.patch_template()
            migrated = read_part(copy, "word/document.xml")

        texts = paragraph_texts(body_of(migrated))
        for current, stale in stale_wording.items():
            self.assertEqual(texts.count(current), 1, current)
            self.assertNotIn(stale, texts)

        # The bracketed choice of each travel note is still its own yellow run.
        yellow = [
            node
            for node in body_of(migrated).iter(W + "highlight")
            if node.get(W + "val") == "yellow"
        ]
        self.assertEqual(len(yellow), 5)


class SplitParametersTests(unittest.TestCase):
    def test_plain_and_bracketed_segments(self):
        self.assertEqual(sync_assets.split_parameters(""), [])
        self.assertEqual(sync_assets.split_parameters("plain"), [("plain", False)])
        self.assertEqual(sync_assets.split_parameters("[a]"), [("[a]", True)])
        self.assertEqual(sync_assets.split_parameters("a[]b"), [("a", False), ("[]", True), ("b", False)])
        self.assertEqual(
            sync_assets.split_parameters("x [a] y [b]."),
            [("x ", False), ("[a]", True), (" y ", False), ("[b]", True), (".", False)],
        )

    def test_nested_and_unbalanced_brackets_fail(self):
        for broken in ("[a [b]]", "[a", "a]", "]a[", "[a]]", "[[a]"):
            with self.subTest(broken), self.assertRaises(ValueError):
                sync_assets.split_parameters(broken)


class PreviewSheetTests(unittest.TestCase):
    def test_cleared_preview_with_a_stale_dimension_is_normalised(self):
        """The documented workflow: run the macro, clear A2:F, synchronise.

        Excel keeps the old dimension and the cleared rows, so the sheet is not
        the `A1:G3` block the step used to expect — and it is empty all the same.
        """
        with TemporaryDirectory() as tmp, workbook_copy(tmp) as book:
            dirty_preview(book)
            clear_preview_data(book)
            sync_assets.patch_preview_sheet()
            part = sync_assets.preview_sheet_part()
            with ZipFile(book) as archive, ZipFile(WORKBOOK) as shipped:
                root = etree.fromstring(archive.read(part))
                canonical = shipped.read(part)

        self.assertEqual(root.find(X + "dimension").get("ref"), "A1:G3")
        data = root.find(X + "sheetData")
        self.assertEqual([row.get("r") for row in data.findall(X + "row")], ["1", "2", "3"])
        for row in data.findall(X + "row"):
            for cell in row.findall(X + "c"):
                if int(row.get("r", "0")) >= 2:
                    self.assertFalse(
                        sync_assets.PREVIEW_DATA_CELL_RE.fullmatch(cell.get("r", "")),
                        cell.get("r"),
                    )
        hints = [
            "".join(cell.itertext())
            for row in data.findall(X + "row")
            for cell in row.findall(X + "c")
            if cell.get("r", "").startswith("G")
        ]
        self.assertEqual(hints, list(sync_assets.PREVIEW_HINTS))
        marker = next(
            column
            for column in root.find(X + "cols").findall(X + "col")
            if column.get("min") == "6" and column.get("max") == "6"
        )
        self.assertEqual(marker.get("hidden"), "1")
        # The normalised sheet is the sheet the repository ships.
        self.assertEqual(sync_assets.write_xml(root), canonical)

    def test_data_below_a_stale_dimension_is_refused(self):
        with TemporaryDirectory() as tmp, workbook_copy(tmp) as book:
            dirty_preview(book)
            before = book.read_bytes()
            with self.assertRaisesRegex(ValueError, "not empty"):
                sync_assets.patch_preview_sheet()
            self.assertEqual(book.read_bytes(), before)

    def test_preview_sheet_and_macro_are_idempotent(self):
        with TemporaryDirectory() as tmp, workbook_copy(tmp) as book:
            before = sync_assets.archive_parts(book)
            sync_assets.patch_preview_sheet()
            sync_assets.embed_macro()
            sync_assets.sanitize_workbook_metadata()
            self.assertEqual(sync_assets.archive_parts(book), before)


class RewordOpeningTests(unittest.TestCase):
    OLD = "Поставка оборудования и выполнение работ по созданию АСУ ТП осуществляется"
    NEW = "Поставка оборудования для создания АСУ ТП осуществляется"

    def _body(self, *runs: etree._Element) -> tuple[etree._Element, etree._Element]:
        body = etree.Element(W + "body")
        paragraph = etree.SubElement(body, W + "p")
        for element in runs:
            paragraph.append(element)
        return body, paragraph

    def test_opening_in_one_run(self):
        body, paragraph = self._body(
            sync_assets.run(self.OLD + " на склад Заказчика по адресу: ____________.")
        )
        sync_assets.reword_opening(body, self.OLD, self.NEW)
        self.assertEqual(
            sync_assets.word_text(paragraph),
            self.NEW + " на склад Заказчика по адресу: ____________.",
        )

    def test_opening_split_across_runs(self):
        tail = sync_assets.run(" на склад Заказчика.")
        properties = etree.SubElement(tail, W + "rPr")
        etree.SubElement(properties, W + "b")
        body, paragraph = self._body(
            sync_assets.run("Поставка оборудования и выполнение "),
            sync_assets.run("работ по созданию АСУ ТП "),
            sync_assets.run("осуществляется"),
            tail,
        )
        sync_assets.reword_opening(body, self.OLD, self.NEW)
        self.assertEqual(
            sync_assets.word_text(paragraph), self.NEW + " на склад Заказчика."
        )
        # The run behind the opening words keeps its own formatting.
        self.assertIsNotNone(tail.find(f"{W}rPr/{W}b"))

    def test_opening_ending_inside_a_later_run(self):
        body, paragraph = self._body(
            sync_assets.run("Поставка оборудования и выполнение работ по созданию АСУ ТП "),
            sync_assets.run("осуществляется на склад Заказчика."),
        )
        sync_assets.reword_opening(body, self.OLD, self.NEW)
        self.assertEqual(
            sync_assets.word_text(paragraph), self.NEW + " на склад Заказчика."
        )
        # A run that now starts with a space says so.
        remaining = paragraph.findall(W + "r")[1].find(W + "t")
        self.assertEqual(remaining.get(sync_assets.XML_SPACE), "preserve")

    def test_leading_whitespace_run_is_preserved(self):
        body, paragraph = self._body(
            sync_assets.run("\u00a0"),
            sync_assets.run(self.OLD + " на склад Заказчика."),
        )
        sync_assets.reword_opening(body, self.OLD, self.NEW)
        self.assertEqual(
            sync_assets.word_text(paragraph), "\u00a0" + self.NEW + " на склад Заказчика."
        )

    def test_missing_and_already_reworded_paragraphs(self):
        body, _ = self._body(
            sync_assets.run("Поставка оборудования и выполнение "),
            sync_assets.run("работ по созданию другой системы"),
        )
        with self.assertRaisesRegex(ValueError, "Could not locate"):
            sync_assets.reword_opening(body, self.OLD, self.NEW)

        body, paragraph = self._body(sync_assets.run(self.NEW + " на склад Заказчика."))
        sync_assets.reword_opening(body, self.OLD, self.NEW)
        self.assertEqual(
            sync_assets.word_text(paragraph), self.NEW + " на склад Заказчика."
        )


class FontPolicyTests(unittest.TestCase):
    @staticmethod
    def _xml(root: str, inner: str) -> etree._Element:
        return etree.fromstring(
            f'<w:{root} xmlns:w="{sync_assets.W_NS}">{inner}</w:{root}>'
        )

    def test_used_numbering_and_the_style_chain_are_raised(self):
        document = self._xml(
            "document",
            "<w:body><w:p><w:pPr><w:pStyle w:val=\"child\"/>"
            '<w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>'
            '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>text</w:t></w:r>'
            "</w:p></w:body>",
        )
        styles = self._xml(
            "styles",
            "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault></w:docDefaults>"
            '<w:style w:type="paragraph" w:styleId="child">'
            '<w:basedOn w:val="parent"/><w:link w:val="childChar"/>'
            '<w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="parent">'
            '<w:link w:val="parentChar"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>'
            '<w:style w:type="character" w:styleId="childChar">'
            '<w:rPr><w:szCs w:val="20"/></w:rPr></w:style>'
            '<w:style w:type="character" w:styleId="parentChar">'
            '<w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="unused">'
            '<w:rPr><w:sz w:val="20"/></w:rPr></w:style>',
        )
        numbering = self._xml(
            "numbering",
            '<w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0">'
            '<w:rPr><w:sz w:val="20"/></w:rPr></w:lvl></w:abstractNum>'
            '<w:abstractNum w:abstractNumId="11"><w:lvl w:ilvl="0">'
            '<w:rPr><w:sz w:val="22"/></w:rPr></w:lvl></w:abstractNum>'
            '<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>'
            '<w:num w:numId="2"><w:abstractNumId w:val="11"/></w:num>',
        )
        sync_assets.apply_font_policy(document, styles, numbering)

        def sizes(element: etree._Element) -> set[str]:
            return {
                size.get(W + "val")
                for tag in ("sz", "szCs")
                for size in element.iter(W + tag)
            }

        self.assertEqual(sizes(document), {"24"})
        self.assertEqual(sizes(styles.find(W + "docDefaults")), {"24"})
        for style_id in ("child", "parent", "childChar", "parentChar"):
            style = next(
                style
                for style in styles.findall(W + "style")
                if style.get(W + "styleId") == style_id
            )
            self.assertEqual(sizes(style), {"24"}, style_id)
        # A style nothing in the document reaches keeps its own size.
        unused = next(
            style
            for style in styles.findall(W + "style")
            if style.get(W + "styleId") == "unused"
        )
        self.assertEqual(sizes(unused), {"20"})

        abstract = {
            element.get(W + "abstractNumId"): element
            for element in numbering.findall(W + "abstractNum")
        }
        self.assertEqual(sizes(abstract["10"]), {"24"})
        self.assertEqual(sizes(abstract["11"]), {"22"})

    def test_shipped_numbering_follows_the_policy(self):
        with TemporaryDirectory() as tmp, template_copy(tmp) as copy:
            sync_assets.patch_template()
            document = read_part(copy, "word/document.xml")
            numbering = read_part(copy, "word/numbering.xml")

        used_numbers = {number.get(W + "val") for number in document.iter(W + "numId")}
        used_abstract = {
            number.find(W + "abstractNumId").get(W + "val")
            for number in numbering.findall(W + "num")
            if number.get(W + "numId") in used_numbers
        }
        self.assertTrue(used_abstract)
        retired = {"20", "22"}
        untouched = []
        for abstract in numbering.findall(W + "abstractNum"):
            sizes = {
                size.get(W + "val")
                for tag in ("sz", "szCs")
                for size in abstract.iter(W + tag)
            }
            if abstract.get(W + "abstractNumId") in used_abstract:
                self.assertEqual(sizes & retired, set())
            elif sizes & retired:
                untouched.append(abstract.get(W + "abstractNumId"))
        # The definitions no list of the document references keep their size.
        self.assertTrue(untouched)


class CheckModeTests(unittest.TestCase):
    def _run(self, *argv: str) -> tuple[int, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = sync_assets.main(["--check", *argv])
        return code, err.getvalue()

    def test_each_asset_can_be_checked_on_its_own(self):
        for flag in ("--only-template", "--only-workbook"):
            code, err = self._run(flag)
            self.assertEqual(code, 0, err)

    def test_the_two_only_flags_exclude_each_other(self):
        with self.assertRaises(SystemExit) as caught, contextlib.redirect_stderr(io.StringIO()):
            sync_assets.main(["--check", "--only-template", "--only-workbook"])
        self.assertEqual(caught.exception.code, 2)

    def test_synchronised_repository_passes(self):
        code, err = self._run()
        self.assertEqual(code, 0, err)

    def test_edited_template_is_reported_and_left_alone(self):
        with TemporaryDirectory() as tmp, template_copy(tmp) as copy:
            document = read_part(copy, "word/document.xml")
            paragraph = sync_assets.find_paragraph(
                body_of(document), sync_assets.WARRANTY_ANCHOR
            )
            # One character of a wording the sync step owns.
            sync_assets.set_paragraph_text(
                paragraph, sync_assets.WARRANTY.replace("24 месяца", "25 месяца")
            )
            sync_assets.replace_zip_part(
                copy, {"word/document.xml": sync_assets.write_xml(document)}
            )
            before = copy.read_bytes()
            code, err = self._run()
            self.assertEqual(code, 1, err)
            self.assertIn(TEMPLATE.name, err)
            self.assertIn("word/document.xml", err)
            self.assertEqual(copy.read_bytes(), before)

    def test_edited_vba_module_is_reported_and_workbook_left_alone(self):
        with TemporaryDirectory() as tmp:
            module = Path(tmp) / "Module1.bas"
            module.write_text(
                (ROOT / "Module1.bas").read_text(encoding="utf-8") + "\n' drift\n",
                encoding="utf-8",
            )
            before = WORKBOOK.read_bytes()
            with patch.object(sync_assets, "VBA_MODULE", module):
                code, err = self._run()
            self.assertEqual(code, 1, err)
            self.assertIn(WORKBOOK.name, err)
            self.assertIn("xl/vbaProject.bin", err)
            self.assertEqual(WORKBOOK.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
