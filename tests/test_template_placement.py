"""Placement of the Appendix 3 table at the Spec_Table bookmark.

The template marks the place with a bookmark inside an empty paragraph, and a
run of `generate_tkp.py` replaces that paragraph with the table. A template of
a different shape has to be handled just as carefully: the table goes where the
bookmark is, the bookmark survives the move, and nothing else is thrown away.
"""

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from generate_tkp import (
    TemplateError,
    find_default_template,
    find_default_workbook,
    populate_spec_table,
)

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _bookmark(paragraph, name: str, bookmark_id: int, text: str = ""):
    """A bookmark around `text` (or nothing) inside `paragraph`."""
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), name)
    paragraph._p.append(start)
    if text:
        paragraph.add_run(text)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    paragraph._p.append(end)
    return start


def _body(document):
    body = document.element.find(f".//{W}body")
    assert body is not None
    return body


def _spec_table(document):
    """The one table whose header row is the specification header."""
    for table in document.tables:
        if table.rows[0].cells[0].text.strip() == "№ п/п":
            return table
    raise AssertionError("No specification table")


class SpecTablePlacementTests(unittest.TestCase):
    def _document(self):
        document = docx.Document()
        return document

    def test_an_anchor_paragraph_without_content_is_replaced(self):
        document = self._document()
        body = _body(document)
        anchor = document.add_paragraph("")
        _bookmark(anchor, "Spec_Table", 7)
        before = len(list(body))
        position = list(body).index(anchor._p)

        populate_spec_table(document, [])

        self.assertEqual(len(list(body)), before)  # one paragraph out, one table in
        self.assertEqual(body[position].tag, f"{W}tbl")
        self.assertEqual(_body_tables(body), [_spec_table(document)._tbl])

    def test_an_anchor_paragraph_with_text_keeps_its_text(self):
        """The paragraph describes the place: the table follows it instead."""
        document = self._document()
        body = _body(document)
        anchor = document.add_paragraph("")
        _bookmark(anchor, "Spec_Table", 7, "Спецификация оборудования")
        before = len(list(body))

        populate_spec_table(document, [])

        self.assertEqual(len(list(body)), before + 1)
        self.assertEqual(anchor.text, "Спецификация оборудования")
        following = body[list(body).index(anchor._p) + 1]
        self.assertEqual(following.tag, f"{W}tbl")

    def test_another_bookmark_in_the_anchor_paragraph_survives(self):
        document = self._document()
        body = _body(document)
        anchor = document.add_paragraph("")
        _bookmark(anchor, "Spec_Table", 7)
        _bookmark(anchor, "_Toc123", 8)

        populate_spec_table(document, [])

        names = [el.get(f"{W}name") for el in document.element.iter(f"{W}bookmarkStart")]
        self.assertIn("_Toc123", names)
        self.assertEqual(names.count("Spec_Table"), 1)
        self.assertEqual(
            len([el for el in document.element.iter(f"{W}bookmarkEnd") if el.get(f"{W}id") == "8"]),
            1,
        )
        # The anchor paragraph stays because it holds that other bookmark.
        self.assertIs(anchor._p.getparent(), body)
        self.assertEqual(anchor._p.getnext().tag, f"{W}tbl")

    def test_the_anchor_paragraph_may_hold_its_own_formatting(self):
        """A page break or a style in the anchor does not keep the paragraph alive."""
        document = self._document()
        body = _body(document)
        anchor = document.add_paragraph("")
        anchor.paragraph_format.page_break_before = True
        _bookmark(anchor, "Spec_Table", 7)

        populate_spec_table(document, [])

        self.assertIsNone(anchor._p.getparent())
        self.assertIn(f"{W}tbl", [child.tag for child in body])

    def test_two_spec_table_bookmarks_are_refused(self):
        document = self._document()
        _bookmark(document.add_paragraph(""), "Spec_Table", 7)
        _bookmark(document.add_paragraph(""), "Spec_Table", 8)
        with self.assertRaisesRegex(TemplateError, "несколько"):
            populate_spec_table(document, [])

    def test_a_missing_bookmark_is_refused(self):
        document = self._document()
        document.add_paragraph("Приложение 3")
        with self.assertRaisesRegex(TemplateError, "нет закладки Spec_Table"):
            populate_spec_table(document, [])

    def test_a_bookmark_inside_a_table_is_placed_after_that_table(self):
        """A bookmark in a cell still names a place: after the table that holds it."""
        document = self._document()
        holder = document.add_table(rows=1, cols=1)
        _bookmark(holder.rows[0].cells[0].paragraphs[0], "Spec_Table", 7)
        body = _body(document)

        populate_spec_table(document, [])

        holder_element = holder._tbl
        placed = body[list(body).index(holder_element) + 1]
        self.assertEqual(placed.tag, f"{W}tbl")
        names = [el.get(f"{W}name") for el in document.element.iter(f"{W}bookmarkStart")]
        self.assertEqual(names.count("Spec_Table"), 1)
        self.assertIn("Spec_Table", [el.get(f"{W}name") for el in placed.iter(f"{W}bookmarkStart")])

    def test_a_bookmark_outside_the_body_is_refused(self):
        """A malformed document whose bookmark is not inside the body at all."""
        document = self._document()
        document_element = document.element
        body = _body(document)
        stray = OxmlElement("w:bookmarkStart")
        stray.set(qn("w:id"), "7")
        stray.set(qn("w:name"), "Spec_Table")
        document_element.insert(list(document_element).index(body) + 1, stray)
        with self.assertRaisesRegex(TemplateError, "вне документа"):
            populate_spec_table(document, [])


def _body_tables(body):
    return [child for child in body if child.tag == f"{W}tbl"]


class DefaultAssetTests(unittest.TestCase):
    def test_missing_default_template_is_reported(self):
        with TemporaryDirectory() as tmp, self.assertRaises(FileNotFoundError):
            find_default_template(Path(tmp))

    def test_missing_default_workbook_is_reported(self):
        with TemporaryDirectory() as tmp, self.assertRaises(FileNotFoundError):
            find_default_workbook(Path(tmp))

    def test_the_shipped_assets_are_found(self):
        root = Path(__file__).resolve().parents[1]
        self.assertEqual(find_default_template(root).name, "ТКП_шаблон.dotx")
        self.assertEqual(find_default_workbook(root).name, "Gen_TKP.xlsm")


if __name__ == "__main__":
    unittest.main()
