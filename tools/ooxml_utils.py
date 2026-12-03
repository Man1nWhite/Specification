"""Reusable OOXML/Word helpers: XML parsing, runs, bookmarks and ZIP parts.

The functions here know nothing about the commercial wording of the TKP; they
are the DOM plumbing shared by the template synchroniser and its tests.
"""

from __future__ import annotations

import os
from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


W = f"{{{W_NS}}}"


NS = {"w": W_NS}


# CT_* child order, so that generated properties stay schema-valid for Word.
RPR_ORDER = (
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
)


PPR_ORDER = (
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
)


TCPR_ORDER = (
    "cnfStyle",
    "tcW",
    "gridSpan",
    "hMerge",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "tcFitText",
    "vAlign",
    "hideMark",
    "headers",
    "cellIns",
    "cellDel",
    "cellMerge",
    "tcPrChange",
)


W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def replace_zip_part(
    path: Path,
    parts: dict[str, bytes],
    *,
    remove_members: set[str] | None = None,
) -> None:
    """Replace just the requested members; preserve the other ZIP entries.

    A key that is not in the archive yet is written as a new member (unless it
    is also listed in `remove_members`, where removal wins). This keeps the
    helper usable for parts a template may legitimately lack, such as a header
    that only some revisions carry.
    """
    remove_members = remove_members or set()
    mode = path.stat().st_mode & 0o777
    with NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        with ZipFile(path) as old, ZipFile(temp_path, "w", ZIP_DEFLATED) as new:
            written = set()
            for info in old.infolist():
                if info.filename in remove_members:
                    continue
                new.writestr(info, parts.get(info.filename, old.read(info.filename)))
                written.add(info.filename)
            for name, data in parts.items():
                if name in written or name in remove_members:
                    continue
                new.writestr(name, data)
                written.add(name)
        os.replace(temp_path, path)
        os.chmod(path, mode)
    finally:
        temp_path.unlink(missing_ok=True)


def write_xml(element: etree._Element) -> bytes:
    return etree.tostring(element, encoding="UTF-8", xml_declaration=True, standalone=True)


def word_text(element: etree._Element) -> str:
    return "".join(t.text or "" for t in element.findall(".//w:t", NS))


def bookmark(name: str, bookmark_id: int) -> tuple[etree._Element, etree._Element]:
    start = etree.Element(W + "bookmarkStart", {W + "id": str(bookmark_id), W + "name": name})
    end = etree.Element(W + "bookmarkEnd", {W + "id": str(bookmark_id)})
    return start, end


def run(text: str, example: etree._Element | None = None) -> etree._Element:
    result = etree.Element(W + "r")
    if example is not None:
        props = example.find(W + "rPr")
        if props is not None:
            result.append(deepcopy(props))
    value = etree.SubElement(result, W + "t")
    if text.startswith(" ") or text.endswith(" "):
        value.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    value.text = text
    return result


def split_parameters(text: str) -> list[tuple[str, bool]]:
    """Split `text` into plain and yellow (parameter) segments.

    The template marks the values a sender fills in per project with square
    brackets, and the sync step colours them yellow so they cannot be missed:
    «[~380 В (3ф)]» is a parameter, «~220 В» is not. Brackets nest nowhere, so a
    single pass is enough; an unbalanced bracket fails the build instead of
    shipping a half-marked document.
    """
    segments: list[tuple[str, bool]] = []
    depth = 0
    current = ""
    for char in text:
        if char == "[":
            if depth:
                raise ValueError(f"Nested template parameter in {text!r}")
            if current:
                segments.append((current, False))
            current = char
            depth += 1
            continue
        if char == "]":
            if not depth:
                raise ValueError(f"Unbalanced template parameter in {text!r}")
            current += char
            segments.append((current, True))
            current = ""
            depth -= 1
            continue
        current += char
    if depth:
        raise ValueError(f"Unbalanced template parameter in {text!r}")
    if current:
        segments.append((current, False))
    return segments


def parameter_run(text: str, example: etree._Element | None) -> etree._Element:
    """A run for a {[...]} segment: the brackets stay, the segment is yellow."""
    result = run(text, example)
    properties = result.find(W + "rPr")
    if properties is None:
        properties = etree.Element(W + "rPr")
        result.insert(0, properties)
    if properties.find(W + "highlight") is None:
        highlight = etree.Element(W + "highlight")
        highlight.set(W + "val", "yellow")
        insert_in_order(properties, highlight, RPR_ORDER)
    return result


def append_parameter_runs(
    paragraph: etree._Element,
    text: str,
    example: etree._Element | None,
) -> None:
    """Write `text` into `paragraph`; {[...]} segments come out yellow."""
    for segment, is_parameter in split_parameters(text):
        if is_parameter:
            paragraph.append(parameter_run(segment, example))
        else:
            paragraph.append(run(segment, example))


def remove_bookmark(root: etree._Element, name: str) -> None:
    """Remove the bookmark `name` together with the end that closes it.

    An earlier revision of the template reused bookmark ids: the «Spec_Table»
    bookmark shared its id with a `_Toc` entry, so removing every end with that
    id tore the ends off the other bookmarks as well. The start is paired with
    its own end by their order in the part, which keeps the rest untouched.
    """
    starts = root.xpath(".//w:bookmarkStart[@w:name=$name]", namespaces=NS, name=name)
    if len(starts) != 1:
        raise ValueError(f"Expected one bookmark {name!r}, found {len(starts)}")
    start = starts[0]
    bm_id = start.get(W + "id")
    same_id_starts = root.xpath(".//w:bookmarkStart[@w:id=$id]", namespaces=NS, id=bm_id)
    ends = root.xpath(".//w:bookmarkEnd[@w:id=$id]", namespaces=NS, id=bm_id)
    position = same_id_starts.index(start)
    if ends:
        end = ends[position] if position < len(ends) else ends[-1]
        if end.getparent() is not None:
            end.getparent().remove(end)
    if start.getparent() is not None:
        start.getparent().remove(start)


def xml_root(element: etree._Element) -> etree._Element:
    """The root of the part `element` belongs to."""
    node = element
    while node.getparent() is not None:
        node = node.getparent()
    return node


def free_bookmark_id(root: etree._Element) -> int:
    """An id no bookmark of `root` uses yet.

    The ids are hard-coded numbers in older revisions of this step, and the
    document already uses some of them for its own `_Hlk` and `_Toc` bookmarks:
    the same id twice makes Word repair the file, so every created bookmark asks
    for a free one first.
    """
    used = set()
    for tag in ("bookmarkStart", "bookmarkEnd"):
        for element in root.iter(W + tag):
            value = element.get(W + "id")
            if value is not None and value.isdigit():
                used.add(int(value))
    return max(used, default=0) + 1


def drop_unpaired_bookmarks(root: etree._Element) -> int:
    """Remove bookmark starts that no end closes.

    The template of the previous revision reused bookmark ids, so removing one
    bookmark could take the end of another with it. A start without its end is
    an invalid part, which Word offers to repair: the start goes instead.
    """
    ends = {end.get(W + "id") for end in root.iter(W + "bookmarkEnd")}
    dropped = 0
    for start in list(root.iter(W + "bookmarkStart")):
        if start.get(W + "id") in ends:
            continue
        if start.getparent() is not None:
            start.getparent().remove(start)
        dropped += 1
    return dropped


def add_empty_bookmark(paragraph: etree._Element, name: str, number: int) -> None:
    start, end = bookmark(name, number)
    paragraph.extend((start, end))


def insert_in_order(parent: etree._Element, child: etree._Element, order: tuple[str, ...]) -> etree._Element:
    """Insert `child` into `parent` where the OOXML content model expects it."""
    name = etree.QName(child).localname
    position = len(parent)
    for index, existing in enumerate(parent):
        existing_name = etree.QName(existing).localname
        if existing_name in order and order.index(existing_name) > order.index(name):
            position = index
            break
    parent.insert(position, child)
    return child


def drop_para_ids(element: etree._Element) -> etree._Element:
    """Drop w14:paraId/w14:textId from a clone so paragraph ids stay unique."""
    for node in element.iter():
        for attribute in (f"{{{W14_NS}}}paraId", f"{{{W14_NS}}}textId"):
            node.attrib.pop(attribute, None)
    return element


def arial_rpr(bold: bool = False) -> etree._Element:
    """Run properties in the house face: Arial, optionally bold."""
    rpr = etree.Element(W + "rPr")
    fonts = etree.SubElement(rpr, W + "rFonts")
    fonts.set(W + "ascii", "Arial")
    fonts.set(W + "hAnsi", "Arial")
    fonts.set(W + "cs", "Arial")
    if bold:
        etree.SubElement(rpr, W + "b")
    return rpr


def styled_run(text: str, *, bold: bool = False) -> etree._Element:
    result = etree.Element(W + "r")
    result.append(arial_rpr(bold))
    value = etree.SubElement(result, W + "t")
    if text != text.strip():
        value.set(XML_SPACE, "preserve")
    value.text = text
    return result


def paragraph_text_of(example: etree._Element, text: str, *, bold: bool = False) -> etree._Element:
    """Copy the paragraph formatting of `example` and give it one run of `text`."""
    paragraph = drop_para_ids(deepcopy(example))
    model = paragraph.find(W + "r")
    for child in list(paragraph):
        if child.tag != W + "pPr":
            paragraph.remove(child)
    properties = paragraph.find(W + "pPr")
    if properties is not None:
        mark = properties.find(W + "rPr")
        if mark is None and bold:
            mark = insert_in_order(properties, etree.Element(W + "rPr"), PPR_ORDER)
        if mark is not None and bold and mark.find(W + "b") is None:
            insert_in_order(mark, etree.Element(W + "b"), RPR_ORDER)
    new_run = run(text, model)
    if bold:
        rpr = new_run.find(W + "rPr")
        if rpr is None:
            rpr = etree.Element(W + "rPr")
            new_run.insert(0, rpr)
        if rpr.find(W + "b") is None:
            insert_in_order(rpr, etree.Element(W + "b"), RPR_ORDER)
    paragraph.append(new_run)
    return paragraph


def set_paragraph_text(paragraph: etree._Element, text: str) -> None:
    """Rewrite the runs of `paragraph`, keeping its formatting.

    Segments in square brackets come out yellow: they are template parameters the
    sender fills in per project.
    """
    model = paragraph.find(W + "r")
    for child in list(paragraph):
        if child.tag != W + "pPr":
            paragraph.remove(child)
    append_parameter_runs(paragraph, text, model)


def set_cell_text(
    cell: etree._Element,
    text: str,
    *,
    bold: bool = False,
    numbered: bool = True,
    align: str | None = None,
) -> None:
    """Replace a table cell's content with one paragraph holding `text`."""
    paragraphs = cell.findall(W + "p")
    for extra in paragraphs[1:]:
        cell.remove(extra)
    paragraph = paragraphs[0]
    drop_para_ids(paragraph)
    model = paragraph.find(W + "r")
    for child in list(paragraph):
        if child.tag != W + "pPr":
            paragraph.remove(child)
    properties = paragraph.find(W + "pPr")
    if properties is None:
        properties = etree.Element(W + "pPr")
        paragraph.insert(0, properties)
    if not numbered:
        numbering = properties.find(W + "numPr")
        if numbering is not None:
            properties.remove(numbering)
    if align is not None:
        justification = properties.find(W + "jc")
        if justification is None:
            justification = insert_in_order(properties, etree.Element(W + "jc"), PPR_ORDER)
        justification.set(W + "val", align)
    mark = properties.find(W + "rPr")
    if mark is None and bold:
        mark = insert_in_order(properties, etree.Element(W + "rPr"), PPR_ORDER)
    if mark is not None and bold and mark.find(W + "b") is None:
        insert_in_order(mark, etree.Element(W + "b"), RPR_ORDER)
    if not text:
        # An empty cell keeps its paragraph mark and nothing else: a run with an
        # empty «w:t» would be serialised differently on the next round trip.
        return
    if model is None:
        # The numbered column of these tables holds no run to copy the face
        # from, so the text falls back to the house formatting.
        paragraph.append(styled_run(text, bold=bold))
        return
    new_run = run(text, model)
    if bold:
        rpr = new_run.find(W + "rPr")
        if rpr is None:
            rpr = etree.Element(W + "rPr")
            new_run.insert(0, rpr)
        if rpr.find(W + "b") is None:
            insert_in_order(rpr, etree.Element(W + "b"), RPR_ORDER)
    paragraph.append(new_run)
