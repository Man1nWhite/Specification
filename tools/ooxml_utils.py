"""Low-level OOXML helpers shared by the template/content builders.

Namespace constants, a hardened XML parser, and generic WordprocessingML /
SpreadsheetML manipulation (bookmarks, runs, paragraphs, tables, section
properties, ZIP part replacement). Nothing here knows the ТКП prose; the
document-specific builders live in template_content.py.
"""

from __future__ import annotations

import os
from copy import deepcopy
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

ROOT = Path(__file__).resolve().parents[1]


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


X_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


DC_NS = "http://purl.org/dc/elements/1.1/"


CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"


VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


W = f"{{{W_NS}}}"


X = f"{{{X_NS}}}"


NS = {"w": W_NS}


XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


HOUSE_SIZE = "24"


RETIRED_SIZES = frozenset({"20", "22"})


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


GROUP_ROW_FILL = "D9D9D9"


TERMS_COLUMN_TWIPS = ("2200", "7700")


TERMS_COLUMN_PCT = ("1111", "3889")


BAR_FILL = "0640A5"


HEAD_FILL = "C00000"


GRID_LINE = "BFBFBF"


GANTT_LABEL_TWIPS = 4949


GANTT_WEEK_TWIPS = 275


GANTT_SCALE_SIZE = "16"


GANTT_SECTION_TYPE = "nextPage"


def replace_zip_part(
    path: Path,
    parts: dict[str, bytes],
    *,
    remove_members: set[str] | None = None,
) -> None:
    """Replace just the requested members; preserve the other ZIP entries.

    Every member named in `parts` must already exist in the archive: appending an
    unreferenced part without registering it in ``[Content_Types].xml`` and the
    ``.rels`` would leave an orphan entry, not a valid Word/Excel part, so an
    unknown name raises ``KeyError`` and the archive is left untouched. A member
    named in `remove_members` is dropped (a no-op when it is absent).
    """
    remove_members = remove_members or set()
    mode = path.stat().st_mode & 0o777
    with NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        with ZipFile(path) as old, ZipFile(temp_path, "w", ZIP_DEFLATED) as new:
            unknown = set(parts) - set(old.namelist())
            if unknown:
                raise KeyError(f"{path.name} has no ZIP member(s): {', '.join(sorted(unknown))}")
            for info in old.infolist():
                if info.filename in remove_members:
                    continue
                new.writestr(info, parts.get(info.filename, old.read(info.filename)))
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
            raw = element.get(W + "id")
            # OOXML bookmark ids are unsigned decimal integers; skip anything
            # else without a per-iteration try/except (PERF203).
            if raw is not None and raw.isdecimal():
                used.add(int(raw))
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


def bullet_paragraph(text: str) -> etree._Element:
    """A bulleted list item in the house style (Arial, blue square bullet)."""
    paragraph = etree.Element(W + "p")
    properties = etree.SubElement(paragraph, W + "pPr")
    style = etree.SubElement(properties, W + "pStyle")
    style.set(W + "val", "afb")
    numbering = etree.SubElement(properties, W + "numPr")
    level = etree.SubElement(numbering, W + "ilvl")
    level.set(W + "val", "0")
    number = etree.SubElement(numbering, W + "numId")
    number.set(W + "val", "7")
    indent = etree.SubElement(properties, W + "ind")
    indent.set(W + "left", "0")
    alignment = etree.SubElement(properties, W + "jc")
    alignment.set(W + "val", "both")
    properties.append(arial_rpr())
    template_run = etree.Element(W + "r")
    template_run.append(arial_rpr())
    append_parameter_runs(paragraph, text, template_run)
    return paragraph


def note_paragraph(text: str) -> etree._Element:
    """A plain note under a table or list, in the style of the mounting note.

    Square-bracketed segments come out yellow: they are the template parameters
    the sender fills in per project.
    """
    paragraph = etree.Element(W + "p")
    properties = etree.SubElement(paragraph, W + "pPr")
    spacing = etree.SubElement(properties, W + "spacing")
    spacing.set(W + "before", "120")
    spacing.set(W + "after", "160")
    spacing.set(W + "line", "259")
    spacing.set(W + "lineRule", "auto")
    justification = etree.SubElement(properties, W + "jc")
    justification.set(W + "val", "both")
    properties.append(arial_rpr())
    template_run = etree.Element(W + "r")
    template_run.append(arial_rpr())
    append_parameter_runs(paragraph, text, template_run)
    return paragraph


def is_plain_paragraph(paragraph: etree._Element) -> bool:
    """An ordinary paragraph: no bullet, so it cannot be a section heading.

    Every section heading of the page with the offer parameters is a bullet
    itself, which is what tells it from the introduction of its own block.
    """
    return paragraph.find(f"{W}pPr/{W}numPr") is None


def is_item_bullet(paragraph: etree._Element) -> bool:
    """A list item of the page-two blocks: bulleted, and not a bold heading."""
    if paragraph.find(f"{W}pPr/{W}numPr") is None:
        return False
    return paragraph.find(f"{W}pPr/{W}rPr/{W}b") is None


def block_intro(heading: etree._Element) -> etree._Element | None:
    """The introduction paragraph of the block `heading` opens, if there is one."""
    intro = heading.getnext()
    if intro is None or intro.tag != W + "p" or not is_plain_paragraph(intro):
        return None
    return intro


def block_items(heading: etree._Element) -> list[etree._Element]:
    """The bullets of a block: directly under its heading, or under its intro."""
    first = heading.getnext()
    if first is None or first.tag != W + "p":
        return []
    if is_item_bullet(first):
        start = first
    elif is_plain_paragraph(first):
        start = first.getnext()
    else:
        return []
    items = []
    sibling = start
    while sibling is not None and sibling.tag == W + "p" and is_item_bullet(sibling):
        items.append(sibling)
        sibling = sibling.getnext()
    return items


def last_of_block(heading: etree._Element) -> etree._Element:
    """Where the next block has to be attached: after the last item of this one."""
    items = block_items(heading)
    if items:
        return items[-1]
    return block_intro(heading) or heading


def sync_list_block(
    heading: etree._Element,
    intro_text: str,
    items: tuple[str, ...],
    intro_example: etree._Element,
) -> None:
    """Bring the introduction and the bullets of `heading`'s block up to date.

    Unlike the steps that only add what is missing, this one owns its block: the
    wording in the constants wins, extra bullets go and missing ones arrive. An
    empty `intro_text` means the bullets open the block on their own, which is
    how «Не входит в объём предложения» reads.
    """
    intro = block_intro(heading)
    if not intro_text:
        if intro is not None:
            intro.getparent().remove(intro)
            intro = None
    elif intro is None:
        intro = paragraph_text_of(intro_example, intro_text)
        heading.addnext(intro)
    elif word_text(intro).strip() != intro_text:
        set_paragraph_text(intro, intro_text)
    current = block_items(heading)
    for paragraph, text in zip(current, items, strict=False):
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for extra in current[len(items) :]:
        extra.getparent().remove(extra)
    kept = current[: len(items)]
    anchor = kept[-1] if kept else (intro if intro is not None else heading)
    for text in items[len(kept) :]:
        bullet = bullet_paragraph(text)
        anchor.addnext(bullet)
        anchor = bullet


def section_heading(body: etree._Element, heading: str, legacy: str | None = None) -> etree._Element | None:
    """Find a page-two section heading, renaming an earlier wording of it."""
    for paragraph in body.findall(W + "p"):
        text = word_text(paragraph).strip()
        if text == heading:
            return paragraph
        if legacy is not None and text == legacy:
            set_paragraph_text(paragraph, heading)
            return paragraph
    return None


def find_paragraph(body: etree._Element, needle: str, *, exact: bool = False) -> etree._Element:
    """Return the first body-level paragraph holding `needle`."""
    for paragraph in body.findall(W + "p"):
        text = word_text(paragraph).strip()
        matches = (text == needle) if exact else text.startswith(needle)
        if matches:
            return paragraph
    raise ValueError(f"Could not locate the paragraph {needle!r}")


def has_paragraph(body: etree._Element, needle: str) -> bool:
    return any(needle in word_text(p) for p in body.findall(W + "p"))


def find_table(body: etree._Element, needle: str) -> etree._Element:
    for table in body.findall(W + "tbl"):
        if needle in word_text(table):
            return table
    raise ValueError(f"Could not locate the table containing {needle!r}")


def row_label(row: etree._Element) -> str:
    """The text of the last cell of a table row (its description column)."""
    cells = row.findall(W + "tc")
    return word_text(cells[-1]).strip() if cells else ""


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


def item_row(example: etree._Element, text: str) -> etree._Element:
    """A numbered data row cloned from `example`, describing `text`."""
    row = drop_para_ids(deepcopy(example))
    set_cell_text(row.findall(W + "tc")[-1], text)
    return row


def group_row(example: etree._Element, text: str) -> etree._Element:
    """A full-width, bold, shaded row that titles a block of table rows."""
    row = drop_para_ids(deepcopy(example))
    cells = row.findall(W + "tc")
    label, description = cells[0], cells[-1]
    row.remove(description)
    properties = label.find(W + "tcPr")
    for old in properties.findall(W + "tcW"):
        properties.remove(old)
    width = etree.Element(W + "tcW")
    width.set(W + "w", "5000")
    width.set(W + "type", "pct")
    insert_in_order(properties, width, TCPR_ORDER)
    span = etree.Element(W + "gridSpan")
    span.set(W + "val", str(len(cells)))
    insert_in_order(properties, span, TCPR_ORDER)
    shading = etree.Element(W + "shd")
    shading.set(W + "val", "clear")
    shading.set(W + "color", "auto")
    shading.set(W + "fill", GROUP_ROW_FILL)
    insert_in_order(properties, shading, TCPR_ORDER)
    set_cell_text(label, text, bold=True, numbered=False, align="left")
    return row


def field_runs(instruction: str, cached: str, example: etree._Element | None) -> list[etree._Element]:
    """The runs of a Word field with `instruction` and the `cached` result."""

    def holder(child: etree._Element) -> etree._Element:
        result = etree.Element(W + "r")
        if example is not None:
            properties = example.find(W + "rPr")
            if properties is not None:
                result.append(deepcopy(properties))
        result.append(child)
        return result

    begin = etree.Element(W + "fldChar")
    begin.set(W + "fldCharType", "begin")
    # Word refreshes a dirty field when it repaginates, which is what keeps the
    # running header in step with the «Номер» row of the first page.
    begin.set(W + "dirty", "true")
    instruction_text = etree.Element(W + "instrText")
    instruction_text.set(XML_SPACE, "preserve")
    instruction_text.text = instruction
    separate = etree.Element(W + "fldChar")
    separate.set(W + "fldCharType", "separate")
    end = etree.Element(W + "fldChar")
    end.set(W + "fldCharType", "end")
    return [
        holder(begin),
        holder(instruction_text),
        holder(separate),
        run(cached, example),
        holder(end),
    ]


def reword_opening(body: etree._Element, old: str, new: str) -> None:
    """Replace the opening words of a paragraph, keeping its remaining runs.

    Word often splits the opening sentence across several <w:r><w:t> nodes after
    a manual edit, so the match consumes characters across the leading text nodes
    until len(old) characters are matched: the first matched node takes the new
    wording, the consumed prefix is trimmed from the following nodes, and the
    trailing runs (with their non-breaking spaces and formatting) survive.

    ``find_paragraph`` matches on the stripped text, so a paragraph may begin with
    whitespace that is not part of `old`; that leading whitespace is preserved,
    not consumed. Every consumed slice is verified against `old`, so a paragraph
    whose runs do not actually spell `old` fails loudly instead of being trimmed
    blindly and left with a stray fragment of the old wording.
    """
    if has_paragraph(body, new):
        return
    paragraph = find_paragraph(body, old)
    consumed = 0
    replaced = False
    for value in paragraph.iter(W + "t"):
        if consumed >= len(old):
            break
        text = value.text or ""
        if not text:
            continue
        # Leading whitespace ahead of the opening words is kept verbatim.
        lead = 0
        if not replaced:
            lead = len(text) - len(text.lstrip())
            if lead == len(text):
                continue
        take = min(len(text) - lead, len(old) - consumed)
        if take == 0:
            continue
        if text[lead : lead + take] != old[consumed : consumed + take]:
            raise ValueError(f"Could not reword the paragraph starting with {old!r}")
        value.text = text[:lead] + (new if not replaced else "") + text[lead + take :]
        replaced = True
        consumed += take
        if value.text != value.text.strip():
            value.set(XML_SPACE, "preserve")
    if consumed < len(old):
        raise ValueError(f"Could not reword the paragraph starting with {old!r}")


def is_appendix_label(paragraph: etree._Element) -> bool:
    """A «Приложение N» label: its number is a SEQ field, not typed in."""
    return any("SEQ App" in (instruction.text or "") for instruction in paragraph.iter(W + "instrText"))


def appendix_number(body: etree._Element, target: etree._Element) -> str:
    """The number an appendix label at `target`'s place in the document shows."""
    position = body.index(target)
    before = sum(
        1 for paragraph in body.findall(W + "p") if is_appendix_label(paragraph) and body.index(paragraph) < position
    )
    return str(before + 1)


def cached_appendix_number(label: etree._Element) -> etree._Element:
    """The «w:t» of the label that holds the number until Word recalculates it."""
    return list(label.iter(W + "t"))[-1]


def appendix_label(example: etree._Element, number: str) -> etree._Element:
    """A copy of the label `example`, showing `number` as the cached result."""
    label = drop_para_ids(deepcopy(example))
    for marker in label.iter(W + "lastRenderedPageBreak"):
        marker.getparent().remove(marker)
    cached_appendix_number(label).text = number
    return label


def notes_after(anchor: etree._Element, prefix: str) -> list[etree._Element]:
    """The paragraphs starting with `prefix` in the block right after `anchor`.

    The scan walks the following siblings, skips blank spacers and stops at the
    first paragraph of other prose or at the next table, so it collects the note
    (and any accidental duplicate of it) without reaching into the next block.
    """
    found: list[etree._Element] = []
    sibling = anchor.getnext()
    while sibling is not None and sibling.tag == W + "p":
        text = word_text(sibling).strip()
        if text.startswith(prefix):
            found.append(sibling)
        elif text:
            break
        sibling = sibling.getnext()
    return found


def sync_note_after(anchor: etree._Element, prefix: str, text: str) -> etree._Element:
    """Keep exactly one note starting with `prefix` after `anchor`, worded `text`.

    An existing note is rewritten in place when its wording drifted from the
    constant (keeping its formatting and the yellow parameter runs); duplicate
    copies in the same block are removed; a missing note is inserted.
    """
    notes = notes_after(anchor, prefix)
    if notes:
        note = notes[0]
        if word_text(note).strip() != text:
            set_paragraph_text(note, text)
        for extra in notes[1:]:
            extra.getparent().remove(extra)
        return note
    note = note_paragraph(text)
    anchor.addnext(note)
    return note


def is_gantt_table(table: etree._Element) -> bool:
    """The chart, as opposed to the tables of the document: it starts with «Этап»."""
    rows = table.findall(W + "tr")
    if not rows:
        return False
    cells = rows[0].findall(W + "tc")
    return bool(cells) and word_text(cells[0]).strip() == "Этап"


def is_blank_paragraph(element: etree._Element) -> bool:
    """An empty spacer paragraph: a paragraph mark and its properties, nothing else."""
    if element.tag != W + "p" or word_text(element):
        return False
    return all(child.tag == W + "pPr" for child in element)


def blank_paragraph_example(body: etree._Element) -> etree._Element | None:
    """A spacer paragraph to clone, so the new one carries the same spacing.

    A paragraph that carries section properties is not a spacer: cloning it would
    copy a section break into the middle of the text.
    """
    for paragraph in body.findall(W + "p"):
        if is_blank_paragraph(paragraph) and paragraph.find(W + "pPr/" + W + "sectPr") is None:
            return paragraph
    return None


SECTPR_ORDER = (
    "headerReference",
    "footerReference",
    "footnotePr",
    "endnotePr",
    "type",
    "pgSz",
    "pgMar",
    "paperSrc",
    "pgBorders",
    "lnNumType",
    "pgNumType",
    "cols",
    "formProt",
    "vAlign",
    "noEndnote",
    "titlePg",
    "textDirection",
    "bidi",
    "rtlGutter",
    "docGrid",
    "printerSettings",
    "sectPrChange",
)


def is_landscape(sectPr: etree._Element) -> bool:
    """Whether the section is printed with the sheet turned."""
    page = sectPr.find(W + "pgSz")
    if page is None:
        return False
    if page.get(W + "orient") == "landscape":
        return True
    return int(page.get(W + "w") or "11906") > int(page.get(W + "h") or "16838")


def set_page_orientation(sectPr: etree._Element, *, landscape: bool) -> None:
    """Turn the section, keeping its paper size, margins and everything else."""
    page = sectPr.find(W + "pgSz")
    if page is None:
        # A section built from scratch has no paper size; start from A4 so the
        # swap below has real dimensions to turn instead of crashing on None.
        page = etree.Element(W + "pgSz")
        page.set(W + "w", "11906")
        page.set(W + "h", "16838")
        insert_in_order(sectPr, page, SECTPR_ORDER)
    # An existing <w:pgSz> may omit w/h (Word then assumes A4); default instead of
    # raising TypeError on int(None).
    width = int(page.get(W + "w") or "11906")
    height = int(page.get(W + "h") or "16838")
    if landscape != (width > height):
        page.set(W + "w", str(height))
        page.set(W + "h", str(width))
    if landscape:
        page.set(W + "orient", "landscape")
    else:
        page.attrib.pop(W + "orient", None)


def set_section_type(sectPr: etree._Element, value: str) -> None:
    """Say how the section starts: a new page, a new odd page, or no break."""
    for old in sectPr.findall(W + "type"):
        sectPr.remove(old)
    node = etree.Element(W + "type")
    node.set(W + "val", value)
    insert_in_order(sectPr, node, SECTPR_ORDER)


def section_break_paragraph(body: etree._Element, *, landscape: bool) -> etree._Element:
    """An empty paragraph that closes a section of the requested orientation.

    Word stores the properties of a section on the last paragraph of that
    section (and the last section of the document in `w:body`), so a break is a
    paragraph mark carrying `w:sectPr`, not an element of its own.
    """
    source = body.find(W + "sectPr")
    if source is None:
        raise ValueError("The template has no section properties")
    example = blank_paragraph_example(body)
    paragraph = etree.Element(W + "p") if example is None else drop_para_ids(deepcopy(example))
    properties = paragraph.find(W + "pPr")
    if properties is None:
        properties = etree.Element(W + "pPr")
        paragraph.insert(0, properties)
    for old in properties.findall(W + "sectPr"):
        properties.remove(old)
    sectPr = deepcopy(source)
    # The chart section must not inherit a different first-page header or a page
    # number reset from the section it is cloned from.
    for tag in ("titlePg", "pgNumType"):
        for old in sectPr.findall(W + tag):
            sectPr.remove(old)
    set_page_orientation(sectPr, landscape=landscape)
    set_section_type(sectPr, GANTT_SECTION_TYPE)
    properties.append(sectPr)
    return paragraph


def is_inside(element: etree._Element, ancestor: etree._Element) -> bool:
    """Whether `element` sits anywhere below `ancestor`."""
    parent = element.getparent()
    while parent is not None:
        if parent is ancestor:
            return True
        parent = parent.getparent()
    return False


def raise_text_sizes(element: etree._Element, *, keep_inside: tuple[etree._Element, ...] = ()) -> int:
    """Bring every 10 pt / 11 pt run up to the 12 pt house size.

    Everything below `keep_inside` keeps its own size: the calendar-plan table
    of Appendix 8 is deliberately set at 11 pt.
    """
    changed = 0
    for tag in ("sz", "szCs"):
        for size in element.iter(W + tag):
            if any(is_inside(size, kept) for kept in keep_inside):
                continue
            if size.get(W + "val") in RETIRED_SIZES:
                size.set(W + "val", HOUSE_SIZE)
                changed += 1
    return changed


def inline_cell(address: str, text: str) -> etree._Element:
    cell = etree.Element(X + "c", r=address, t="inlineStr")
    etree.SubElement(etree.SubElement(cell, X + "is"), X + "t").text = text
    return cell


PREVIEW_COLUMN_WIDTHS = ((1, 7), (2, 65), (3, 27), (4, 13), (5, 12), (6, 3), (7, 78))


def _preview_cell_is_empty(cell: etree._Element) -> bool:
    value = cell.find(X + "v")
    inline = cell.find(X + "is")
    return not (
        cell.find(X + "f") is not None
        or (value is not None and value.text is not None)
        or (inline is not None and "".join(inline.itertext()))
    )


def preview_columns() -> etree._Element:
    """The canonical column widths, with the helper marker column F hidden."""
    columns = etree.Element(X + "cols")
    for col_no, width in PREVIEW_COLUMN_WIDTHS:
        attributes = {
            "min": str(col_no),
            "max": str(col_no),
            "width": str(width),
            "customWidth": "1",
        }
        if col_no == 6:
            attributes["hidden"] = "1"
        etree.SubElement(columns, X + "col", **attributes)
    return columns
