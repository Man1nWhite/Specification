"""Synchronize Module1.bas, the single .dotx template, and the Excel preview sheet.

For the template this step owns the bookmarks, the reviewed content blocks
(assumptions, the list of exclusions, the handover documents, the mounting scope,
the Gantt chart, the terms page), the number in the running head and the 12 pt
text policy. The reviewed edition of the template is the source of truth: where
the review cut a block, the step removes it instead of putting it back, and a
second run leaves the file byte for byte identical.

Run from the repository root with Python 3.10+ after installing requirements-dev.txt.
Excel and Word are not required for this packaging step.
"""

from __future__ import annotations

import argparse
import posixpath
import re
import shutil
import sys
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree
from pyopenvba import ExcelFile

# `python tools/sync_assets.py` puts tools/ on sys.path; make the repository
# root importable so the sibling modules below resolve in that mode as well as
# when the package is imported by the tests.
if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.ooxml_utils import (
    NS,
    PPR_ORDER,
    TCPR_ORDER,
    XML_PARSER,
    XML_SPACE,
    W,
    add_empty_bookmark,
    append_parameter_runs,
    arial_rpr,
    bookmark,
    drop_para_ids,
    drop_unpaired_bookmarks,
    free_bookmark_id,
    insert_in_order,
    paragraph_text_of,
    remove_bookmark,
    replace_zip_part,
    run,
    set_cell_text,
    set_paragraph_text,
    word_text,
    write_xml,
    xml_root,
)
from tools.ooxml_utils import (
    RPR_ORDER as RPR_ORDER,
)
from tools.ooxml_utils import (
    W_NS as W_NS,
)
from tools.ooxml_utils import (
    parameter_run as parameter_run,
)
from tools.ooxml_utils import (
    split_parameters as split_parameters,
)
from tools.ooxml_utils import (
    styled_run as styled_run,
)
from tools.template_content import (
    APPENDIX_LIST_ANCHOR,
    BASIS_HEADING,
    BASIS_INTRO,
    BASIS_ITEMS,
    CALENDAR_PLAN_ANCHOR,
    DOCUMENT_BLOCKS,
    DOCUMENT_TITLE,
    DOCUMENTS_ANCHOR,
    DURATION_ANCHOR,
    DURATION_LABEL,
    DURATION_VALUE,
    EXCLUSIONS_HEADING,
    EXCLUSIONS_INTRO,
    EXCLUSIONS_ITEMS,
    GANTT_ANCHOR,
    GANTT_STAGES,
    GANTT_WEEKS,
    HOUSE_SIZE,
    LEGACY_DUTIES_HEADING,
    LEGACY_EXCLUSIONS_HEADING,
    LEGACY_GANTT_CAPTION,
    LEGACY_GANTT_HEADING,
    LEGACY_INFORMATION_GROUP,
    LEGACY_NOTE_HEADING,
    LEGACY_SITE_READINESS_HEADING,
    MOUNTING_ANCHOR,
    MOUNTING_EXTRA_WORKS,
    MOUNTING_FIRST_WORK,
    MOUNTING_NOTE,
    MOUNTING_NOTE_ANCHOR,
    NUMBER_PLACEHOLDER,
    PARAMS_LEGEND,
    PARAMS_LEGEND_ANCHOR,
    PAYMENTS,
    PNR_TABLE_ANCHOR,
    PREVIEW_SHEET,
    REFERENCE_APPENDICES,
    REMOVED_DOCUMENTS,
    RETIRED_SIZES,
    REVIEWED_WORDINGS,
    REWORDINGS,
    SITE_READINESS,
    SITE_READINESS_INTRO,
    STAGE_RENAMES,
    TERMS,
    TERMS_COLUMNS,
    TERMS_INTRO,
    TERMS_TITLE,
    TRAVEL_NOTE_MOUNTING,
    TRAVEL_NOTE_PNR,
    TRAVEL_NOTE_PREFIX,
)

# Parsing is deliberately offline and does not expand entities: the assets are
# ZIP packages of XML parts, not documents that need external resources.

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE_DOTX = ROOT / "ТКП_шаблон.dotx"

X_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
X = f"{{{X_NS}}}"


GROUP_ROW_FILL = "D9D9D9"
TERMS_COLUMN_TWIPS = ("2200", "7700")
TERMS_COLUMN_PCT = ("1111", "3889")

# Geometry and colours of the Gantt chart. The tables of the document keep their
# colours: a dark red head, light grey group rows, blue accents and grey grid
# lines.
#
# Widths are the whole page, not the text area: the 35 week columns are only
# legible at 8 pt, so the grid takes all the room a sheet gives it. On the
# portrait page that would be 14574 twips against a 9780-twip text area, which is
# why the chart stands on a page of its own with the sheet turned — landscape
# keeps the same margins and leaves 14712 twips. The chart used to carry a
# 12-twip spare column at the right edge, which was a layout accident rather than
# a decision, so it is gone.
BAR_FILL = "0640A5"
HEAD_FILL = "C00000"
GRID_LINE = "BFBFBF"
GANTT_LABEL_TWIPS = 4949
GANTT_WEEK_TWIPS = 275
GANTT_TABLE_TWIPS = GANTT_LABEL_TWIPS + GANTT_WEEK_TWIPS * GANTT_WEEKS
# Two digits have to fit into one week column, so the scale is set smaller than
# the body text; the stage names stay at the 12 pt house size.
GANTT_SCALE_SIZE = "16"
# The section break that puts the chart on a landscape page of its own. The chart
# is the only content of that section, and the appendix continues on a portrait
# page after it, so the document keeps two breaks and three sections.
GANTT_SECTION_TYPE = "nextPage"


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


def _apply_title_and_header_bookmarks(body: etree._Element, header: etree._Element) -> None:
    number_cell = customer_cell = object_cell = subject_cell = None
    for table in body.findall(".//w:tbl", NS):
        rows = table.findall("w:tr", NS)
        if len(rows) < 4:
            continue
        cells = [row.findall("w:tc", NS) for row in rows[:4]]
        if all(len(row) >= 2 for row in cells) and [word_text(row[0]) for row in cells[:3]] == [
            "Номер",
            "Заказчик",
            "Объект",
        ]:
            number_cell, customer_cell, object_cell, subject_cell = [row[1] for row in cells]
            break
    if number_cell is None:
        raise ValueError("Could not locate the customer details table")

    number_p = number_cell.find("w:p", NS)
    assert number_p is not None
    original_run = number_p.find("w:r", NS)
    for child in list(number_p):
        if child.tag != W + "pPr":
            number_p.remove(child)
    number_start, number_end = bookmark("Num", free_bookmark_id(xml_root(number_p)))
    number_p.extend((number_start, run(NUMBER_PLACEHOLDER, original_run), number_end))

    for cell, name in ((customer_cell, "Customer"), (object_cell, "Object")):
        p = cell.find("w:p", NS)
        assert p is not None
        for child in list(p):
            if child.tag != W + "pPr":
                p.remove(child)
        add_empty_bookmark(p, name, free_bookmark_id(xml_root(p)))

    if subject_cell is not None:
        subject_p = subject_cell.find("w:p", NS)
        assert subject_p is not None
        for child in list(subject_p):
            if child.tag != W + "pPr":
                subject_p.remove(child)
        subject_start, subject_end = bookmark("Subject", free_bookmark_id(xml_root(subject_p)))
        subject_p.extend(
            (
                subject_start,
                run(
                    "Поставка оборудования и выполнение работ по созданию АСУ ТП "
                    "на базе программно-технического комплекса АРКС400",
                    original_run,
                ),
                subject_end,
            )
        )

    running_header = next(
        (p for p in header.findall(".//w:p", NS) if "Технико-коммерческое предложение" in word_text(p)),
        None,
    )
    if running_header is None:
        raise ValueError("Could not locate the running header")
    example = running_header.find("w:r", NS)
    for child in list(running_header):
        if child.tag != W + "pPr":
            running_header.remove(child)
    header_start, header_end = bookmark("HeaderNum", free_bookmark_id(header))
    # The running head repeats the number of the first page: a REF field on the
    # «Num» bookmark keeps it in step when the template is filled in by hand,
    # and the generators replace the whole bookmark with the sheet value.
    running_header.extend(
        (
            run("Технико-коммерческое предложение ", example),
            header_start,
            *field_runs(" REF Num \\* MERGEFORMAT ", NUMBER_PLACEHOLDER, example),
            header_end,
        )
    )


def _fix_notes_paragraph(notes: etree._Element) -> None:
    for t_el in notes.findall(".//w:t", NS):
        if t_el.text and t_el.text.startswith("римечания к Приложению"):
            t_el.text = "П" + t_el.text


# ---------------------------------------------------------------------------
# Content blocks of the proposal. Every step is idempotent: it looks for its
# block first, so running the tool twice leaves the template identical.
#
# The steps that own a block rewrite it from the constants above — the blocks of
# the shortened page two, the site readiness list, the mounting note, the Gantt
# chart, the appendix numbering and the running head. Those are the parts the
# review rewrote, and the constants are where their wording lives. Steps that
# only add what is missing leave the rest of the document alone, so paragraphs
# edited by hand elsewhere survive: start from a pristine copy of the asset when
# re-wording one of those constants.
# ---------------------------------------------------------------------------
def rework_offer_terms(body: etree._Element) -> None:
    """Page two: what the offer rests on and what it excludes.

    The general note («may be refined») becomes «Исходные данные и допущения»
    naming the source document, and the list of assumptions becomes «Не входит в
    объём предложения». A «Обязательства Заказчика» block of an earlier revision
    is removed: Appendix 5 states the customer's duties in detail, and the
    shortened page two does not repeat them.
    """
    basis = section_heading(body, BASIS_HEADING, LEGACY_NOTE_HEADING)
    if basis is None:
        raise ValueError(f"Could not locate the heading {LEGACY_NOTE_HEADING!r}")
    intro = block_intro(basis)
    if intro is None:
        raise ValueError("Could not locate the body of the note on page two")
    sync_list_block(basis, BASIS_INTRO, BASIS_ITEMS, intro)

    exclusions = section_heading(body, EXCLUSIONS_HEADING, LEGACY_EXCLUSIONS_HEADING)
    if exclusions is None:
        exclusions = paragraph_text_of(basis, EXCLUSIONS_HEADING, bold=True)
        last_of_block(basis).addnext(exclusions)
    sync_list_block(exclusions, EXCLUSIONS_INTRO, EXCLUSIONS_ITEMS, intro)

    duties = section_heading(body, LEGACY_DUTIES_HEADING)
    if duties is not None:
        removed = [duties, *block_items(duties)]
        intro_paragraph = block_intro(duties)
        if intro_paragraph is not None:
            removed.insert(1, intro_paragraph)
        for paragraph in removed:
            if paragraph.getparent() is not None:
                paragraph.getparent().remove(paragraph)


def add_project_duration(body: etree._Element) -> None:
    """The parameters table: how long the whole project takes."""
    table = find_table(body, DURATION_ANCHOR)
    rows = table.findall(W + "tr")
    if any(DURATION_LABEL in word_text(row) for row in rows):
        return
    totals = next(row for row in rows if word_text(row).strip().startswith(DURATION_ANCHOR))
    row = drop_para_ids(deepcopy(totals.getprevious()))
    cells = row.findall(W + "tc")
    set_cell_text(cells[0], "")
    set_cell_text(cells[1], DURATION_LABEL, bold=True)
    set_cell_text(cells[2], DURATION_VALUE, bold=True)
    set_cell_text(cells[3], "", bold=True)
    totals.addprevious(row)


def reword_opening(body: etree._Element, old: str, new: str) -> None:
    """Replace the opening words of a paragraph, keeping its remaining runs.

    Word often splits a sentence over several runs after a manual edit, so the
    opening is consumed across as many leading `w:t` nodes as it takes. The
    first node receives the new wording, the consumed prefix disappears from
    the following nodes, and every trailing run keeps its own formatting (and
    its non-breaking spaces).
    """
    if has_paragraph(body, new):
        return
    paragraph = find_paragraph(body, old)
    values = list(paragraph.iter(W + "t"))
    full = "".join(value.text or "" for value in values)
    if not full.startswith(old):
        raise ValueError(f"Could not reword the paragraph starting with {old!r}")

    def assign(value: etree._Element, text: str) -> None:
        value.text = text
        if text[:1].isspace() or text[-1:].isspace():
            value.set(XML_SPACE, "preserve")

    remaining = len(old)
    placed = False
    for value in values:
        if remaining <= 0:
            break
        text = value.text or ""
        if not text:
            continue
        if not placed:
            if len(text) >= remaining:
                assign(value, new + text[remaining:])
                remaining = 0
            else:
                assign(value, new)
                remaining -= len(text)
            placed = True
            continue
        if len(text) >= remaining:
            assign(value, text[remaining:])
            remaining = 0
        else:
            assign(value, "")
            remaining -= len(text)
    if remaining:
        raise ValueError(f"Could not reword the paragraph starting with {old!r}")


def rename_stages(body: etree._Element) -> None:
    """Bring the exact stage paragraphs to the current names, tables included."""
    for old, new in STAGE_RENAMES:
        for paragraph in body.iter(W + "p"):
            if word_text(paragraph).strip() == old:
                set_paragraph_text(paragraph, new)


def update_terms_wording(body: etree._Element) -> None:
    """Payment, delivery and certification wordings from the review."""
    for anchor, text in PAYMENTS:
        paragraph = find_paragraph(body, anchor)
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for anchor, text in REVIEWED_WORDINGS:
        paragraph = find_paragraph(body, anchor)
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for old, new in REWORDINGS:
        reword_opening(body, old, new)


def extend_appendix_list(body: etree._Element) -> None:
    """The list of appendices ends with the two reference appendices."""
    table = find_table(body, APPENDIX_LIST_ANCHOR)
    titles = {title for title, _ in REFERENCE_APPENDICES}
    for row in table.findall(W + "tr"):
        label = row_label(row)
        numbered = row.find(f".//{W}numPr") is not None
        # An earlier revision listed the pages as unnumbered reference material.
        if label == LEGACY_INFORMATION_GROUP or (label in titles and not numbered):
            table.remove(row)
    labels = {row_label(row) for row in table.findall(W + "tr")}
    example = table.findall(W + "tr")[-1]
    for title, _ in REFERENCE_APPENDICES:
        if title in labels:
            continue
        table.append(item_row(example, title))
        labels.add(title)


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


def add_reference_appendix_labels(body: etree._Element) -> None:
    """Label the reference pages as Приложение 9 and Приложение 10."""
    example = next(paragraph for paragraph in body.findall(W + "p") if is_appendix_label(paragraph))
    for _, anchor in REFERENCE_APPENDICES:
        title = find_paragraph(body, anchor)
        label = title.getprevious()
        if label is not None and is_appendix_label(label):
            # Count the labels before the label itself, so its own number is not
            # counted twice on the next run.
            wanted = appendix_number(body, label)
            cached = cached_appendix_number(label)
            if cached.text != wanted:
                cached.text = wanted
            continue
        title.addprevious(appendix_label(example, appendix_number(body, title)))


def add_document_blocks(body: etree._Element) -> None:
    """Appendix 4: the handover documents in four blocks.

    Working documentation (РКД), operational documentation (ЭД), executive
    documentation and protocols, and acts. Each block opens with a shaded group
    row that states the format, the number of copies and the standard, then the
    numbered documents of the block. The step owns every data row: the table is
    rebuilt from the constants, so a stale row of an earlier revision (the act
    of the commissioning stage, the two general rows, the trailing period) goes
    and the blocks stay in order. Numbering runs straight through the blocks.
    """
    table = find_table(body, DOCUMENTS_ANCHOR)
    rows = table.findall(W + "tr")
    header = rows[0]
    example = next((row for row in rows[1:] if len(row.findall(W + "tc")) > 1), None)
    if example is None:
        raise ValueError("Could not locate a document row to clone in Appendix 4")
    for row in rows[1:]:
        table.remove(row)

    anchor = header
    for title, items in DOCUMENT_BLOCKS:
        group = group_row(example, title)
        anchor.addnext(group)
        anchor = group
        for text in items:
            if text in REMOVED_DOCUMENTS:
                continue
            row = item_row(example, text)
            anchor.addnext(row)
            anchor = row


def _following_block_paragraphs(element: etree._Element) -> list[etree._Element]:
    """Paragraphs after `element`, up to the next table.

    A note belongs to the block it follows: the mounting travel note lives
    between the mounting note and the commissioning table, and the commissioning
    travel note lives between that table and the next one. Stopping at the next
    table keeps the two travel notes from being confused with each other.
    """
    paragraphs = []
    sibling = element.getnext()
    while sibling is not None:
        if sibling.tag == W + "tbl":
            break
        if sibling.tag == W + "p":
            paragraphs.append(sibling)
        sibling = sibling.getnext()
    return paragraphs


def _sync_note_after(anchor: etree._Element, prefix: str, text: str) -> etree._Element:
    """Keep exactly one `prefix` note after `anchor`, worded as `text`.

    Matching by prefix rather than by the full current wording is what makes a
    changed constant a rewrite instead of a duplicate. Extra copies left by an
    earlier revision go, and the surviving paragraph keeps its yellow parameter
    runs because `set_paragraph_text` rebuilds them.
    """
    matches = [
        paragraph
        for paragraph in _following_block_paragraphs(anchor)
        if word_text(paragraph).strip().startswith(prefix)
    ]
    if not matches:
        note = note_paragraph(text)
        anchor.addnext(note)
        return note
    note = matches[0]
    if word_text(note).strip() != text:
        set_paragraph_text(note, text)
    for extra in matches[1:]:
        extra.getparent().remove(extra)
    return note


def add_parameter_notes(body: etree._Element) -> None:
    """The travel expenses of the mounting and the commissioning, and the legend.

    Both appendices state how the crew's travel expenses are covered; the
    allocation is a template parameter with two wordings the sender chooses
    between, like the bracketed readiness values of Appendix 5. The legend after
    the mounting note explains what the bracketed yellow segments mean. The
    steps are idempotent: a note already in the document is not added twice, and
    a changed constant rewrites the existing note in place.
    """
    mounting_note = find_paragraph(body, MOUNTING_NOTE_ANCHOR)
    travel = _sync_note_after(mounting_note, TRAVEL_NOTE_PREFIX, TRAVEL_NOTE_MOUNTING)
    _sync_note_after(travel, PARAMS_LEGEND_ANCHOR, PARAMS_LEGEND)

    table = find_table(body, PNR_TABLE_ANCHOR)
    _sync_note_after(table, TRAVEL_NOTE_PREFIX, TRAVEL_NOTE_PNR)


def add_mounting_scope(body: etree._Element) -> None:
    """Appendix 5: extra works, site readiness requirements, a stronger note.

    The readiness block has no heading: an introductory sentence and its bullets
    repeat on every run, so a hand edit cannot leave two copies behind.
    """
    table = find_table(body, MOUNTING_ANCHOR)
    rows = table.findall(W + "tr")
    example = rows[1]
    labels = [row_label(row) for row in rows]

    wanted = [(MOUNTING_FIRST_WORK, MOUNTING_ANCHOR)]
    wanted += [(text, None) for text in MOUNTING_EXTRA_WORKS]
    for text, anchor in wanted:
        if text in labels:
            continue
        row = item_row(example, text)
        if anchor is not None and anchor in labels:
            index = labels.index(anchor)
            table.insert(list(table).index(rows[index]), row)
            labels.insert(index, text)
            # `rows` and `labels` must describe the same table after an insert:
            # the next insertion before an anchor uses both.
            rows = table.findall(W + "tr")
        else:
            table.append(row)
            labels.append(text)

    note = find_paragraph(body, MOUNTING_NOTE_ANCHOR)
    if word_text(note).strip() != MOUNTING_NOTE:
        set_paragraph_text(note, MOUNTING_NOTE)

    for heading in [
        paragraph
        for paragraph in body.findall(W + "p")
        if word_text(paragraph).strip() == LEGACY_SITE_READINESS_HEADING
    ]:
        body.remove(heading)

    intros = [paragraph for paragraph in body.findall(W + "p") if word_text(paragraph).strip() == SITE_READINESS_INTRO]
    if not intros:
        intro = paragraph_text_of(note, SITE_READINESS_INTRO)
        note.addprevious(intro)
        intros = [intro]
    # A previous revision kept the nine-item list, and a run that added the list
    # without finding its heading left a second copy behind: keep one block.
    for extra in intros[1:]:
        following = extra.getnext()
        while following is not None and following.tag == W + "p" and is_item_bullet(following):
            following.getparent().remove(following)
            following = extra.getnext()
        body.remove(extra)
    intro = intros[0]
    current = []
    following = intro.getnext()
    while following is not None and following.tag == W + "p" and is_item_bullet(following):
        current.append(following)
        following = following.getnext()
    for paragraph, text in zip(current, SITE_READINESS, strict=False):
        if word_text(paragraph).strip() != text:
            set_paragraph_text(paragraph, text)
    for extra in current[len(SITE_READINESS) :]:
        extra.getparent().remove(extra)
    kept = current[: len(SITE_READINESS)]
    anchor = kept[-1] if kept else intro
    for text in SITE_READINESS[len(kept) :]:
        bullet = bullet_paragraph(text)
        anchor.addnext(bullet)
        anchor = bullet


def add_terms_page(body: etree._Element) -> None:
    """The final page: terms and abbreviations used in the proposal.

    The page itself is added once, but the table is rebuilt from the constants on
    every run, like the tables of the appendices: a stale entry of an earlier
    revision (ИМ, ПД, СИ, ТО) goes and a missing one (HMI, SIL, УПД, ГИСП,
    ЕСКД) arrives.
    """
    if has_paragraph(body, TERMS_TITLE):
        table = find_terms_table(body)
        if table is None:
            raise ValueError("Could not locate the terms table")
        fill_terms_table(table)
        return
    heading = paragraph_text_of(find_paragraph(body, "Приложения", exact=True), TERMS_TITLE)
    insert_in_order(heading.find(W + "pPr"), etree.Element(W + "pageBreakBefore"), PPR_ORDER)
    intro = paragraph_text_of(find_paragraph(body, BASIS_INTRO), TERMS_INTRO)
    section = body.find(W + "sectPr")
    if section is None:
        raise ValueError("Could not locate the final section properties")
    position = body.index(section)
    for offset, element in enumerate((heading, intro, terms_table(body))):
        body.insert(position + offset, element)


def find_terms_table(body: etree._Element) -> etree._Element | None:
    """The abbreviation table: the one whose header reads «Сокращение …»."""
    for table in body.findall(W + "tbl"):
        rows = table.findall(W + "tr")
        if not rows:
            continue
        cells = rows[0].findall(W + "tc")
        if [word_text(cell).strip() for cell in cells] == list(TERMS_COLUMNS):
            return table
    return None


def fill_terms_table(table: etree._Element) -> None:
    """Rewrite the rows of the terms table from the constants."""
    rows = table.findall(W + "tr")
    example = next(row for row in rows[1:] if len(row.findall(W + "tc")) > 1)
    for row in rows[1:]:
        table.remove(row)
    for abbreviation, meaning in TERMS:
        row = drop_para_ids(deepcopy(example))
        cells = row.findall(W + "tc")
        set_cell_text(cells[0], abbreviation, bold=True, numbered=False, align="left")
        set_cell_text(cells[1], meaning, numbered=False, align="left")
        table.append(row)

    columns = table.find(W + "tblGrid").findall(W + "gridCol")
    for column, width in zip(columns, TERMS_COLUMN_TWIPS, strict=True):
        column.set(W + "w", width)
    for row in table.findall(W + "tr"):
        for cell, share in zip(row.findall(W + "tc"), TERMS_COLUMN_PCT, strict=True):
            properties = cell.find(W + "tcPr")
            for old in properties.findall(W + "tcW"):
                properties.remove(old)
            width = etree.Element(W + "tcW")
            width.set(W + "w", share)
            width.set(W + "type", "pct")
            insert_in_order(properties, width, TCPR_ORDER)


def terms_table(body: etree._Element) -> etree._Element:
    """The abbreviation table, built on the appendix table look."""
    table = drop_para_ids(deepcopy(find_table(body, DOCUMENTS_ANCHOR)))
    rows = table.findall(W + "tr")
    header = rows[0]
    header_cells = header.findall(W + "tc")
    for cell, title in zip(header_cells, TERMS_COLUMNS, strict=True):
        set_cell_text(cell, title)
    # fill_terms_table clones a data row to rebuild the entries, so the rows
    # are removed there, not here.
    fill_terms_table(table)
    return table


def gantt_cell(
    width: int,
    *,
    text: str = "",
    fill: str | None = None,
    bold: bool = False,
    color: str | None = None,
    size: str | None = None,
    span: int | None = None,
    align: str = "center",
) -> etree._Element:
    """One cell of the chart: a stage name, a scale mark or a piece of a bar."""
    cell = etree.Element(W + "tc")
    properties = etree.SubElement(cell, W + "tcPr")
    box = etree.SubElement(properties, W + "tcW")
    box.set(W + "w", str(width))
    box.set(W + "type", "dxa")
    if span is not None:
        merged = etree.SubElement(properties, W + "gridSpan")
        merged.set(W + "val", str(span))
    borders = etree.SubElement(properties, W + "tcBorders")
    for side in ("top", "left", "bottom", "right"):
        line = etree.SubElement(borders, W + side)
        line.set(W + "val", "single")
        line.set(W + "sz", "4")
        line.set(W + "space", "0")
        line.set(W + "color", GRID_LINE)
    if fill is not None:
        shading = etree.SubElement(properties, W + "shd")
        shading.set(W + "val", "clear")
        shading.set(W + "color", "auto")
        shading.set(W + "fill", fill)
    vertical = etree.SubElement(properties, W + "vAlign")
    vertical.set(W + "val", "center")

    paragraph = etree.SubElement(cell, W + "p")
    layout = etree.SubElement(paragraph, W + "pPr")
    spacing = etree.SubElement(layout, W + "spacing")
    spacing.set(W + "line", "254")
    spacing.set(W + "lineRule", "auto")
    if align == "left":
        # The week columns have no cell margins at all, so the stage names get
        # their own millimetre of air instead of touching the border.
        indent = etree.SubElement(layout, W + "ind")
        indent.set(W + "left", "57")
    etree.SubElement(layout, W + "contextualSpacing")
    justification = etree.SubElement(layout, W + "jc")
    justification.set(W + "val", align)
    mark = arial_rpr(bold)
    if color is not None:
        tone = etree.SubElement(mark, W + "color")
        tone.set(W + "val", color)
    if size is not None:
        for tag in ("sz", "szCs"):
            value = etree.SubElement(mark, W + tag)
            value.set(W + "val", size)
    layout.append(mark)
    if text:
        letter = etree.SubElement(paragraph, W + "r")
        letter.append(deepcopy(mark))
        etree.SubElement(letter, W + "t").text = text
    return cell


def gantt_row(cells: list[etree._Element]) -> etree._Element:
    row = etree.Element(W + "tr")
    properties = etree.SubElement(row, W + "trPr")
    height = etree.SubElement(properties, W + "trHeight")
    height.set(W + "val", "20")
    row.extend(cells)
    return row


def gantt_table() -> etree._Element:
    """The calendar plan of Appendix 8 drawn as bars, one column per week."""
    table = etree.Element(W + "tbl")
    properties = etree.SubElement(table, W + "tblPr")
    width = etree.SubElement(properties, W + "tblW")
    width.set(W + "w", str(GANTT_TABLE_TWIPS))
    width.set(W + "type", "dxa")
    indent = etree.SubElement(properties, W + "tblInd")
    indent.set(W + "w", "-5")
    indent.set(W + "type", "dxa")
    borders = etree.SubElement(properties, W + "tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = etree.SubElement(borders, W + side)
        line.set(W + "val", "single")
        line.set(W + "sz", "4")
        line.set(W + "space", "0")
        line.set(W + "color", BAR_FILL)
    # A fixed layout keeps the 275-twip week columns exactly as wide as the grid
    # says, whatever the stage names in the first column wrap to.
    layout = etree.SubElement(properties, W + "tblLayout")
    layout.set(W + "type", "fixed")
    margins = etree.SubElement(properties, W + "tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        margin = etree.SubElement(margins, W + side)
        margin.set(W + "w", "0")
        margin.set(W + "type", "dxa")
    look = etree.SubElement(properties, W + "tblLook")
    look.set(W + "val", "04A0")
    look.set(W + "firstRow", "1")
    look.set(W + "lastRow", "0")
    look.set(W + "firstColumn", "0")
    look.set(W + "lastColumn", "0")
    look.set(W + "noHBand", "0")
    look.set(W + "noVBand", "1")

    grid = etree.SubElement(table, W + "tblGrid")
    for column in (GANTT_LABEL_TWIPS, *(GANTT_WEEK_TWIPS,) * GANTT_WEEKS):
        grid_column = etree.SubElement(grid, W + "gridCol")
        grid_column.set(W + "w", str(column))

    weeks = range(1, GANTT_WEEKS + 1)
    head = [
        gantt_cell(
            GANTT_LABEL_TWIPS,
            text="Этап",
            fill=HEAD_FILL,
            bold=True,
            color="FFFFFF",
            align="left",
        )
    ]
    head += [
        gantt_cell(
            GANTT_WEEK_TWIPS,
            text=str(week),
            fill=HEAD_FILL,
            bold=True,
            color="FFFFFF",
            size=GANTT_SCALE_SIZE,
        )
        for week in weeks
    ]
    table.append(gantt_row(head))

    for label, start, finish in GANTT_STAGES:
        cells = [gantt_cell(GANTT_LABEL_TWIPS, text=label, align="left")]
        cells += [
            gantt_cell(
                GANTT_WEEK_TWIPS,
                fill=BAR_FILL if start <= week <= finish else None,
            )
            for week in weeks
        ]
        table.append(gantt_row(cells))

    total = [
        gantt_cell(
            GANTT_LABEL_TWIPS,
            text=DURATION_LABEL,
            fill=GROUP_ROW_FILL,
            bold=True,
            align="left",
        )
    ]
    total.append(
        gantt_cell(
            GANTT_WEEK_TWIPS * GANTT_WEEKS,
            text=DURATION_VALUE,
            fill=GROUP_ROW_FILL,
            bold=True,
            span=GANTT_WEEKS,
        )
    )
    table.append(gantt_row(total))
    return table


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
    return int(page.get(W + "w")) > int(page.get(W + "h"))


def set_page_orientation(sectPr: etree._Element, *, landscape: bool) -> None:
    """Turn the section, keeping its paper size, margins and everything else.

    A section built from scratch has no `pgSz`; start it at A4 portrait
    (11906 x 16838 twips) so the swap below has numbers to work with.
    """
    page = sectPr.find(W + "pgSz")
    if page is None:
        page = etree.Element(W + "pgSz")
        insert_in_order(sectPr, page, SECTPR_ORDER)
    if page.get(W + "w") is None:
        page.set(W + "w", "11906")
    if page.get(W + "h") is None:
        page.set(W + "h", "16838")
    width = int(page.get(W + "w"))
    height = int(page.get(W + "h"))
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
    # The Gantt section is a plain continuation: it must neither hide its
    # running head (titlePg) nor restart the page numbering (pgNumType).
    for tag in ("titlePg", "pgNumType"):
        for element in sectPr.findall(W + tag):
            sectPr.remove(element)
    set_page_orientation(sectPr, landscape=landscape)
    set_section_type(sectPr, GANTT_SECTION_TYPE)
    properties.append(sectPr)
    return paragraph


def add_gantt(body: etree._Element) -> None:
    """Appendix 8: the same plan as a bar chart, on a landscape page of its own.

    The chart is generated data — one cell per week, no prose — so this step owns
    both the chart and the section breaks around it: the chart in place is
    rebuilt from the constants, which also repairs the layout of an earlier
    revision (a spare column at the right edge, a total row merged one column too
    wide). A template of an earlier revision may still carry the heading and the
    caption of that revision; both go.

    The grid is 14574 twips wide against a 9780-twip portrait text area, so the
    chart is fenced off by a section break before it and another one after it:
    the appendix keeps its portrait page up to the table of stages, the chart
    gets a landscape page, and Appendix 9 starts on a portrait page again.
    """
    plan = find_table(body, GANTT_ANCHOR)

    # A legacy template keeps the old heading and caption between the table of
    # stages and the old chart. They are not blank and carry no sectPr, so the
    # cleanup loop below used to stop on them and leave the old chart behind.
    # Remove them first, wherever they are, and then rebuild the chart block.
    stale = {LEGACY_GANTT_HEADING, LEGACY_GANTT_CAPTION}
    for paragraph in list(body.findall(W + "p")):
        if word_text(paragraph).strip() in stale:
            body.remove(paragraph)

    # Everything between the table of stages and the next block of the document
    # belongs to the chart: the chart itself, the breaks around it, the spacers.
    # All of it is rebuilt below.
    position = body.index(plan) + 1
    while position < len(body):
        element = body[position]
        kind = etree.QName(element).localname
        if kind == "tbl" and is_gantt_table(element):
            body.remove(element)
            continue
        if kind == "p" and (element.find(W + "pPr/" + W + "sectPr") is not None or is_blank_paragraph(element)):
            body.remove(element)
            continue
        break

    body.insert(position, section_break_paragraph(body, landscape=False))
    position += 1
    body.insert(position, gantt_table())
    position += 1
    body.insert(position, section_break_paragraph(body, landscape=True))

    charts = [table for table in body.findall(W + "tbl") if is_gantt_table(table)]
    if len(charts) != 1:
        raise AssertionError(f"Expected one Gantt chart after rebuilding, found {len(charts)}")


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


def calendar_plan_tables(document: etree._Element) -> tuple[etree._Element, ...]:
    """The table of stages in Appendix 8: the one with the «Плановая дата» column."""
    return tuple(table for table in document.findall(f".//{W}tbl") if CALENDAR_PLAN_ANCHOR in word_text(table))


def apply_font_policy(document: etree._Element, styles: etree._Element, numbering: etree._Element) -> None:
    """Apply the 12 pt rule to the text, its numbering and the styles it uses.

    Headers and footers are left alone: they carry their own small sizes, and
    the running head is deliberately quieter than the body text. So is the
    calendar-plan table of Appendix 8, which is set at 11 pt on purpose.
    """
    raise_text_sizes(document, keep_inside=calendar_plan_tables(document))

    used_numbers = {number.get(W + "val") for number in document.iter(W + "numId")}
    used_abstract = {
        number.find(W + "abstractNumId").get(W + "val")
        for number in numbering.findall(W + "num")
        if number.get(W + "numId") in used_numbers
    }
    for abstract in numbering.findall(W + "abstractNum"):
        if abstract.get(W + "abstractNumId") in used_abstract:
            raise_text_sizes(abstract)

    used_styles = set()
    for tag in ("pStyle", "rStyle", "tblStyle"):
        used_styles.update(style.get(W + "val") for style in document.iter(W + tag))
    # A used style inherits from its basedOn parent and may be linked to a
    # character/paragraph counterpart; both can carry retired sizes too. Walk
    # the closure so the policy covers the whole chain, not one level of it.
    style_by_id = {style.get(W + "styleId"): style for style in styles.findall(W + "style")}
    pending = list(used_styles)
    while pending:
        style = style_by_id.get(pending.pop())
        if style is None:
            continue
        for tag in ("basedOn", "link"):
            reference = style.find(W + tag)
            if reference is None:
                continue
            parent = reference.get(W + "val")
            if parent and parent not in used_styles:
                used_styles.add(parent)
                pending.append(parent)
    for style in styles.findall(W + "style"):
        if style.get(W + "styleId") in used_styles:
            raise_text_sizes(style)
    defaults = styles.find(W + "docDefaults")
    if defaults is not None:
        raise_text_sizes(defaults)


def _clear_author_metadata(core_xml: bytes) -> bytes:
    """Remove personal author fields without changing unrelated properties."""
    core = etree.fromstring(core_xml, parser=XML_PARSER)
    changed = False
    for tag in (f"{{{DC_NS}}}creator", f"{{{CP_NS}}}lastModifiedBy"):
        for element in core.findall(tag):
            if element.text:
                element.text = None
                changed = True
    return write_xml(core) if changed else core_xml


def sanitize_workbook_metadata() -> None:
    """Clean author fields after embedding; leave other workbook parts intact."""
    with ZipFile(WORKBOOK) as archive:
        core = archive.read("docProps/core.xml")
    clean = _clear_author_metadata(core)
    if clean != core:
        replace_zip_part(WORKBOOK, {"docProps/core.xml": clean})


def _set_document_title(parts: dict[str, bytes]) -> None:
    """Give the template the «ТКП» title property.

    Word uses this property as the document name when a document is created
    from the template, so the new document is called «ТКП» while the visible
    title on the first page keeps its own wording.
    """
    core = etree.fromstring(parts["docProps/core.xml"], parser=XML_PARSER)
    title = core.find(f"{{{DC_NS}}}title")
    if title is None:
        title = etree.SubElement(core, f"{{{DC_NS}}}title")
    title.text = DOCUMENT_TITLE
    parts["docProps/core.xml"] = write_xml(core)

    app = etree.fromstring(parts["docProps/app.xml"], parser=XML_PARSER)
    vector = app.find(f"{{{EP_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if vector is not None:
        first = vector.find(f"{{{VT_NS}}}lpstr")
        if first is not None:
            first.text = DOCUMENT_TITLE
            parts["docProps/app.xml"] = write_xml(app)


def patch_template() -> None:
    """Update the single ТКП_шаблон.dotx file in place."""
    with ZipFile(TEMPLATE_DOTX) as archive:
        names = archive.namelist()
        document = etree.fromstring(archive.read("word/document.xml"), parser=XML_PARSER)
        header_names = sorted(name for name in names if re.fullmatch(r"word/header\d+\.xml", name))
        headers = {name: etree.fromstring(archive.read(name), parser=XML_PARSER) for name in header_names}
        settings = etree.fromstring(archive.read("word/settings.xml"), parser=XML_PARSER)
        styles = etree.fromstring(archive.read("word/styles.xml"), parser=XML_PARSER)
        numbering = etree.fromstring(archive.read("word/numbering.xml"), parser=XML_PARSER)
        core = archive.read("docProps/core.xml")
        app = archive.read("docProps/app.xml")

    for attached in settings.findall(W + "attachedTemplate"):
        settings.remove(attached)

    body = document.find(".//w:body", NS)
    assert body is not None
    note_paragraphs = [p for p in body.findall("w:p", NS) if "римечания к Приложению" in word_text(p)]
    if len(note_paragraphs) != 1:
        raise ValueError("Could not locate the notes after Appendix 3")
    notes = note_paragraphs[0]
    _fix_notes_paragraph(notes)

    spec_starts = document.xpath(".//w:bookmarkStart[@w:name='Spec_Table']", namespaces=NS)
    if not spec_starts:
        raise ValueError("Could not locate bookmark 'Spec_Table'")
    spec_start = spec_starts[0]
    old_spec_paragraph = spec_start.getparent()
    for name in ("Num", "Customer", "Object", "Spec_Table"):
        remove_bookmark(document, name)
    if document.xpath(".//w:bookmarkStart[@w:name='Subject']", namespaces=NS):
        remove_bookmark(document, "Subject")
    if old_spec_paragraph is not notes and not word_text(old_spec_paragraph) and old_spec_paragraph.getparent() is body:
        body.remove(old_spec_paragraph)

    # The running head is the header part that carries the proposal title; do
    # not assume it is header1 (a template may add a title-page header before
    # it). Every header part is inspected so a second running head is caught.
    running_headers = [
        name for name, header in headers.items() if "Технико-коммерческое предложение" in word_text(header)
    ]
    if len(running_headers) != 1:
        raise ValueError(f"Expected one running header, found {len(running_headers)}")
    running_header = running_headers[0]
    _apply_title_and_header_bookmarks(body, headers[running_header])

    spec_p = etree.Element(W + "p")
    add_empty_bookmark(spec_p, "Spec_Table", free_bookmark_id(document))
    body.insert(body.index(notes), spec_p)

    rework_offer_terms(body)
    add_project_duration(body)
    update_terms_wording(body)
    rename_stages(body)
    extend_appendix_list(body)
    add_reference_appendix_labels(body)
    add_document_blocks(body)
    add_mounting_scope(body)
    add_parameter_notes(body)
    add_gantt(body)
    add_terms_page(body)
    # Last, so the paragraphs the content steps cloned are normalised too.
    apply_font_policy(document, styles, numbering)
    drop_unpaired_bookmarks(document)

    parts = {
        "word/document.xml": write_xml(document),
        running_header: write_xml(headers[running_header]),
        "word/settings.xml": write_xml(settings),
        "word/styles.xml": write_xml(styles),
        "word/numbering.xml": write_xml(numbering),
        "docProps/core.xml": core,
        "docProps/app.xml": app,
    }
    _set_document_title(parts)
    parts["docProps/core.xml"] = _clear_author_metadata(parts["docProps/core.xml"])
    app_root = etree.fromstring(parts["docProps/app.xml"], parser=XML_PARSER)
    template_property = app_root.find(f"{{{EP_NS}}}Template")
    if template_property is not None and template_property.text != TEMPLATE_DOTX.name:
        template_property.text = TEMPLATE_DOTX.name
        parts["docProps/app.xml"] = write_xml(app_root)

    replace_zip_part(
        TEMPLATE_DOTX,
        parts,
        remove_members={"word/_rels/settings.xml.rels"},
    )


def inline_cell(address: str, text: str) -> etree._Element:
    cell = etree.Element(X + "c", r=address, t="inlineStr")
    etree.SubElement(etree.SubElement(cell, X + "is"), X + "t").text = text
    return cell


def preview_sheet_part(sheet_name: str = PREVIEW_SHEET) -> str:
    """Return the ZIP part holding `sheet_name`, resolved through the workbook rels.

    Addressing the part by index (for example sheet26.xml) would silently edit an
    unrelated worksheet as soon as a sheet is inserted, removed or reordered.
    """
    with ZipFile(WORKBOOK) as archive:
        book = etree.fromstring(archive.read("xl/workbook.xml"), parser=XML_PARSER)
        rels = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"), parser=XML_PARSER)

    sheets = book.xpath(".//x:sheet[@name=$name]", namespaces={"x": X_NS}, name=sheet_name)
    if len(sheets) != 1:
        raise ValueError(f"Expected one worksheet named {sheet_name!r}, found {len(sheets)}")
    rel_id = sheets[0].get(f"{{{R_NS}}}id")
    targets = rels.xpath(".//r:Relationship[@Id=$rel_id]", namespaces={"r": PKG_REL_NS}, rel_id=rel_id)
    if len(targets) != 1:
        raise ValueError(f"No relationship {rel_id!r} for worksheet {sheet_name!r}")
    target = targets[0].get("Target").lstrip("/")
    return posixpath.normpath(target if target.startswith("xl/") else posixpath.join("xl", target))


PREVIEW_CELL_RE = re.compile(r"^[A-F]\d+$")
PREVIEW_HINTS = (
    "Alt+F8: СформироватьТКП (Word) или ОбновитьСпецификациюТКП (предпросмотр)",
    "Сначала заполните позиции и количество на листах 1-17, Spare parts и SW(w.o.VAT).",
    "Берутся C/D/F/G и только количество > 0; цены, итоги и работы не переносятся.",
)
PREVIEW_HEADERS = (
    "№ п/п",
    "Наименование и техническая характеристика",
    "Артикул",
    "Ед. изм.",
    "Кол-во",
)
PREVIEW_COLUMN_WIDTHS = ((1, 7), (2, 65), (3, 27), (4, 13), (5, 12), (6, 3), (7, 78))


def _cell_has_content(cell: etree._Element) -> bool:
    """Whether a worksheet cell carries a formula, a value or inline text."""
    if cell.find(X + "f") is not None:
        return True
    value = cell.find(X + "v")
    if value is not None and (value.text or "") != "":
        return True
    inline = cell.find(X + "is")
    return inline is not None and bool("".join(inline.itertext()))


def _column_number(address: str) -> int:
    letters = re.match(r"[A-Z]+", address)
    if letters is None:
        return 0
    number = 0
    for char in letters.group(0):
        number = number * 26 + ord(char) - ord("A") + 1
    return number


def _put_inline_cell(row: etree._Element, address: str, text: str) -> None:
    """Replace `address` in `row` with an inline string, keeping column order."""
    for cell in list(row.findall(X + "c")):
        if cell.get("r") == address:
            row.remove(cell)
    cell = inline_cell(address, text)
    target = _column_number(address)
    for existing in row.findall(X + "c"):
        if _column_number(existing.get("r", "")) > target:
            row.insert(list(row).index(existing), cell)
            return
    row.append(cell)


def _ensure_sheet_row(data: etree._Element, number: int, spans: str) -> etree._Element:
    """Return row `number`, creating it in numeric order when it is missing."""
    for row in data.findall(X + "row"):
        if row.get("r") == str(number):
            row.set("spans", spans)
            return row
    row = etree.Element(X + "row", r=str(number), spans=spans)
    for following in data.findall(X + "row"):
        if int(following.get("r", "0")) > number:
            data.insert(list(data).index(following), row)
            return row
    data.append(row)
    return row


def patch_preview_sheet() -> None:
    """Initialize the preview and keep its helper marker column hidden.

    The README workflow clears A2:F after the macro has run. Excel then leaves
    the enlarged dimension and the rows behind, so the sheet is normalised
    instead of being mistaken for a sheet that still holds data. A2:F is the
    only range that must be empty: the helper notes in G1:G3 belong to the
    template and are restored here.
    """
    part = preview_sheet_part()
    with ZipFile(WORKBOOK) as archive:
        root = etree.fromstring(archive.read(part), parser=XML_PARSER)
    data = root.find(X + "sheetData")
    dimension = root.find(X + "dimension")
    assert data is not None and dimension is not None

    # Refuse to package real data even when the worksheet dimension has not
    # grown. The column check is an exact A-F address match, not a prefix test.
    for row in data.findall(X + "row"):
        if int(row.get("r", "0")) < 2:
            continue
        for cell in row.findall(X + "c"):
            if PREVIEW_CELL_RE.fullmatch(cell.get("r", "")) and _cell_has_content(cell):
                raise ValueError("The preview sheet is not empty; clear A2:F before synchronizing")

    # A2:F is empty: drop its stale cells and every row below the helper
    # notes. Excel keeps cleared cells for formatting and leaves the enlarged
    # dimension behind, so the sheet is rebuilt to the canonical A1:G3 shape.
    for row in list(data.findall(X + "row")):
        number = int(row.get("r", "0"))
        if number < 2:
            continue
        if number >= 4:
            data.remove(row)
            continue
        for cell in list(row.findall(X + "c")):
            row.remove(cell)

    first = _ensure_sheet_row(data, 1, "1:7")
    for cell in list(first.findall(X + "c")):
        first.remove(cell)
    for letter, value in zip("ABCDE", PREVIEW_HEADERS, strict=True):
        _put_inline_cell(first, letter + "1", value)
    _put_inline_cell(first, "G1", PREVIEW_HINTS[0])
    for row_num in (2, 3):
        row = _ensure_sheet_row(data, row_num, "7:7")
        for cell in list(row.findall(X + "c")):
            if _column_number(cell.get("r", "")) <= 7:
                row.remove(cell)
        _put_inline_cell(row, f"G{row_num}", PREVIEW_HINTS[row_num - 1])

    dimension.set("ref", "A1:G3")
    sheet_format = root.find(X + "sheetFormatPr")
    assert sheet_format is not None
    for old_columns in root.findall(X + "cols"):
        root.remove(old_columns)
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
    root.insert(list(root).index(sheet_format) + 1, columns)
    replace_zip_part(WORKBOOK, {part: write_xml(root)})


def embed_macro() -> None:
    source = (ROOT / "Module1.bas").read_text(encoding="utf-8").replace("\r\n", "\n")
    source = source.replace("\n", "\r\n")
    with ExcelFile(WORKBOOK) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != source.replace("\r\n", "\n").rstrip():
            book.set_module("Module1", source)
            book.save(allow_protected=True)
    # Verify what is actually on disk: the in-memory module can match the
    # source even when the save did not write it (or wrote a stale version).
    with ExcelFile(WORKBOOK) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != source.replace("\r\n", "\n").rstrip():
            raise ValueError("Embedded VBA source does not match Module1.bas")


def _sync_workbook() -> None:
    patch_preview_sheet()
    embed_macro()
    sanitize_workbook_metadata()


def _archive_signature(path: Path) -> dict[str, bytes]:
    """Every member of a ZIP asset, for a content-level comparison."""
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def check_assets() -> list[str]:
    """Run the sync against temporary copies and report which assets drifted.

    The working files are never opened for writing, so this is safe to run in
    CI and from a pre-commit hook. Returns the file names that differ from what
    the constants and Module1.bas would produce.
    """
    drifted: list[str] = []
    with TemporaryDirectory() as tmp:
        folder = Path(tmp)
        template = folder / TEMPLATE_DOTX.name
        workbook = folder / WORKBOOK.name
        shutil.copy2(TEMPLATE_DOTX, template)
        shutil.copy2(WORKBOOK, workbook)
        original_template, original_workbook = TEMPLATE_DOTX, WORKBOOK
        template_failed = workbook_failed = False
        try:
            globals()["TEMPLATE_DOTX"] = template
            globals()["WORKBOOK"] = workbook
            try:
                patch_template()
            except Exception:
                template_failed = True
            try:
                _sync_workbook()
            except Exception:
                workbook_failed = True
        finally:
            globals()["TEMPLATE_DOTX"] = original_template
            globals()["WORKBOOK"] = original_workbook
        if template_failed or _archive_signature(template) != _archive_signature(original_template):
            drifted.append(original_template.name)
        if workbook_failed or _archive_signature(workbook) != _archive_signature(original_workbook):
            drifted.append(original_workbook.name)
    return drifted


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Синхронизация ТКП_шаблон.dotx, листа Спец_ТКП и макроса Module1.bas.")
    parser.add_argument(
        "--check",
        action="store_true",
        help="не менять файлы, а проверить, что они совпадают с константами и Module1.bas",
    )
    group = parser.add_mutually_exclusive_group()
    group.add_argument(
        "--only-template",
        action="store_true",
        help="синхронизировать только ТКП_шаблон.dotx",
    )
    group.add_argument(
        "--only-workbook",
        action="store_true",
        help="синхронизировать только Gen_TKP.xlsm",
    )
    args = parser.parse_args(argv)

    if args.check:
        if args.only_template or args.only_workbook:
            parser.error("--check cannot be combined with --only-template/--only-workbook")
        drifted = check_assets()
        if drifted:
            print("Расходятся с константами: " + ", ".join(drifted))
            return 1
        print("Шаблон, лист предпросмотра и встроенный макрос синхронизированы.")
        return 0

    if args.only_template:
        patch_template()
    elif args.only_workbook:
        _sync_workbook()
    else:
        patch_template()
        _sync_workbook()
    print("Updated the .dotx template, Excel preview sheet, and embedded VBA macro.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
