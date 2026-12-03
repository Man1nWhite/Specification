"""Synchronize Module1.bas, the single .dotx template, and the Excel preview sheet.

For the template this step owns the bookmarks, the reviewed content blocks
(assumptions, the list of exclusions, the handover documents, the mounting scope,
the Gantt chart, the terms page), the number in the running head and the 12 pt
text policy. The reviewed edition of the template is the source of truth: where
the review cut a block, the step removes it instead of putting it back, and a
second run leaves the file byte for byte identical.

The work is split over three modules:

* `tools.ooxml_utils` — parts, XML, runs and paragraphs that copy the formatting
  of an example, and the vocabulary of the template;
* `tools.template_content` — the body of the reviewed template, step by step;
* this module — where the sources are, which assets they produce, the workbook
  sheet, the embedded macro, and the command line.

Run from the repository root with Python 3.10+ after installing requirements-dev.txt.
Excel and Word are not required for this packaging step.
"""

from __future__ import annotations

import sys
from pathlib import Path

# Run as a script, `tools/` is the import root; imported as a module, the
# repository root is. Both have to be on the path before the package import.
if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


import argparse
import posixpath
import shutil
from collections.abc import Iterable
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree
from pyopenvba import ExcelFile

from tools import ooxml_utils as _ooxml_utils
from tools import template_content as _template_content
from tools.ooxml_utils import (
    CP_NS,
    DC_NS,
    EP_NS,
    HEADER_PART_RE,
    NS,
    PKG_REL_NS,
    PREVIEW_COLUMNS,
    PREVIEW_DATA_CELL_RE,
    PREVIEW_HEADERS,
    PREVIEW_HINTS,
    PREVIEW_MARKER_COLUMN,
    PREVIEW_SHEET,
    R_NS,
    RUNNING_HEAD_TEXT,
    TEMPLATE_DOTX,
    VBA_MODULE,
    VT_NS,
    WORKBOOK,
    X_NS,
    XML_PARSER,
    W,
    X,
    add_empty_bookmark,
    drop_unpaired_bookmarks,
    free_bookmark_id,
    remove_bookmark,
    replace_zip_part,
    word_text,
    write_xml,
)
from tools.template_content import (
    DOCUMENT_TITLE,
    _apply_title_and_header_bookmarks,
    _fix_notes_paragraph,
    add_document_blocks,
    add_gantt,
    add_mounting_scope,
    add_parameter_notes,
    add_project_duration,
    add_reference_appendix_labels,
    add_terms_page,
    apply_font_policy,
    extend_appendix_list,
    rename_stages,
    rework_offer_terms,
    update_terms_wording,
)


def _clear_author_metadata(core_xml: bytes) -> bytes:
    """Remove personal author fields without changing unrelated properties."""
    core = etree.fromstring(core_xml, XML_PARSER)
    changed = False
    for tag in (f"{{{DC_NS}}}creator", f"{{{CP_NS}}}lastModifiedBy"):
        for element in core.findall(tag):
            if element.text:
                element.text = None
                changed = True
    return write_xml(core) if changed else core_xml


def sanitize_workbook_metadata(path: Path | None = None) -> None:
    """Clean author fields after embedding; leave other workbook parts intact."""
    path = WORKBOOK if path is None else path
    with ZipFile(path) as archive:
        core = archive.read("docProps/core.xml")
    clean = _clear_author_metadata(core)
    if clean != core:
        replace_zip_part(path, {"docProps/core.xml": clean})


def _set_document_title(parts: dict[str, bytes]) -> None:
    """Give the template the «ТКП» title property.

    Word uses this property as the document name when a document is created
    from the template, so the new document is called «ТКП» while the visible
    title on the first page keeps its own wording.
    """
    core = etree.fromstring(parts["docProps/core.xml"], XML_PARSER)
    title = core.find(f"{{{DC_NS}}}title")
    if title is None:
        title = etree.SubElement(core, f"{{{DC_NS}}}title")
    title.text = DOCUMENT_TITLE
    parts["docProps/core.xml"] = write_xml(core)

    app = etree.fromstring(parts["docProps/app.xml"], XML_PARSER)
    vector = app.find(f"{{{EP_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if vector is not None:
        first = vector.find(f"{{{VT_NS}}}lpstr")
        if first is not None:
            first.text = DOCUMENT_TITLE
            parts["docProps/app.xml"] = write_xml(app)


def running_header_part(headers: dict[str, etree._Element]) -> str:
    """The one header part that carries the running head of the proposal."""
    candidates = [name for name, root in headers.items() if RUNNING_HEAD_TEXT in word_text(root)]
    if len(candidates) != 1:
        raise ValueError(
            f"Expected the running head in exactly one header part, found {len(candidates)}"
        )
    return candidates[0]


def patch_template(path: Path | None = None) -> None:
    """Update one .dotx template in place."""
    path = TEMPLATE_DOTX if path is None else path
    with ZipFile(path) as archive:
        document = etree.fromstring(archive.read("word/document.xml"), XML_PARSER)
        headers = {
            name: etree.fromstring(archive.read(name), XML_PARSER)
            for name in archive.namelist()
            if HEADER_PART_RE.fullmatch(name)
        }
        settings = etree.fromstring(archive.read("word/settings.xml"), XML_PARSER)
        styles = etree.fromstring(archive.read("word/styles.xml"), XML_PARSER)
        numbering = etree.fromstring(archive.read("word/numbering.xml"), XML_PARSER)
        core = archive.read("docProps/core.xml")
        app = archive.read("docProps/app.xml")
    # Every header is inspected: the running head is wherever its text is, and
    # the part that carries it is the one written back.
    header_name = running_header_part(headers)
    header = headers[header_name]

    for attached in settings.findall(W + "attachedTemplate"):
        settings.remove(attached)

    body = document.find(".//w:body", NS)
    assert body is not None
    note_paragraphs = [
        p for p in body.findall("w:p", NS) if "римечания к Приложению" in word_text(p)
    ]
    if len(note_paragraphs) != 1:
        raise ValueError("Could not locate the notes after Appendix 3")
    notes = note_paragraphs[0]
    _fix_notes_paragraph(notes)

    spec_starts = document.xpath(".//w:bookmarkStart[@w:name='Spec_Table']", namespaces=NS)
    if len(spec_starts) != 1:
        raise ValueError("Could not locate bookmark 'Spec_Table'")
    old_spec_paragraph = spec_starts[0].getparent()
    for name in ("Num", "Customer", "Object", "Spec_Table"):
        remove_bookmark(document, name)
    if document.xpath(".//w:bookmarkStart[@w:name='Subject']", namespaces=NS):
        remove_bookmark(document, "Subject")
    if (
        old_spec_paragraph is not notes
        and not word_text(old_spec_paragraph)
        and old_spec_paragraph.getparent() is body
    ):
        body.remove(old_spec_paragraph)

    _apply_title_and_header_bookmarks(body, header)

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
        header_name: write_xml(header),
        "word/settings.xml": write_xml(settings),
        "word/styles.xml": write_xml(styles),
        "word/numbering.xml": write_xml(numbering),
        "docProps/core.xml": core,
        "docProps/app.xml": app,
    }
    _set_document_title(parts)
    parts["docProps/core.xml"] = _clear_author_metadata(parts["docProps/core.xml"])
    app_root = etree.fromstring(parts["docProps/app.xml"], XML_PARSER)
    template_property = app_root.find(f"{{{EP_NS}}}Template")
    if template_property is not None and template_property.text != path.name:
        template_property.text = path.name
        parts["docProps/app.xml"] = write_xml(app_root)

    replace_zip_part(path, parts, remove_members={"word/_rels/settings.xml.rels"})


def inline_cell(address: str, text: str) -> etree._Element:
    cell = etree.Element(X + "c", r=address, t="inlineStr")
    etree.SubElement(etree.SubElement(cell, X + "is"), X + "t").text = text
    return cell


def preview_sheet_part(sheet_name: str = PREVIEW_SHEET, workbook: Path | None = None) -> str:
    """Return the ZIP part holding `sheet_name`, resolved through the workbook rels.

    Addressing the part by index (for example sheet26.xml) would silently edit an
    unrelated worksheet as soon as a sheet is inserted, removed or reordered.
    """
    workbook = WORKBOOK if workbook is None else workbook
    with ZipFile(workbook) as archive:
        book = etree.fromstring(archive.read("xl/workbook.xml"), XML_PARSER)
        rels = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"), XML_PARSER)

    sheets = book.xpath(
        ".//x:sheet[@name=$name]", namespaces={"x": X_NS}, name=sheet_name
    )
    if len(sheets) != 1:
        raise ValueError(f"Expected one worksheet named {sheet_name!r}, found {len(sheets)}")
    rel_id = sheets[0].get(f"{{{R_NS}}}id")
    targets = rels.xpath(
        ".//r:Relationship[@Id=$rel_id]", namespaces={"r": PKG_REL_NS}, rel_id=rel_id
    )
    if len(targets) != 1:
        raise ValueError(f"No relationship {rel_id!r} for worksheet {sheet_name!r}")
    target = targets[0].get("Target").lstrip("/")
    return posixpath.normpath(
        target if target.startswith("xl/") else posixpath.join("xl", target)
    )


def cell_has_content(cell: etree._Element) -> bool:
    """Whether an Excel cell holds a formula, a value or an inline string."""
    if cell.find(X + "f") is not None:
        return True
    value = cell.find(X + "v")
    if value is not None and value.text is not None:
        return True
    inline = cell.find(X + "is")
    return inline is not None and "".join(inline.itertext()) != ""


def patch_preview_sheet(path: Path | None = None) -> None:
    """Initialize the preview and keep its helper marker column hidden.

    The preview is a generated sheet, so the step owns its layout: the header
    row, the three usage hints, the column widths with the hidden marker column
    and the `A1:G3` dimension. It refuses to touch the sheet while anything
    stands in `A2:F`, whatever the dimension says — and once that range is
    verified empty it normalises the sheet whatever the dimension says, because
    Excel keeps the old dimension and the cleared rows after the macro has run
    and the user has cleared the preview by hand.
    """
    path = WORKBOOK if path is None else path
    part = preview_sheet_part(workbook=path)
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read(part), XML_PARSER)
    data = root.find(X + "sheetData")
    if data is None:
        raise ValueError(f"The preview sheet {part} has no data")
    dimension = root.find(X + "dimension")
    if dimension is None:
        dimension = etree.Element(X + "dimension")
        sheet_properties = root.find(X + "sheetPr")
        root.insert(root.index(sheet_properties) + 1 if sheet_properties is not None else 0,
                    dimension)

    for row in data.findall(X + "row"):
        if int(row.get("r", "0")) < 2:
            continue
        for cell in row.findall(X + "c"):
            if PREVIEW_DATA_CELL_RE.fullmatch(cell.get("r", "")) and cell_has_content(cell):
                raise ValueError(
                    "The preview sheet is not empty; clear A2:F before synchronizing"
                )

    # Rows 2 and 3 hold the hints, so they stay; every cell of the data columns
    # below the header is gone with the check above, and a row behind them that
    # has nothing left in it goes as well.
    for row in list(data.findall(X + "row")):
        number = int(row.get("r", "0"))
        if number < 2:
            continue
        for cell in row.findall(X + "c"):
            if PREVIEW_DATA_CELL_RE.fullmatch(cell.get("r", "")):
                row.remove(cell)
        if number >= 4 and not any(cell_has_content(cell) for cell in row.findall(X + "c")):
            data.remove(row)

    header = etree.Element(X + "row", r="1", spans="1:7")
    for letter, value in zip("ABCDE", PREVIEW_HEADERS, strict=True):
        header.append(inline_cell(letter + "1", value))
    header.append(inline_cell("G1", PREVIEW_HINTS[0]))
    hints = []
    for number, hint in zip((2, 3), PREVIEW_HINTS[1:], strict=True):
        row = etree.Element(X + "row", r=str(number), spans="7:7")
        row.append(inline_cell(f"G{number}", hint))
        hints.append(row)
    for row in (header, *hints):
        existing = next(
            (old for old in data.findall(X + "row") if old.get("r") == row.get("r")), None
        )
        if existing is None:
            data.append(row)
        else:
            data.replace(existing, row)
    data[:] = sorted(data, key=lambda row: int(row.get("r", "0")))
    dimension.set("ref", "A1:G3")

    columns = root.find(X + "cols")
    if columns is None:
        columns = etree.Element(X + "cols")
        sheet_format = root.find(X + "sheetFormatPr")
        anchor = sheet_format if sheet_format is not None else data
        root.insert(root.index(anchor) + 1, columns)
    for number, width in PREVIEW_COLUMNS:
        column = next(
            (
                node
                for node in columns.findall(X + "col")
                if int(node.get("min", "0")) <= number <= int(node.get("max", "0"))
            ),
            None,
        )
        if column is None:
            column = etree.SubElement(columns, X + "col")
        column.set("min", str(number))
        column.set("max", str(number))
        column.set("width", str(width))
        column.set("customWidth", "1")
        if number == PREVIEW_MARKER_COLUMN:
            column.set("hidden", "1")
        else:
            column.attrib.pop("hidden", None)
    columns[:] = sorted(columns, key=lambda node: int(node.get("min", "0")))

    replace_zip_part(path, {part: write_xml(root)})


def embed_macro(path: Path | None = None, module: Path | None = None) -> None:
    """Keep the VBA project of the workbook identical to `module`."""
    path = WORKBOOK if path is None else path
    module = VBA_MODULE if module is None else module
    source = module.read_text(encoding="utf-8").replace("\r\n", "\n")
    source = source.replace("\n", "\r\n")
    with ExcelFile(path) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != source.replace("\r\n", "\n").rstrip():
            book.set_module("Module1", source)
            book.save(allow_protected=True)
    # Read the saved book back from disk: the in-memory state of the writer
    # cannot vouch for what ended up in the file.
    with ExcelFile(path) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != source.replace("\r\n", "\n").rstrip():
            raise ValueError("Embedded VBA source does not match Module1.bas")


def archive_parts(path: Path) -> dict[str, bytes]:
    """Every member of an OOXML package, by name."""
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


# The asset each source produces, and the steps that bring it in line. The path
# of an asset is resolved every time it is used, so a patched module global (the
# tests point it at a temporary copy) is honoured.
ASSET_STEPS = {
    "template": (lambda: TEMPLATE_DOTX, (patch_template,)),
    "workbook": (lambda: WORKBOOK, (patch_preview_sheet, embed_macro, sanitize_workbook_metadata)),
}


def _assets(assets: Iterable[str] | None) -> list[str]:
    names = list(assets) if assets is not None else list(ASSET_STEPS)
    unknown = sorted(set(names) - set(ASSET_STEPS))
    if unknown:
        raise ValueError(f"Unknown asset(s): {', '.join(unknown)}")
    return names


def check_asset(path: Path, steps: tuple) -> list[str]:
    """Run `steps` against a temporary copy of `path`.

    Returns the parts that differ from what is on disk; an empty list means the
    asset is in sync with the sources. The file itself is never written to.
    """
    with TemporaryDirectory() as tmp:
        copy = Path(tmp) / path.name
        shutil.copy2(path, copy)
        for step in steps:
            step(copy)
        synced = archive_parts(copy)
    before = archive_parts(path)
    return sorted(
        part for part in set(before) | set(synced) if before.get(part) != synced.get(part)
    )


# This module is the entry point and the namespace the tests and the README use:
# everything the helpers and the content steps define stays reachable through it,
# so `sync_assets.patch_template` and `sync_assets.WARRANTY` keep working.
for _module in (_ooxml_utils, _template_content):
    for _name in dir(_module):
        if not _name.startswith("__") and _name not in globals():
            globals()[_name] = getattr(_module, _name)


def check(assets: Iterable[str] | None = None) -> dict[str, list[str]]:
    """The assets whose content is not what the sources make of them."""
    return {
        path().name: check_asset(path(), steps)
        for path, steps in (ASSET_STEPS[name] for name in _assets(assets))
    }


def sync(assets: Iterable[str] | None = None) -> None:
    """Write the assets, all of them or only the requested ones."""
    for path, steps in (ASSET_STEPS[name] for name in _assets(assets)):
        for step in steps:
            step(path())


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Synchronize the .dotx template, the Excel preview sheet and the embedded VBA macro."
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="write nothing; exit 1 when an asset on disk differs from the sources",
    )
    parser.add_argument(
        "--only-template",
        action="store_true",
        help=f"touch only {TEMPLATE_DOTX.name}",
    )
    parser.add_argument(
        "--only-workbook",
        action="store_true",
        help=f"touch only {WORKBOOK.name}",
    )
    args = parser.parse_args(argv)
    if args.only_template and args.only_workbook:
        parser.error("--only-template and --only-workbook exclude each other")
    assets = None
    if args.only_template:
        assets = ["template"]
    elif args.only_workbook:
        assets = ["workbook"]

    if args.check:
        drifted = {name: parts for name, parts in check(assets).items() if parts}
        for name, parts in drifted.items():
            print(f"{name} is out of sync: {', '.join(parts)}", file=sys.stderr)
        if drifted:
            return 1
        print("The template and the workbook are in sync with the sources.")
        return 0
    sync(assets)
    print("Updated the .dotx template, Excel preview sheet, and embedded VBA macro.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
