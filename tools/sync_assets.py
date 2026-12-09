"""Synchronize Module1.bas, the single .dotx template, and the Excel preview sheet.

Orchestration only: the prose constants and content builders live in
template_content.py and the generic OOXML helpers in ooxml_utils.py. This module
patches the shipped assets in place, embeds the macro, normalizes the preview
sheet, and exposes the CLI (--check, --only-template, --only-workbook).

Run from the repository root with Python 3.10+ after installing requirements-dev.txt.
Excel and Word are not required for this packaging step.
"""

from __future__ import annotations

import argparse
import posixpath
import re
import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile

from lxml import etree
from openpyxl.utils import column_index_from_string
from pyopenvba import ExcelFile

# Support both `python tools/sync_assets.py` and `python -m tools.sync_assets`:
# when run as a script the repository root is not on sys.path yet.
if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tools.ooxml_utils import (
    CP_NS,
    DC_NS,
    EP_NS,
    NS,
    PKG_REL_NS,
    R_NS,
    VT_NS,
    X_NS,
    XML_PARSER,
    W,
    X,
    _preview_cell_is_empty,
    add_empty_bookmark,
    drop_unpaired_bookmarks,
    free_bookmark_id,
    inline_cell,
    preview_columns,
    remove_bookmark,
    replace_zip_part,
    word_text,
    write_xml,
)
from tools.template_content import (
    _PREVIEW_CELL_RE,
    DOCUMENT_TITLE,
    MODULE_BAS,
    PREVIEW_HEADERS,
    PREVIEW_HINTS,
    PREVIEW_SHEET,
    TEMPLATE_DOTX,
    WORKBOOK,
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


# A1:F — the five specification columns plus the hidden group-marker column.
PREVIEW_LAST_COLUMN = 6
_MERGE_REF_RE = re.compile(r"^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$")


def _preview_merge_area(ref: str) -> tuple[int, int] | None:
    """Right-most column number of a merged area, or None for a malformed ref."""
    match = _MERGE_REF_RE.match(ref.strip().upper())
    if not match:
        return None
    first, last = match.group(1), match.group(3)
    right = column_index_from_string(first) if len(first) >= len(last) else column_index_from_string(last)
    return (min(column_index_from_string(first), column_index_from_string(last)), right)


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


def patch_template(path: Path | None = None) -> None:
    """Update the single ТКП_шаблон.dotx file in place.

    `path` defaults to the shipped TEMPLATE_DOTX; passing an explicit copy keeps
    the module global untouched (used by check_assets and the tests).
    """
    path = TEMPLATE_DOTX if path is None else path
    with ZipFile(path) as archive:
        document = etree.fromstring(archive.read("word/document.xml"), XML_PARSER)
        header_names = sorted(n for n in archive.namelist() if re.match(r"word/header\d+\.xml$", n))
        headers = {n: etree.fromstring(archive.read(n), XML_PARSER) for n in header_names}
        settings = etree.fromstring(archive.read("word/settings.xml"), XML_PARSER)
        styles = etree.fromstring(archive.read("word/styles.xml"), XML_PARSER)
        numbering = etree.fromstring(archive.read("word/numbering.xml"), XML_PARSER)
        core = archive.read("docProps/core.xml")
        app = archive.read("docProps/app.xml")

    # Inspect every header, not just header1: exactly one carries the running
    # title and gets the HeaderNum bookmark and REF field. Another header that
    # also repeats the title would silently miss the field, so refuse it.
    running = [n for n, root in headers.items() if "Технико-коммерческое предложение" in word_text(root)]
    if len(running) != 1:
        raise ValueError(f"Expected one running header, found {len(running)}")
    header_name = running[0]
    header = headers[header_name]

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

    replace_zip_part(
        path,
        parts,
        remove_members={"word/_rels/settings.xml.rels"},
    )


def preview_sheet_part(sheet_name: str = PREVIEW_SHEET, path: Path | None = None) -> str:
    """Return the ZIP part holding `sheet_name`, resolved through the workbook rels.

    Addressing the part by index (for example sheet26.xml) would silently edit an
    unrelated worksheet as soon as a sheet is inserted, removed or reordered.
    """
    path = WORKBOOK if path is None else path
    with ZipFile(path) as archive:
        book = etree.fromstring(archive.read("xl/workbook.xml"), XML_PARSER)
        rels = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"), XML_PARSER)

    sheets = book.xpath(".//x:sheet[@name=$name]", namespaces={"x": X_NS}, name=sheet_name)
    if len(sheets) != 1:
        raise ValueError(f"Expected one worksheet named {sheet_name!r}, found {len(sheets)}")
    rel_id = sheets[0].get(f"{{{R_NS}}}id")
    targets = rels.xpath(".//r:Relationship[@Id=$rel_id]", namespaces={"r": PKG_REL_NS}, rel_id=rel_id)
    if len(targets) != 1:
        raise ValueError(f"No relationship {rel_id!r} for worksheet {sheet_name!r}")
    target = targets[0].get("Target").lstrip("/")
    return posixpath.normpath(target if target.startswith("xl/") else posixpath.join("xl", target))


def preview_rows() -> list[etree._Element]:
    """The canonical header row and the two hint rows of the preview sheet."""
    first = etree.Element(X + "row", r="1", spans="1:7")
    for letter, value in zip("ABCDE", PREVIEW_HEADERS, strict=True):
        first.append(inline_cell(letter + "1", value))
    first.append(inline_cell("G1", PREVIEW_HINTS[0]))
    rows = [first]
    for row_num in (2, 3):
        row = etree.Element(X + "row", r=str(row_num), spans="7:7")
        row.append(inline_cell(f"G{row_num}", PREVIEW_HINTS[row_num - 1]))
        rows.append(row)
    return rows


def patch_preview_sheet(path: Path | None = None, *, force: bool = False) -> None:
    """Initialize the preview and keep its helper marker column hidden.

    The documented workflow clears A2:F before synchronizing. Excel often keeps
    the worksheet dimension larger than A1:G3 after that and preserves the empty
    rows and the hint cells in G2:G3, so the sheet is normalized regardless of its
    current dimension: once A2:F is verified empty, its stale cells and the empty
    rows below the hints are removed and the header, hints, widths and dimension
    are rebuilt. Real data in A2:F still refuses the build.

    `force` clears whatever A2:F holds instead of refusing. The sheet is a
    generated preview, never an input, so a stale copy pasted from an older
    workbook (which is what a re-uploaded asset usually carries) must not block
    packaging: the scheduler can reproduce it with
    ``Alt+F8 → ОбновитьСпецификациюТКП`` at any time.
    """
    path = WORKBOOK if path is None else path
    part = preview_sheet_part(path=path)
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read(part), XML_PARSER)
    data = root.find(X + "sheetData")
    dimension = root.find(X + "dimension")
    assert data is not None and dimension is not None

    # Refuse to package real data: no cell in A2:F* may hold a formula, a value
    # or a non-empty inline string, whatever the worksheet dimension says.
    # `force` overrides the refusal — the cells are dropped below either way.
    if not force:
        for row in data.findall(X + "row"):
            for cell in row.findall(X + "c"):
                match = _PREVIEW_CELL_RE.match(cell.get("r", ""))
                if match and int(match.group(2)) >= 2 and not _preview_cell_is_empty(cell):
                    raise ValueError(
                        "The preview sheet is not empty; clear A2:F before synchronizing "
                        "(or pass --force-preview to discard the generated rows)"
                    )

    # A2:F is empty. Drop its stale cells and the empty rows below the hints,
    # keeping any non-empty row (the G hints, or anything outside the preview).
    for row in list(data.findall(X + "row")):
        number = int(row.get("r", "0"))
        if number >= 2:
            for cell in list(row.findall(X + "c")):
                match = _PREVIEW_CELL_RE.match(cell.get("r", ""))
                if match and int(match.group(2)) >= 2:
                    row.remove(cell)
        if number >= 4 and len(row) == 0:
            data.remove(row)

    # Rebuild the header and hint rows canonically, ahead of any surviving row.
    for row in list(data.findall(X + "row")):
        if int(row.get("r", "0")) in (1, 2, 3):
            data.remove(row)
    for offset, row in enumerate(preview_rows()):
        data.insert(offset, row)
    dimension.set("ref", "A1:G3")

    # The preview is a plain five-column table: drop every merge that reaches
    # into A1:F. A merged area left over the preview from an older revision is a
    # trap twice over — Range.ClearContents then fails with Excel error 1004
    # ("Cannot change part of a merged cell"), which aborts both macro entry
    # points, and the merged cells cannot hold the generated rows. Merges that
    # only cover helper columns to the right are kept.
    merges = root.find(X + "mergeCells")
    if merges is not None:
        kept = []
        for merge in merges.findall(X + "mergeCell"):
            area = _preview_merge_area(merge.get("ref", ""))
            if area is None or area[1] > PREVIEW_LAST_COLUMN:
                kept.append(merge)
        if not kept:
            root.remove(merges)
        else:
            for merge in list(merges.findall(X + "mergeCell")):
                merges.remove(merge)
            for merge in kept:
                merges.append(merge)
            merges.set("count", str(len(kept)))

    sheet_format = root.find(X + "sheetFormatPr")
    assert sheet_format is not None
    for old in root.findall(X + "cols"):
        root.remove(old)
    root.insert(root.index(sheet_format) + 1, preview_columns())
    replace_zip_part(path, {part: write_xml(root)})


def embed_macro(path: Path | None = None) -> None:
    path = WORKBOOK if path is None else path
    source = MODULE_BAS.read_text(encoding="utf-8").replace("\r\n", "\n")
    source = source.replace("\n", "\r\n")
    wanted = source.replace("\r\n", "\n").rstrip()
    with ExcelFile(path) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != wanted:
            book.set_module("Module1", source)
            book.save(allow_protected=True)
    # Verify against the file on disk, not the in-memory state of the writer.
    with ExcelFile(path) as book:
        if book.get_module("Module1").replace("\r\n", "\n").rstrip() != wanted:
            raise ValueError("Embedded VBA source does not match Module1.bas")


def _zip_snapshot(path: Path) -> dict[str, bytes]:
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def check_assets(*, template: bool = True, workbook: bool = True, force: bool = False) -> int:
    """Run the sync steps against temporary copies and report any drift.

    This is the CI guard for the committed assets: it exits 1 when the template
    or the workbook on disk differs from what the constants and Module1.bas
    produce, i.e. when a source was edited but `python tools/sync_assets.py` was
    not run before committing. Nothing on disk is modified. `template`/`workbook`
    narrow the check to one asset (the --only-template / --only-workbook flags).
    """
    with TemporaryDirectory() as tmp:
        template_copy = Path(tmp) / TEMPLATE_DOTX.name
        workbook_copy = Path(tmp) / WORKBOOK.name
        # The patch steps take an explicit path, so the module globals are never
        # swapped: a concurrent reader (or a test) sees the committed assets, and
        # a corrupt XML/ZIP copy reports cleanly with exit 1 instead of escaping.
        try:
            shutil.copy(TEMPLATE_DOTX, template_copy)
            shutil.copy(WORKBOOK, workbook_copy)
            template_before = _zip_snapshot(template_copy)
            workbook_before = _zip_snapshot(workbook_copy)
            if template:
                patch_template(template_copy)
            if workbook:
                patch_preview_sheet(workbook_copy, force=force)
                embed_macro(workbook_copy)
                sanitize_workbook_metadata(workbook_copy)
            template_after = _zip_snapshot(template_copy)
            workbook_after = _zip_snapshot(workbook_copy)
        except (ValueError, OSError, etree.XMLSyntaxError, BadZipFile) as exc:
            print(f"Sync failed on a clean copy: {exc}", file=sys.stderr)
            return 1

    reports = []
    if template:
        reports.append((TEMPLATE_DOTX.name, template_before, template_after))
    if workbook:
        reports.append((WORKBOOK.name, workbook_before, workbook_after))

    drifted = False
    for label, before, after in reports:
        changed = [n for n in sorted(set(before) | set(after)) if before.get(n) != after.get(n)]
        if changed:
            drifted = True
            print(f"{label} is out of sync; run `python tools/sync_assets.py`.", file=sys.stderr)
            for name in changed:
                print(f"  changed part: {name}", file=sys.stderr)
    if drifted:
        return 1
    print("Assets are in sync.")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Synchronize the ТКП template, workbook and VBA.")
    parser.add_argument(
        "--check", action="store_true", help="Verify the committed assets are in sync; exit 1 on drift (no writes)."
    )
    scope = parser.add_mutually_exclusive_group()
    parser.add_argument(
        "--force-preview",
        action="store_true",
        help="Discard generated rows left on Спец_ТКП instead of refusing to package the workbook.",
    )
    scope.add_argument("--only-template", action="store_true", help="Sync only the .dotx template.")
    scope.add_argument(
        "--only-workbook", action="store_true", help="Sync only the Excel workbook (preview sheet and embedded VBA)."
    )
    args = parser.parse_args(argv)
    template = not args.only_workbook
    workbook = not args.only_template
    if args.check:
        return check_assets(template=template, workbook=workbook, force=args.force_preview)
    if template:
        patch_template()
    if workbook:
        patch_preview_sheet(force=args.force_preview)
        embed_macro()
        sanitize_workbook_metadata()
    if template and workbook:
        print("Updated the .dotx template, Excel preview sheet, and embedded VBA macro.")
    elif template:
        print("Updated the .dotx template.")
    else:
        print("Updated the Excel preview sheet and embedded VBA macro.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
