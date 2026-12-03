"""Shared fixtures for the suite: quiet workbooks, both engines, table lookup.

The generator and the macro are two implementations of one behaviour, so most
of the interesting tests are differential: the same input goes into pyopenvba
(the VBA of the shipped workbook) and into openpyxl (the Python engine), and
both previews are compared row by row. `run_both_engines()` does that once,
with the same normalisation, for every test that needs it.
"""

from __future__ import annotations

import warnings
from pathlib import Path

import openpyxl
from pyopenvba.apps.excel import ExcelApplication

from generate_tkp import build_preview_rows, read_tkp_data

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE = ROOT / "ТКП_шаблон.dotx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
NS = {"w": W_NS}

# openpyxl warns about a data-validation extension it skips in the shipped
# workbook. The extension does not affect anything the generator reads.
TELLTALE_WARNING = "Data Validation extension is not supported"


def load_workbook_quiet(source, *, data_only: bool = False):
    """`openpyxl.load_workbook` without the extension warning."""
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message=TELLTALE_WARNING)
        return openpyxl.load_workbook(source, data_only=data_only)


def workbook_pair(source=WORKBOOK):
    """The same workbook as Excel saved it (values) and wrote it (formulas)."""
    return load_workbook_quiet(source, data_only=True), load_workbook_quiet(
        source, data_only=False
    )


def normalise_preview_rows(rows):
    """Normalise preview rows from either engine so they can be compared.

    Excel returns every number as a float, so an integral quantity comes back as
    2.0 where the Python generator builds 2. Collapsing integral floats keeps the
    comparison faithful, unlike an int() cast, which would silently turn 2.9 into
    2 and hide a real difference between the engines.
    """
    normalised = []
    for num, description, article, unit, qty, marker in rows:
        if isinstance(qty, float) and qty.is_integer():
            qty = int(qty)
        normalised.append((num, description, article or "", unit, qty, marker))
    return normalised


def preview_rows(preview, first_row: int = 2) -> list[tuple]:
    """The preview cells of «Спец_ТКП», read until the first empty number cell."""
    rows = []
    for row in range(first_row, 10000):
        values = tuple(preview.value(f"{letter}{row}") for letter in "ABCDEF")
        if values[0] is None:
            break
        rows.append(values)
    return rows


def run_both_engines(cells, *, keep_formulas: bool = False, as_text: bool = True):
    """The preview of both engines for `cells` written into the shipped workbook.

    Each cell is `(sheet, ref, value)`. With `as_text`, a string is written as
    text in both engines, so that "0441504" stays an article and does not turn
    into a number. A value that opens with "=" is text as well, unless
    `keep_formulas` leaves it as a formula: the Python engine then has no saved
    result to read and has to resolve it or say so.

    Returns `(vba, python, data)`: the normalised preview rows of the macro and
    of the Python generator, plus the `TKPData` the generator read.
    """
    app = ExcelApplication.open(WORKBOOK)
    wb = load_workbook_quiet(WORKBOOK)
    for sheet, ref, value in cells:
        formula = keep_formulas and isinstance(value, str) and value.startswith("=")
        if as_text and isinstance(value, str) and not formula:
            app.sheet(sheet).sheet.vba_get("Range", [ref]).vba_set("NumberFormat", "@")
        app.sheet(sheet).set_value(ref, value)
        wb[sheet][ref] = value
        if as_text and isinstance(value, str) and not formula:
            wb[sheet][ref].data_type = "s"
    app.run("ОбновитьСпецификациюТКП")
    vba = [
        row
        for row in preview_rows(app.sheet("Спец_ТКП"))
        if row[1] is not None
    ]
    data = read_tkp_data(wb)
    python = build_preview_rows(data.sections)
    return normalise_preview_rows(vba), normalise_preview_rows(python), data


def element_text(element) -> str:
    """Every `w:t` of `element`, joined as Word shows it."""
    return "".join(t.text or "" for t in element.iter(f"{W}t"))


def rows_of(table) -> list[list[str]]:
    """The cell texts of every row; a merged row yields a single cell."""
    return [
        [
            " ".join("".join(p.itertext()) for p in cell.findall(f"{W}p")).strip()
            for cell in row.findall(f"{W}tc")
        ]
        for row in table.findall(f"{W}tr")
    ]


def find_table(body, needle: str):
    """The table under `body` whose text mentions `needle`.

    Tables are found by what they say, not by their position: inserting a table
    into the template must not silently point a test at the wrong appendix.
    """
    for table in body.findall(f"{W}tbl"):
        if needle in element_text(table):
            return table
    raise AssertionError(f"No table contains {needle!r}")
