"""Shared helpers for the engine, CLI and packaging tests."""

from __future__ import annotations

import warnings
from pathlib import Path

import openpyxl
from pyopenvba.apps.excel import ExcelApplication

from generate_tkp import build_preview_rows, read_tkp_data

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"


def load_workbook_quiet(path: str | Path = WORKBOOK, *, data_only: bool = False):
    """Load a workbook without the openpyxl data-validation extension warning."""
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
        return openpyxl.load_workbook(path, data_only=data_only)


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


def run_both_engines(cells, *, last_row: int = 1000, require_description: bool = False, workbook=WORKBOOK):
    """Apply `cells` to the headless VBA engine and to openpyxl, then compare.

    Each cell is (sheet, A1 reference, value). `last_row` bounds the preview
    scan. With `require_description` the scan keeps rows whose description
    column is non-empty (the layout used by the Python-side engine tests);
    otherwise it stops at the first empty row number, like the VBA preview.
    """
    app = ExcelApplication.open(workbook)
    wb = load_workbook_quiet(workbook, data_only=False)
    for sheet, ref, value in cells:
        if isinstance(value, str):
            app.sheet(sheet).sheet.vba_get("Range", [ref]).vba_set("NumberFormat", "@")
        app.sheet(sheet).set_value(ref, value)
        wb[sheet][ref] = value
        if isinstance(value, str) and value.startswith("="):
            wb[sheet][ref].data_type = "s"
    app.run("ОбновитьСпецификациюТКП")
    preview = app.sheet("Спец_ТКП")
    vba = []
    for row in range(2, last_row + 1):
        values = tuple(preview.value(f"{letter}{row}") for letter in "ABCDEF")
        if require_description:
            if values[1] is None:
                continue
        elif values[0] is None:
            break
        vba.append(values)
    data = read_tkp_data(wb)
    python = build_preview_rows(data.sections)
    return normalise_preview_rows(vba), normalise_preview_rows(python), data
