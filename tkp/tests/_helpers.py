"""Shared test utilities for the ТКП generator test-suite (acceptance #13).

The VBA and Python engines are exercised against the same inputs and compared
row-for-row. These helpers keep that comparison faithful (integral floats from
Excel collapse to ints, a fractional quantity is never truncated), silence the
noisy openpyxl warning about the workbook's data-validation extension, and run
both engines from a single place so the differential tests cannot drift apart.
"""

import signal
from contextlib import contextmanager
from pathlib import Path

import openpyxl
from pyopenvba.apps.excel import ExcelApplication

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "Gen_TKP.xlsm"
TEMPLATE = ROOT / "ТКП_шаблон.dotx"


def load_workbook_quiet(path=WORKBOOK, *, data_only=False, **kwargs):
    """Load a workbook without the noisy data-validation-extension warning."""
    import warnings

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
        return openpyxl.load_workbook(path, data_only=data_only, **kwargs)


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


def _preview_rows(app, last_row):
    preview = app.sheet("Спец_ТКП")
    values = [tuple(preview.value(f"{letter}{row}") for letter in "ABCDEF") for row in range(2, last_row)]
    return [v for v in values if v[1] is not None]


@contextmanager
def _vba_timeout(seconds):
    """Bound one pyOpenVBA run: a hung interpreter fails in `seconds`, not in
    the 45-minute CI job. No-op off the main thread / without SIGALRM (Windows).
    Each run takes ~20 s on a normal runner, so 240 s leaves headroom."""
    import threading

    if seconds is None or not hasattr(signal, "SIGALRM") or threading.current_thread() is not threading.main_thread():
        yield
        return

    def _raise(signum, frame):
        raise TimeoutError(f"pyOpenVBA did not finish within {seconds}s")

    previous_handler = signal.getsignal(signal.SIGALRM)
    previous_timer = signal.setitimer(signal.ITIMER_REAL, seconds)
    signal.signal(signal.SIGALRM, _raise)
    try:
        yield
    finally:
        signal.setitimer(signal.ITIMER_REAL, 0)
        signal.signal(signal.SIGALRM, previous_handler)
        if previous_timer[0] > 0:
            signal.setitimer(signal.ITIMER_REAL, previous_timer[0], previous_timer[1])


def run_both_engines(cells=None, *, edits=None, last_row=60, book=WORKBOOK, vba_timeout=240):
    """Apply the same input to both engines and return (vba, python, data).

    `cells` is a sheet -> {address: value} mapping written before the run; `edits`
    is a list of (sheet, row, description, article, quantity) tuples written into
    C/D/G. `book` is the workbook to open (a temporary copy with renamed sheets,
    for instance). Both preview row lists are normalised for comparison; `data`
    is the Python TKPData (issues, sections, preview rows) for the caller that
    needs it. Neither engine writes to disk: pyopenvba interprets the VBA in
    memory and openpyxl only mutates the loaded workbook.
    """
    from generate_tkp import build_preview_rows, read_tkp_data

    def write_vba(sheet, address, value):
        source = app.sheet(sheet)
        # Text values stay text in Excel too: a description or article that
        # starts with "=" must not be evaluated as a formula.
        if isinstance(value, str):
            source.sheet.vba_get("Range", [address]).vba_set("NumberFormat", "@")
        source.set_value(address, value)

    def write_python(ws, address, value):
        ws[address] = value
        if isinstance(value, str) and value.startswith("="):
            ws[address].data_type = "s"

    # VBA engine (headless Excel interpreter).
    with _vba_timeout(vba_timeout):
        app = ExcelApplication.open(book)
        for sheet, values in (cells or {}).items():
            for address, value in values.items():
                write_vba(sheet, address, value)
        for sheet, row, description, article, qty in edits or []:
            write_vba(sheet, f"C{row}", description)
            write_vba(sheet, f"D{row}", article)
            write_vba(sheet, f"G{row}", qty)
        app.run("ОбновитьСпецификациюТКП")
        vba_rows = normalise_preview_rows(_preview_rows(app, last_row))

    # Python engine on the same data.
    wb = load_workbook_quiet(book, data_only=False)
    for sheet, values in (cells or {}).items():
        for address, value in values.items():
            write_python(wb[sheet], address, value)
    for sheet, row, description, article, qty in edits or []:
        ws = wb[sheet]
        write_python(ws, f"C{row}", description)
        write_python(ws, f"D{row}", article)
        write_python(ws, f"G{row}", qty)
    data = read_tkp_data(wb)
    wb.close()
    py_rows = normalise_preview_rows(build_preview_rows(data.sections))
    return vba_rows, py_rows, data
