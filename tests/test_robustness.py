"""Found by fuzzing every public method with adversarial arguments:
inputs that used to panic or abort the interpreter."""
import io
import warnings
import zipfile

import openpyxl
import pytest

from rvgsrust_xlsxwriter import Table, Workbook
from rvgsrust_xlsxwriter import _core


@pytest.mark.parametrize("method", ["set_page_breaks", "set_vertical_page_breaks"])
@pytest.mark.parametrize("breaks", [[0], [0, 0, 0], []])
def test_zero_only_page_breaks_do_not_panic(method, breaks):
    """Upstream strips 0 then unwraps the (now empty) list: [0] panicked."""
    wb = Workbook()
    ws = wb.add_worksheet()
    getattr(ws, method)(breaks)                       # used to raise PanicException
    wb.save_to_buffer()


def test_page_breaks_still_work_and_ignore_zero():
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write(0, 0, 1)
    ws.set_page_breaks([0, 5, 5, 10])
    xml = zipfile.ZipFile(io.BytesIO(wb.save_to_buffer())).read("xl/worksheets/sheet1.xml").decode()
    assert '<brk id="5"' in xml and '<brk id="10"' in xml and 'id="0"' not in xml


def test_a_rust_panic_becomes_a_normal_catchable_exception():
    """PanicException derives from BaseException, which `except Exception`
    does not catch; the guard turns it into RuntimeError."""
    with pytest.raises(RuntimeError, match="internal error in rust_xlsxwriter.*boom"):
        _core._trigger_panic("boom")
    try:
        _core._trigger_panic("boom")
    except Exception:
        pass                                             # reachable only if it is an Exception


def test_io_panics_become_oserror():
    """A full disk during a streaming write panics upstream with this text."""
    with pytest.raises(OSError, match="disk full"):
        _core._trigger_panic("Couldn't write to xml file: Os { code: 28, kind: StorageFull }")


@pytest.mark.parametrize("area", [
    (0, 0, 1048575, 16383),          # the whole sheet
    (16383, 1, 65535, 16383),        # ~800M cells: the call that aborted the fuzzer
    (0, 0, 1048575, 600),            # 629M cells
])
def test_enormous_tables_are_refused_instead_of_aborting_the_process(area):
    ws = Workbook().add_worksheet()
    with pytest.raises(ValueError, match="GB of memory"):
        ws.add_table(*area, Table())


def test_enormous_merges_are_refused_instead_of_aborting_the_process():
    ws = Workbook().add_worksheet()
    with pytest.raises(ValueError, match="GB of memory"):
        ws.merge_range(0, 0, 49999, 16383, "x")
    with pytest.raises(ValueError, match="GB of memory"):
        ws.merge_range(0, 0, 1048575, 16383, "x")


def test_normal_sized_tables_and_merges_still_work_without_warnings():
    wb = Workbook()
    ws = wb.add_worksheet()
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        ws.add_table(0, 0, 100_000, 9, Table())
        ws.merge_range(0, 12, 50, 14, "merged")
    assert openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active["M1"].value == "merged"


def test_reversed_ranges_are_measured_by_their_absolute_size():
    ws = Workbook().add_worksheet()
    with pytest.raises(ValueError):
        ws.merge_range(1048575, 16383, 0, 0, "x")


@pytest.mark.parametrize("method,formula", [("write_array_formula", "{=A1}"), ("write_dynamic_array_formula", "=A1")])
def test_enormous_array_formula_ranges_are_refused_instead_of_hanging(method, formula):
    """Upstream fills every cell of the range; the whole sheet is 17 billion."""
    ws = Workbook().add_worksheet()
    with pytest.raises(ValueError, match="GB of memory"):
        getattr(ws, method)(0, 0, 1048575, 16383, formula)


def test_normal_array_formulas_still_work():
    wb = Workbook()
    ws = wb.add_worksheet()
    for r in range(3):
        ws.write(r, 1, r + 1)
    ws.write_array_formula(0, 0, 2, 0, "{=B1:B3*2}")
    assert 't="array" ref="A1:A3"' in zipfile.ZipFile(io.BytesIO(wb.save_to_buffer())).read("xl/worksheets/sheet1.xml").decode()
