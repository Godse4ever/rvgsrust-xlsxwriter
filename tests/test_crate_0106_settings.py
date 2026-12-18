import io

import openpyxl
import pytest

from rvgsrust_xlsxwriter import Workbook


def _load(wb):
    return openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer()))


@pytest.mark.parametrize("level", [1, 6, 9])
def test_zip_compression_level_roundtrips(level):
    wb = Workbook()
    wb.set_zip_compression_level(level)
    ws = wb.add_worksheet()
    ws.write(0, 0, "x" * 1000)
    assert _load(wb).active["A1"].value == "x" * 1000


def test_lower_compression_level_is_not_smaller():
    def size(level):
        wb = Workbook()
        wb.set_zip_compression_level(level)
        ws = wb.add_worksheet()
        for r in range(2000):
            ws.write(r, 0, f"row {r % 50} some repeated text {r % 7}")
        return len(wb.save_to_buffer())

    assert size(1) >= size(9)


@pytest.mark.parametrize("level", [0, 10])
def test_zip_compression_level_out_of_range(level):
    with pytest.raises(ValueError):
        Workbook().set_zip_compression_level(level)


def test_calculation_mode():
    wb = Workbook()
    wb.set_calculation_mode("Manual")
    wb.add_worksheet().write(0, 0, 1)
    z = __import__("zipfile").ZipFile(io.BytesIO(wb.save_to_buffer()))
    assert 'calcMode="manual"' in z.read("xl/workbook.xml").decode()
    with pytest.raises(ValueError):
        Workbook().set_calculation_mode("sometimes")


def test_tab_ratio():
    wb = Workbook()
    wb.set_tab_ratio(800 // 10)
    wb.add_worksheet().write(0, 0, 1)
    z = __import__("zipfile").ZipFile(io.BytesIO(wb.save_to_buffer()))
    assert 'tabRatio="800"' in z.read("xl/workbook.xml").decode()
    with pytest.raises(ValueError):
        Workbook().set_tab_ratio(101)


def test_hidden_zeroes():
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.set_hidden_zeroes()
    ws.write(0, 0, 0)
    z = __import__("zipfile").ZipFile(io.BytesIO(wb.save_to_buffer()))
    assert 'showZeros="0"' in z.read("xl/worksheets/sheet1.xml").decode()


def test_missing_tempdir_is_oserror(tmp_path):
    # TempFileError (rust_xlsxwriter 0.101+) maps to OSError, not ValueError.
    with pytest.raises(OSError):
        Workbook().set_tempdir(str(tmp_path / "does" / "not" / "exist"))
