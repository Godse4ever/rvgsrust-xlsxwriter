import datetime as dt
import io
import re
import zipfile
from decimal import Decimal

import openpyxl
import pytest

from rvgsrust_xlsxwriter import Format, Workbook


def _sheet_xml(wb):
    return zipfile.ZipFile(io.BytesIO(wb.save_to_buffer())).read(
        "xl/worksheets/sheet1.xml"
    ).decode()


def _widths(xml):
    return {int(c): float(w) for c, w in re.findall(r'<col min="(\d+)"[^>]*width="([\d.]+)"', xml)}


def test_decimal_is_written_as_a_number_cell():
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write(0, 0, Decimal("12.34"))
    ws.write_row(1, 0, [Decimal("0.1"), Decimal("-7")])
    cell = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    assert cell["A1"].value == pytest.approx(12.34)
    assert cell["A2"].data_type == "n" and cell["B2"].value == -7


def test_decimal_nan_and_infinity_do_not_corrupt_the_file():
    wb = Workbook()
    ws = wb.add_worksheet()
    for r, v in enumerate([Decimal("NaN"), Decimal("Infinity"), float("nan")]):
        ws.write(r, 0, v)
    openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer()))  # still loads


def test_autofit_uses_the_number_format_width():
    # Without enhanced_autofit this long date format got a ~10.7 wide column
    # (too narrow, Excel shows ####).
    long_date = Format()
    long_date.set_num_format("dddd, mmmm d, yyyy")
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write(0, 0, dt.date(2024, 6, 21), long_date)
    ws.autofit()
    assert _widths(_sheet_xml(wb))[1] >= 17


def test_autofit_currency_is_wider_than_plain_number():
    money = Format()
    money.set_num_format("$#,##0.00;[Red]-$#,##0.00")
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write(0, 0, 1234567.891, money)
    ws.write(0, 1, 1234567.891)
    ws.autofit()
    w = _widths(_sheet_xml(wb))
    assert w[1] > w[2]
