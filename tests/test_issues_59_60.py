import datetime as dt
import io

import openpyxl
import polars as pl
import pytest

from rvgsrust_xlsxwriter import Format, Workbook
from rvgsrust_xlsxwriter.dataframe import write_polars_dataframe


@pytest.mark.parametrize(
    "value", [dt.date(2024, 1, 15), dt.datetime(2024, 1, 15, 14, 30)]
)
def test_column_formats_number_format_wins_on_temporal_columns(value):
    fmt = Format()
    fmt.set_num_format("dd/mm/yyyy hh:mm")
    wb = Workbook()
    ws = wb.add_worksheet()
    write_polars_dataframe(ws, pl.DataFrame({"d": [value]}), column_formats={"d": fmt})
    cell = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active["A2"]
    assert cell.number_format == "dd/mm/yyyy hh:mm"


def test_temporal_column_format_without_number_format_keeps_default():
    fmt = Format()
    fmt.set_bold()
    wb = Workbook()
    ws = wb.add_worksheet()
    df = pl.DataFrame({"d": [dt.date(2024, 1, 15)]})
    write_polars_dataframe(ws, df, column_formats={"d": fmt})
    cell = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active["A2"]
    assert cell.number_format == "yyyy-mm-dd"
    assert cell.font.bold


def test_zip64_is_on_by_default():
    def build(enable=None):
        wb = Workbook()
        if enable is not None:
            wb.use_zip_large_file(enable)
        wb.add_worksheet().write(0, 0, 1)
        return wb.save_to_buffer()

    data = build()
    # ZIP64 entries carry extra fields, so the default output matches the
    # size of an explicit True and is larger than an explicit False.
    assert len(data) == len(build(True)) > len(build(False))
    assert openpyxl.load_workbook(io.BytesIO(data)).active["A1"].value == 1
