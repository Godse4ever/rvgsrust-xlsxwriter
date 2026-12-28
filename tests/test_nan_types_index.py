"""NaN/Infinity, the remaining Arrow column types, and the pandas index."""
import datetime as dt
import decimal
import io
import warnings

import numpy as np
import openpyxl
import pandas as pd
import polars as pl
import pyarrow as pa
import pytest

from rvgsrust_xlsxwriter import Format, Workbook
from rvgsrust_xlsxwriter.dataframe import write_pandas_dataframe, write_polars_dataframe

INF = float("inf")
NAN = float("nan")


def _sheet(wb, data_only=False):
    return openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer()), data_only=data_only).active


def _df(obj, **kw):
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write_dataframe(0, 0, obj, **kw)
    return _sheet(wb)


def _col(ws, c=1, rows=6):
    return [ws.cell(row=r, column=c).value for r in range(2, rows + 2)]


# ---- NaN / Infinity -----------------------------------------------------------

def test_scalar_nan_is_blank_and_infinity_is_a_num_error():
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write_row(0, 0, [1.5, NAN, INF, -INF, decimal.Decimal("NaN"), np.float32("nan")])
    ws.write(1, 0, NAN, wb.add_format())       # a formatted NaN is still empty
    s = _sheet(wb, data_only=True)
    assert s["A1"].value == 1.5 and s["B1"].value is None and s["E1"].value is None and s["F1"].value is None
    assert (s["C1"].data_type, s["C1"].value) == ("e", "#NUM!")
    assert (s["D1"].data_type, s["D1"].value) == ("e", "#NUM!")
    assert s["A2"].value is None


@pytest.mark.parametrize("make", [
    lambda v: pl.DataFrame({"x": v}),
    lambda v: pa.table({"x": pa.array(v, pa.float64())}),
    lambda v: pa.table({"x": pa.array(v, pa.float32())}),
    lambda v: pd.DataFrame({"x": v}),
])
def test_float_columns_nan_blank_inf_error(make):
    s = _df(make([1.0, NAN, INF, -INF, 2.0]))
    assert s["A2"].value == 1.0 and s["A3"].value is None and s["A6"].value == 2.0
    assert s["A4"].data_type == "f" or s["A4"].value in ("=SQRT(-1)", "#NUM!")
    wb = Workbook(); ws = wb.add_worksheet(); ws.write_dataframe(0, 0, make([1.0, NAN, INF, -INF, 2.0]))
    d = _sheet(wb, data_only=True)
    assert (d["A4"].data_type, d["A4"].value) == ("e", "#NUM!")
    assert (d["A5"].data_type, d["A5"].value) == ("e", "#NUM!")


def test_custom_nan_and_infinity_text_still_wins():
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.set_nan_value("n/a")
    ws.set_infinity_value("+inf")
    ws.write(0, 0, NAN)
    ws.write(0, 1, INF)
    ws.write(0, 2, -INF)          # no custom text for this one: stays the #NUM! error
    s = _sheet(wb, data_only=True)
    assert s["A1"].value == "n/a" and s["B1"].value == "+inf"
    assert (s["C1"].data_type, s["C1"].value) == ("e", "#NUM!")


def test_blank_nan_keeps_streaming_row_order_intact():
    wb = Workbook()
    ws = wb.add_worksheet(constant_memory=True)
    for r in range(5):
        ws.write_row(r, 0, [r, NAN if r % 2 else 1.0])
    s = _sheet(wb)
    assert [s.cell(row=r, column=1).value for r in range(1, 6)] == [0, 1, 2, 3, 4]


# ---- column types -----------------------------------------------------------------

@pytest.mark.parametrize("make", [
    lambda v: pd.DataFrame({"c": pd.Categorical(v)}),
    lambda v: pl.DataFrame({"c": v}, schema={"c": pl.Categorical}),
    lambda v: pa.table({"c": pa.array(v).dictionary_encode()}),
    lambda v: pa.table({"c": pa.array(v, pa.large_string()).dictionary_encode()}),
])
def test_categorical_columns_are_decoded_including_nulls(make):
    assert _col(_df(make(["a", "b", None, "a"])), rows=4) == ["a", "b", None, "a"]


def test_categorical_of_numbers_and_dates():
    assert _col(_df(pa.table({"n": pa.array([1, 2, 1]).dictionary_encode()})), rows=3) == [1, 2, 1]
    s = _df(pa.table({"d": pa.array([dt.date(2024, 1, 2)] * 2, pa.date32()).dictionary_encode()}))
    assert s["A2"].value == dt.datetime(2024, 1, 2) and s["A2"].number_format == "yyyy-mm-dd"


def test_decimal_columns_are_numbers():
    vals = [decimal.Decimal("123.45"), None, decimal.Decimal("-0.01")]
    for typ in (pa.decimal128(10, 2), pa.decimal256(40, 2)):
        s = _df(pa.table({"d": pa.array(vals, typ)}))
        assert [s["A2"].value, s["A3"].value, s["A4"].value] == [pytest.approx(123.45), None, pytest.approx(-0.01)]
    assert _df(pl.DataFrame({"d": [decimal.Decimal("1.10")]}))["A2"].value == pytest.approx(1.1)


@pytest.mark.parametrize("typ", [pa.time32("s"), pa.time32("ms"), pa.time64("us"), pa.time64("ns")])
def test_time_columns_are_real_times(typ):
    s = _df(pa.table({"t": pa.array([dt.time(13, 30, 15), None, dt.time(0, 0, 1)], typ)}))
    assert s["A2"].value == dt.time(13, 30, 15) and s["A3"].value is None and s["A4"].value == dt.time(0, 0, 1)
    assert s["A2"].number_format == "hh:mm:ss"


@pytest.mark.parametrize("unit", ["s", "ms", "us", "ns"])
def test_duration_columns_do_not_wrap_past_24_hours(unit):
    s = _df(pa.table({"d": pa.array([dt.timedelta(hours=30, minutes=5), None], pa.duration(unit))}))
    assert s["A2"].value == dt.timedelta(hours=30, minutes=5) and s["A3"].value is None
    assert s["A2"].number_format == "[h]:mm:ss"


def test_polars_time_and_duration_and_pandas_timedelta():
    assert _df(pl.DataFrame({"t": [dt.time(1, 2, 3)]}))["A2"].value == dt.time(1, 2, 3)
    assert _df(pl.DataFrame({"d": [dt.timedelta(hours=5)]}))["A2"].value == dt.timedelta(hours=5)
    assert _df(pd.DataFrame({"d": pd.to_timedelta(["1d", "2h"])}))["A3"].value == dt.timedelta(hours=2)


def test_null_and_float16_columns():
    s = _df(pa.table({"n": pa.nulls(3), "h": pa.array(np.array([1.5, 2.5, 3.5], dtype=np.float16))}))
    assert _col(s, 1, 3) == [None, None, None] and _col(s, 2, 3) == [1.5, 2.5, 3.5]


def test_column_formats_merge_with_time_and_duration_columns():
    bold, custom = Format(), Format()
    bold.set_bold()
    custom.set_num_format("h:mm AM/PM")
    table = pa.table({"t": pa.array([dt.time(13, 30)], pa.time64("us")), "u": pa.array([dt.time(9, 5)], pa.time64("us"))})
    s = _df(table, column_formats={"t": bold, "u": custom})
    assert s["A2"].number_format == "hh:mm:ss" and s["A2"].font.bold      # default filled in under their format
    assert s["B2"].number_format == "h:mm AM/PM"                          # their own number format wins


def test_helpers_use_the_fast_path_for_these_types_now():
    wb = Workbook()
    ws = wb.add_worksheet()
    df = pd.DataFrame({"c": pd.Categorical(["x", "y"]), "d": pd.to_timedelta(["30h", "1h"]), "n": [1.5, NAN]})
    write_pandas_dataframe(ws, df)
    s = _sheet(wb)
    assert [s["A2"].value, s["A3"].value] == ["x", "y"] and s["B2"].value == dt.timedelta(hours=30) and s["C3"].value is None
    wb = Workbook()
    write_polars_dataframe(wb.add_worksheet(), pl.DataFrame({"t": [dt.time(1, 2)], "c": pl.Series(["x"], dtype=pl.Categorical)}))
    assert _sheet(wb)["A2"].value == dt.time(1, 2)


@pytest.mark.parametrize("col", [pa.array([b"x"]), pa.array([[1, 2]]), pa.array([{"a": 1}])])
def test_types_without_an_excel_form_still_fail_loudly(col):
    with pytest.raises(TypeError, match="no Excel representation"):
        _df(pa.table({"bad": col}))


# ---- pandas index ------------------------------------------------------------------

def test_unnamed_index_is_not_written_as_a_junk_column():
    for df in (pd.DataFrame({"a": [1, 2]}, index=["r1", "r2"]), pd.DataFrame({"a": [1, 2, 3]}).iloc[[2, 0]]):
        s = _df(df)
        assert [c.value for c in s[1]] == ["a"]


def test_named_index_is_written_with_its_name():
    s = _df(pd.DataFrame({"a": [1]}, index=pd.Index(["r1"], name="id")))
    assert [c.value for c in s[1]] == ["id", "a"] and [c.value for c in s[2]] == ["r1", 1]


def test_index_true_writes_every_level_and_false_drops_all():
    df = pd.DataFrame({"a": [1]}, index=["r1"])
    assert [c.value for c in _df(df, index=True)[1]] == ["index", "a"]
    named = pd.DataFrame({"a": [1]}, index=pd.Index(["r1"], name="id"))
    assert [c.value for c in _df(named, index=False)[1]] == ["a"]
    multi = pd.DataFrame({"a": [1]}, index=pd.MultiIndex.from_tuples([("x", 1)]))
    assert [c.value for c in _df(multi, index=True)[1]] == ["level_0", "level_1", "a"]


def test_multiindex_with_one_named_level_keeps_only_that_level():
    idx = pd.MultiIndex.from_tuples([("x", 1), ("y", 2)], names=["grp", None])
    s = _df(pd.DataFrame({"a": [10, 20]}, index=idx))
    assert [c.value for c in s[1]] == ["grp", "a"] and _col(s, 1, 2) == ["x", "y"]


def test_range_index_is_never_copied_or_written():
    from rvgsrust_xlsxwriter.dataframe import _pandas_with_index_policy
    df = pd.DataFrame({"a": range(3)})
    assert _pandas_with_index_policy(df) is df and _pandas_with_index_policy(df, False) is df
    assert [c.value for c in _df(df)[1]] == ["a"]


def test_index_true_is_rejected_for_frames_that_have_none():
    with pytest.raises(ValueError, match="only applies to pandas"):
        _df(pl.DataFrame({"a": [1]}), index=True)


def test_helper_functions_take_the_same_index_argument():
    wb = Workbook()
    ws = wb.add_worksheet()
    write_pandas_dataframe(ws, pd.DataFrame({"a": [1]}, index=["r1"]), index=True)
    assert [c.value for c in _sheet(wb)[1]] == ["index", "a"]
    wb = Workbook()
    write_pandas_dataframe(wb.add_worksheet(), pd.DataFrame({"a": [1]}, index=["r1"]))
    assert [c.value for c in _sheet(wb)[1]] == ["a"]
