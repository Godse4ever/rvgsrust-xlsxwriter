"""Regression tests from the express audit: values that used to be written
as the wrong type (text instead of numbers/times), or silently altered."""
import ast
import datetime as dt
import importlib
import io
import warnings
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import polars as pl
import pytest

from rvgsrust_xlsxwriter import Workbook
from rvgsrust_xlsxwriter.dataframe import write_pandas_dataframe, write_polars_dataframe


def _cells(wb, n=1):
    ws = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    return [[(c.data_type, c.value) for c in row] for row in ws.iter_rows(max_row=n)]


def _one(value):
    wb = Workbook()
    wb.add_worksheet().write(0, 0, value)
    return _cells(wb)[0][0]


# ---- scalar classification -------------------------------------------------

def test_time_is_a_real_excel_time_not_text():
    kind, value = _one(dt.time(13, 30, 15))
    assert kind == "d" and value == dt.time(13, 30, 15)


def test_timedelta_is_a_number_with_duration_format():
    wb = Workbook()
    wb.add_worksheet().write(0, 0, dt.timedelta(days=1, hours=6))
    ws = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    c = ws["A1"]
    assert c.data_type != "s"
    assert "[h]" in c.number_format
    # 30 hours must not wrap to 06:00
    assert c.value == dt.timedelta(days=1, hours=6) or float(c.value) == pytest.approx(1.25)


@pytest.mark.parametrize("missing", [pd.NA, pd.NaT, np.datetime64("NaT"), np.timedelta64("NaT")])
def test_pandas_and_numpy_missing_markers_are_blank(missing):
    assert _one(missing)[1] is None


def test_numpy_datetime64_is_a_real_date():
    kind, value = _one(np.datetime64("2024-01-02T03:04:05"))
    assert kind == "d" and value == dt.datetime(2024, 1, 2, 3, 4, 5)


def test_pandas_timedelta_is_not_text():
    assert _one(pd.Timedelta("2 days"))[0] != "s"


# ---- 2**53 precision warning ----------------------------------------------

def test_scalar_big_int_warns():
    with pytest.warns(UserWarning, match="2\\*\\*53"):
        _one(2**60 + 1)


def test_safe_ints_do_not_warn():
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        _one(2**53)
        _one(-(2**53))


@pytest.mark.parametrize("df", [
    pd.DataFrame({"id": [2**60 + 1, 5]}),
    pl.DataFrame({"id": [2**62]}),
    pl.DataFrame({"id": pl.Series([2**64 - 1], dtype=pl.UInt64)}),
])
def test_dataframe_big_int_warns(df):
    wb = Workbook()
    ws = wb.add_worksheet()
    with pytest.warns(UserWarning, match="2\\*\\*53"):
        ws.write_dataframe(0, 0, df)


def test_dataframe_safe_ints_do_not_warn():
    wb = Workbook()
    ws = wb.add_worksheet()
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        ws.write_dataframe(0, 0, pd.DataFrame({"id": [1, 2**53, -(2**53)]}))


# ---- pandas/polars per-cell fallback --------------------------------------

def test_pandas_fallback_blanks_missing_values_and_keeps_times():
    # The time column is unsupported by the fast path, forcing the fallback.
    df = pd.DataFrame({
        "x": [1.5, np.nan],
        "n": pd.array([1, None], dtype="Int64"),
        "t": [dt.time(1, 2), dt.time(3, 4)],
    })
    wb = Workbook()
    write_pandas_dataframe(wb.add_worksheet(), df)
    rows = _cells(wb, 3)
    assert rows[2][0][1] is None          # NaN -> blank, not the text "NAN"
    assert rows[2][1][1] is None          # pd.NA -> blank, not "<NA>"
    assert rows[1][2][0] == "d"           # time is a real time, not text


def test_pandas_fallback_survives_nat():
    df = pd.DataFrame({"d": pd.to_datetime(["2024-01-01", None]),
                       "td": pd.to_timedelta(["1d", "2h"])})
    wb = Workbook()
    write_pandas_dataframe(wb.add_worksheet(), df)       # used to raise TypeError
    assert _cells(wb, 3)[2][0][1] is None


def test_polars_fallback_time_is_not_text():
    wb = Workbook()
    write_polars_dataframe(wb.add_worksheet(), pl.DataFrame({"t": [dt.time(1, 2, 3)]}))
    assert _cells(wb, 2)[1][0][0] == "d"


# ---- stubs ------------------------------------------------------------------

def test_every_runtime_method_is_declared_in_the_stub():
    """Type checkers reject calls to methods missing from _core.pyi, so a
    runtime method with no stub entry is a typing bug for every user."""
    core = importlib.import_module("rvgsrust_xlsxwriter._core")
    stub = Path(core.__file__).with_name("_core.pyi")
    tree = ast.parse(stub.read_text(encoding="utf-8"))
    declared = {
        n.name: {f.name for f in n.body if isinstance(f, ast.FunctionDef)}
        for n in tree.body if isinstance(n, ast.ClassDef)
    }
    missing = []
    for cls, methods in declared.items():
        rt = getattr(core, cls, None)
        if rt is None:
            continue
        missing += [f"{cls}.{m}" for m in dir(rt) if not m.startswith("_") and m not in methods]
    assert not missing, f"methods with no stub entry: {missing}"
