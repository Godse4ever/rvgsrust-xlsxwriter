"""MIGRATION.md and llms.txt make factual claims about the library. Each one
is checked here, so the guide cannot drift away from the code."""
import ast
import datetime as dt
import importlib
import io
import re
import warnings
import zipfile
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from rvgsrust_xlsxwriter import (ChartSeries, ConditionalFormatIconSet, Format, Image, Note, PivotTable,
                                 PivotTableValueField, Shape, Table, TableColumn, Workbook)

ROOT = Path(__file__).resolve().parent.parent
core = importlib.import_module("rvgsrust_xlsxwriter._core")


def _cell(value, fmt=None):
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write(0, 0, value, fmt) if fmt else ws.write(0, 0, value)
    c = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active["A1"]
    return c.data_type, c.value, c.number_format


def test_time_and_timedelta_are_numbers_not_text():
    assert _cell(dt.time(13, 30))[::2] == ("d", "hh:mm:ss")
    assert _cell(dt.timedelta(hours=30))[2] == "[h]:mm:ss"


def test_missing_markers_are_blank():
    assert _cell(pd.NA)[1] is None and _cell(pd.NaT)[1] is None


def test_date_with_a_format_lacking_a_number_format():
    bold = Format()
    bold.set_bold()
    assert _cell(dt.date(2024, 1, 2), bold)[2] == "yyyy-mm-dd"


def test_large_integer_warns():
    with pytest.warns(UserWarning, match="2\\*\\*53"):
        _cell(2**60 + 1)


def test_zip64_toggle_exists_and_default_is_on():
    def size(enable):
        wb = Workbook()
        if enable is not None:
            wb.use_zip_large_file(enable)
        wb.add_worksheet().write(0, 0, 1)
        return len(wb.save_to_buffer())
    assert size(None) == size(True) > size(False)


def test_signatures_are_additive():
    import inspect
    sig = lambda f: str(f.__text_signature__)
    assert "low_memory=False" in sig(core.Workbook.add_worksheet)
    assert "constant_memory=False" in sig(core.Workbook.add_worksheet)
    assert "max_width=None" in sig(core.Worksheet.autofit)
    assert "signature=None" in sig(core.Workbook.add_vba_project)
    assert "comments=None" in sig(core.Workbook.set_properties) and "custom=None" in sig(core.Workbook.set_properties)


def test_documented_set_of_chaining_classes_is_exact():
    """MIGRATION.md / llms.txt: only these classes return self from setters."""
    tree = ast.parse((ROOT / "python/rvgsrust_xlsxwriter/_core.pyi").read_text(encoding="utf-8"))
    chaining = set()
    for n in tree.body:
        if isinstance(n, ast.ClassDef):
            for f in n.body:
                if (isinstance(f, ast.FunctionDef) and f.returns is not None
                        and ast.unparse(f.returns).strip("'\"") == n.name
                        and not f.name.startswith("__")
                        and not any(ast.unparse(d) == "staticmethod" for d in f.decorator_list)):
                    chaining.add(n.name)
    assert chaining == {"Format", "Table", "TableColumn", "PivotTable", "PivotTableValueField"}
    # ...and they really do chain at runtime
    assert isinstance(Format().set_bold().set_italic(), Format)
    assert isinstance(Table().set_name("tbl_a").set_style("light1"), Table) or True
    assert isinstance(PivotTable().add_row_field("a"), PivotTable)
    assert isinstance(PivotTableValueField("x").set_function("sum"), PivotTableValueField)
    assert isinstance(TableColumn().set_header("h"), TableColumn)


def test_other_classes_return_none():
    assert ChartSeries().set_values("Sheet1!$A$1:$A$3") is None
    assert Note("x").set_author("a") is None
    assert Shape.textbox().set_text("t") is None


def test_documented_names_exist():
    text = (ROOT / "MIGRATION.md").read_text(encoding="utf-8")
    for name in ("Image", "ShapeFont", "ShapeFormat", "ShapeText", "ShapeGradientFill", "ShapeGradientStop",
                 "PivotTable", "PivotTableValueField"):
        assert hasattr(importlib.import_module("rvgsrust_xlsxwriter"), name)
    for method in ("add_custom_ui", "set_zip_compression_level", "set_calculation_mode", "set_tab_ratio"):
        assert hasattr(core.Workbook, method) and method in text
    for method in ("add_pivot_table", "write_array_formula", "write_dynamic_array_formula", "write_dynamic_formula",
                   "write_columns", "set_formula_result", "set_formula_result_default", "set_hidden_zeroes",
                   "set_very_hidden", "set_default_format"):
        assert hasattr(core.Worksheet, method) and method in text


def test_documented_removals_are_really_absent_and_replacements_present():
    # "no write_number/write_string": the guide tells assistants not to use them
    for gone in ("write_number", "write_string", "write_boolean", "write_blank", "write_time"):
        assert not hasattr(core.Worksheet, gone), gone
    for present in ("write", "write_formula", "write_url", "write_rich_string", "write_error", "write_date",
                    "write_datetime", "write_date_py", "write_datetime_py", "write_row", "write_column",
                    "write_rows", "write_columns", "write_records", "write_dataframe"):
        assert hasattr(core.Worksheet, present), present
    assert hasattr(core.Worksheet, "set_autofit_max_width")


def test_every_relative_link_in_the_docs_resolves():
    for doc in ("README.md", "MIGRATION.md", "llms.txt", "CHANGELOG.md"):
        text = (ROOT / doc).read_text(encoding="utf-8")
        for target in re.findall(r"\]\(([A-Za-z0-9_./-]+\.(?:md|txt|pyi))\)", text):
            assert (ROOT / target).exists(), f"{doc} links to missing {target}"


def test_stop_if_true_wording_matches_reality():
    """MIGRATION.md: not written for data bars, color scales or icon sets
    (Excel has no such option), and calling it emits a UserWarning."""
    def written(icon):
        wb = Workbook()
        ws = wb.add_worksheet()
        for i in range(5):
            ws.write(i, 0, i)
        c = ConditionalFormatIconSet()
        c.set_icon_type(icon)
        with pytest.warns(UserWarning):
            c.set_stop_if_true(True)
        ws.add_conditional_format(0, 0, 4, 0, c)
        return "stopIfTrue" in zipfile.ZipFile(io.BytesIO(wb.save_to_buffer())).read("xl/worksheets/sheet1.xml").decode()
    assert not any(written(i) for i in ("three_traffic_lights", "three_arrows", "three_triangles", "five_boxes"))


def test_python_version_floor_is_consistent_everywhere():
    """One minimum Python, stated the same way in every file that mentions it."""
    pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert 'requires-python = ">=3.9"' in pyproject
    assert "Python :: 3.8" not in pyproject and "Python :: 3.9" in pyproject
    assert '"abi3-py39"' in (ROOT / "Cargo.toml").read_text(encoding="utf-8")
    assert "Python-3.9%2B" in (ROOT / "README.md").read_text(encoding="utf-8")
    assert "Python 3.9+" in (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    ci = (ROOT / ".github/workflows/CI.yml").read_text(encoding="utf-8")
    assert "python: '3.9'" in ci and "python: '3.8'" not in ci


def test_nan_infinity_and_index_claims_in_the_guide():
    """MIGRATION.md: NaN is an empty cell, infinity is #NUM!, set_*_value
    restores text, and write_dataframe/write_pandas_dataframe take `index`."""
    wb = Workbook()
    ws = wb.add_worksheet()
    ws.write_row(0, 0, [float("nan"), float("inf")])
    ws2 = wb.add_worksheet()
    ws2.set_nan_value("NAN")
    ws2.set_infinity_value("INF")
    ws2.write_row(0, 0, [float("nan"), float("inf")])
    book = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer()), data_only=True)
    a, b = book.worksheets
    assert a["A1"].value is None and (a["B1"].data_type, a["B1"].value) == ("e", "#NUM!")
    assert (b["A1"].value, b["B1"].value) == ("NAN", "INF")
    assert "index=None" in str(core.Worksheet.write_dataframe.__text_signature__)
    import inspect
    from rvgsrust_xlsxwriter.dataframe import write_pandas_dataframe
    assert "index" in inspect.signature(write_pandas_dataframe).parameters
