import io
import zipfile

import openpyxl
import pytest

from rvgsrust_xlsxwriter import PivotTable, PivotTableValueField, Workbook

ROWS = [
    ("Region", "Product", "Volume", "Price"),
    ("East", "Apple", 10, 1.5),
    ("East", "Pear", 20, 2.5),
    ("West", "Apple", 30, 1.5),
    ("West", "Pear", 40, 2.5),
]


def _book(build_pivot, sheet_kwargs=None):
    wb = Workbook()
    data = wb.add_worksheet("Data")
    for r, row in enumerate(ROWS):
        for c, v in enumerate(row):
            data.write(r, c, v)
    pivot_ws = wb.add_worksheet("Pivot")
    pivot_ws.add_pivot_table(2, 0, build_pivot())
    return wb


def _zip(wb):
    return zipfile.ZipFile(io.BytesIO(wb.save_to_buffer()))


def _basic():
    return (
        PivotTable()
        .set_data_source("Data!A1:D5")
        .add_row_field("Region")
        .add_column_field("Product")
        .add_value_field(PivotTableValueField("Volume"))
    )


def test_pivot_table_parts_are_written():
    names = _zip(_book(_basic)).namelist()
    assert any(n.startswith("xl/pivotTables/pivotTable") for n in names)
    assert any(n.startswith("xl/pivotCache/pivotCacheDefinition") for n in names)


def test_pivot_table_file_loads_in_openpyxl():
    wb = openpyxl.load_workbook(io.BytesIO(_book(_basic).save_to_buffer()))
    assert len(wb["Pivot"]._pivots) == 1
    assert wb["Pivot"]._pivots[0].name


def test_value_field_options():
    def build():
        return (
            PivotTable()
            .set_data_source("Data!A1:D5")
            .add_row_field("Region")
            .add_filter_field("Product")
            .add_value_field(
                PivotTableValueField("Volume")
                .set_function("Average")
                .set_custom_name("Avg volume")
                .set_num_format("0.00")
            )
            .set_style("medium9")
            .set_layout("tabular")
            .set_row_grand_totals(False)
            .set_column_grand_totals(False)
        )

    z = _zip(_book(build))
    xml = next(
        z.read(n).decode() for n in z.namelist() if n.startswith("xl/pivotTables/pivotTable")
    )
    assert 'subtotal="average"' in xml
    assert 'name="Avg volume"' in xml
    assert "PivotStyleMedium9" in xml
    assert 'rowGrandTotals="0"' in xml and 'colGrandTotals="0"' in xml


@pytest.mark.parametrize(
    "call",
    [
        lambda: PivotTable().set_style("rainbow"),
        lambda: PivotTable().set_layout("diagonal"),
        lambda: PivotTableValueField("Volume").set_function("median"),
    ],
)
def test_bad_enum_strings_raise_value_error(call):
    with pytest.raises(ValueError):
        call()


def test_invalid_pivot_table_raises_value_error():
    wb = Workbook()
    ws = wb.add_worksheet()
    with pytest.raises(ValueError):
        ws.add_pivot_table(0, 0, PivotTable())  # no source, no fields


def test_unknown_field_name_raises_value_error():
    def build():
        return (
            PivotTable()
            .set_data_source("Data!A1:D5")
            .add_row_field("Nope")
            .add_value_field(PivotTableValueField("Volume"))
        )

    with pytest.raises(ValueError):
        _book(build).save_to_buffer()


def test_add_custom_ui(tmp_path):
    ui = tmp_path / "customUI14.xml"
    ui.write_text(
        '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">'
        "<ribbon><tabs><tab id=\"t\" label=\"T\"/></tabs></ribbon></customUI>"
    )
    wb = Workbook()
    wb.add_custom_ui(str(ui))
    wb.add_worksheet().write(0, 0, 1)
    names = _zip(wb).namelist()
    assert any("customUI" in n for n in names)


def test_add_custom_ui_missing_file_is_oserror(tmp_path):
    with pytest.raises(OSError):
        Workbook().add_custom_ui(str(tmp_path / "nope.xml"))
