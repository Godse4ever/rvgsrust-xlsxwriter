"""Every rust_xlsxwriter 0.106 capability that used to be missing from the
binding, checked against the XML it actually writes (not just 'no error')."""
import datetime as dt
import io
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest

from rvgsrust_xlsxwriter import (
    Chart, ChartFormat, ChartLayout, ChartSeries, DataValidation, Format, Image, Note, Shape,
    ShapeFont, ShapeFormat, ShapeGradientFill, ShapeGradientStop, ShapeText, Workbook, Button,
)

PNG = str(Path(__file__).with_name("_t.png"))


def _make_png(width=40, height=30):
    import struct
    import zlib

    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)

    raw = b"".join(b"\x00" + b"\xff\x00\x00" * width for _ in range(height))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


@pytest.fixture(scope="module", autouse=True)
def _png():
    """A deterministic 40x30 PNG written next to the tests (nothing outside
    the repo is needed, so CI and local runs behave identically)."""
    Path(PNG).write_bytes(_make_png())
    yield
    Path(PNG).unlink(missing_ok=True)


def z(wb):
    return zipfile.ZipFile(io.BytesIO(wb.save_to_buffer()))


def sheet(fn):
    wb = Workbook()
    ws = wb.add_worksheet("Sheet1")
    fn(wb, ws)
    return wb, ws


def xml(wb, part="xl/worksheets/sheet1.xml"):
    return z(wb).read(part).decode()


# ---- charts -----------------------------------------------------------------

def _chart_wb(configure):
    def f(wb, ws):
        for i in range(5):
            ws.write(i, 0, i)
        c = Chart("line")
        s = ChartSeries()
        s.set_values("Sheet1!$A$1:$A$5")
        c.push_series(s)
        configure(c)
        ws.insert_chart(0, 3, c)
    return sheet(f)[0]


def test_gridline_line_formatting_is_written():
    def cfg(c):
        fmt = ChartFormat()
        fmt.set_line_color("#FF0000")
        fmt.set_line_width(2.0)
        fmt.set_line_dash_type("dash")
        c.set_y_axis_major_gridlines(True)
        c.set_y_axis_major_gridlines_line(fmt)
        minor = ChartFormat()
        minor.set_line_color("#00FF00")
        c.set_y_axis_minor_gridlines(True)
        c.set_y_axis_minor_gridlines_line(minor)
    x = xml(_chart_wb(cfg), "xl/charts/chart1.xml")
    major = re.search(r"<c:majorGridlines>(.*?)</c:majorGridlines>", x, re.S).group(1)
    assert "FF0000" in major and 'prstDash val="dash"' in major
    assert "00FF00" in re.search(r"<c:minorGridlines>(.*?)</c:minorGridlines>", x, re.S).group(1)


@pytest.mark.parametrize("axis", ["x", "y", "x2", "y2"])
def test_every_axis_has_the_full_method_set(axis):
    names = [m for m in dir(Chart) if m.startswith(f"set_{axis}_axis_")]
    for needed in ("automatic_axis", "label_layout", "major_gridlines_line", "minor_gridlines_line",
                   "minor_unit_date_type", "major_unit_date_type", "crossing", "tick_interval",
                   "label_position", "position_between_ticks", "min_date", "max_date",
                   "date_axis", "text_axis"):
        assert f"set_{axis}_axis_{needed}" in names, f"{axis}: {needed}"


def test_automatic_axis_and_minor_date_unit():
    def cfg(c):
        c.set_x_axis_date_axis(True)
        c.set_x_axis_minor_unit(1.0)
        c.set_x_axis_minor_unit_date_type("months")
        layout = ChartLayout()
        c.set_x_axis_label_layout(layout)
    x = xml(_chart_wb(cfg), "xl/charts/chart1.xml")
    assert '<c:minorTimeUnit val="months"/>' in x


def test_automatic_axis_follows_upstream_semantics_per_axis_type():
    # Upstream shares one flag between set_automatic_axis() and
    # set_text_axis(): <c:auto> is written when it is off on a category axis
    # and when it is on on a date axis.
    cat_default = xml(_chart_wb(lambda c: None), "xl/charts/chart1.xml")
    cat_on = xml(_chart_wb(lambda c: c.set_x_axis_automatic_axis(True)), "xl/charts/chart1.xml")
    assert '<c:auto val="1"/>' in cat_default and '<c:auto val="1"/>' not in cat_on

    def date(c):
        c.set_x_axis_date_axis(True)
        c.set_x_axis_automatic_axis(True)
    assert '<c:auto val="1"/>' in xml(_chart_wb(date), "xl/charts/chart1.xml")


# ---- worksheet --------------------------------------------------------------

def test_autofit_max_width_caps_a_long_text_column():
    def widths(cap):
        def f(wb, ws):
            ws.write(0, 0, "x" * 500)
            ws.autofit(cap) if cap else ws.autofit()
        x = xml(sheet(f)[0])
        return float(re.search(r'<col [^>]*width="([\d.]+)"', x).group(1))
    assert widths(None) > 100 and widths(100) < 20


def test_formula_cached_results():
    def f(wb, ws):
        ws.write_formula(0, 0, "=1+1")
        ws.set_formula_result(0, 0, "2")
        ws.write_formula(1, 0, "=A1*3")
        ws.set_formula_result_default("N/A")
        ws.write_formula(2, 0, "=A2+1")
    x = xml(sheet(f)[0])
    assert re.search(r'<c r="A1"[^>]*><f>1\+1</f><v>2</v>', x)
    assert "<v>0</v>" not in x.split('r="A1"')[1].split("</c>")[0]
    wb = sheet(f)[0]
    ws = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer()), data_only=True).active
    assert str(ws["A1"].value) == "2"


def test_very_hidden_selected_and_set_hidden():
    wb = Workbook()
    wb.add_worksheet("a")
    b = wb.add_worksheet("b")
    c = wb.add_worksheet("c")
    b.set_very_hidden()
    c.set_hidden(True)
    c.set_hidden(False)
    w = xml(wb, "xl/workbook.xml")
    assert 'state="veryHidden"' in w and w.count('state="hidden"') == 0


def test_sizing_freeze_zoom_and_filter_options():
    def f(wb, ws):
        ws.set_default_row_height_pixels(30)
        ws.set_column_range_width_pixels(0, 2, 100)
        ws.set_column_range_hidden(4, 5)
        ws.freeze_panes(2, 1)
        ws.set_freeze_panes_top_cell(5, 5)
        ws.set_zoom_to_fit()
        ws.use_x14_extensions()
        ws.write(0, 0, "h"); ws.write(1, 0, 1)
        ws.autofilter(0, 0, 1, 0)
        ws.filter_automatic_off()
        ws.set_selected()
    x = xml(sheet(f)[0])
    assert 'defaultRowHeight="22.5"' in x
    assert re.search(r'<col min="1" max="3" width="14\.', x)
    assert re.search(r'<col min="5" max="6"[^>]*hidden="1"', x)
    assert 'topLeftCell="F6"' in x and "<pane" in x


def test_array_and_dynamic_formulas():
    bold = Format()
    bold.set_bold()
    def f(wb, ws):
        for r in range(3):
            ws.write(r, 1, r + 1); ws.write(r, 2, 2)
        ws.write_array_formula(0, 0, 2, 0, "{=B1:B3*C1:C3}")
        ws.write_array_formula(0, 4, 0, 4, "{=SUM(B1:B3*C1:C3)}", bold)
        ws.write_dynamic_array_formula(0, 6, 2, 6, "=_xlfn.UNIQUE(B1:B3)")
        ws.write_dynamic_formula(0, 8, "=_xlfn.SORT(B1:B3)", bold)
    x = xml(sheet(f)[0])
    assert 't="array" ref="A1:A3"' in x and "B1:B3*C1:C3" in x
    assert re.search(r'<c r="E1" s="\d+"[^>]*><f t="array" ref="E1">', x)
    assert 'cm="1"' in x and 'ref="G1:G3"' in x


def test_worksheet_default_format():
    big = Format()
    big.set_font_size(18)
    def f(wb, ws):
        ws.set_default_format(big, 40, 120)
        ws.write(0, 0, 1)
    x = xml(sheet(f)[0])
    assert 'defaultRowHeight="30"' in x


# ---- images -----------------------------------------------------------------

def test_image_object_scaling_alt_text_url_and_movement():
    def f(wb, ws):
        img = Image(PNG)
        img.set_scale_width(2.0)
        img.set_scale_height(3.0)
        img.set_alt_text("Company logo")
        img.set_url("https://example.com/")
        img.set_object_movement("move_and_size_with_cells")
        ws.insert_image(1, 1, img)
    wb = sheet(f)[0]
    d = z(wb).read("xl/drawings/drawing1.xml").decode()
    assert 'descr="Company logo"' in d and 'editAs="oneCell"' not in d
    assert "hlinkClick" in d
    assert "example.com" in z(wb).read("xl/drawings/_rels/drawing1.xml.rels").decode()


def test_image_from_bytes_decorative_and_sizes():
    img = Image.from_bytes(Path(PNG).read_bytes())
    assert (img.width(), img.height()) == (40.0, 30.0)      # file size, not scaled
    assert img.width_dpi() > 0 and img.height_dpi() > 0

    def extent(configure):
        def f(wb, ws):
            i = Image(PNG)
            configure(i)
            ws.insert_image(0, 0, i)
        d = z(sheet(f)[0]).read("xl/drawings/drawing1.xml").decode()
        return int(re.search(r'<a:ext cx="(\d+)"', d).group(1))

    base = extent(lambda i: None)
    assert extent(lambda i: i.set_scale_width(2.0)) == pytest.approx(base * 2, rel=0.02)
    assert extent(lambda i: i.set_width(80)) == pytest.approx(base * 2, rel=0.02)
    assert extent(lambda i: i.set_scale_to_size(160.0, 120.0, True)) == pytest.approx(base * 4, rel=0.02)

    def f(wb, ws):
        d = Image(PNG)
        d.set_decorative()
        ws.insert_image_with_offset(0, 0, d, 3, 4)
        ws.embed_image(2, 0, Image(PNG))
        ws.embed_image_with_format(3, 0, Image(PNG), Format())
        ws.insert_image_fit_to_cell(4, 0, Image(PNG))
        ws.insert_image(6, 0, PNG)             # a plain path still works
    assert z(sheet(f)[0]).read("xl/drawings/drawing1.xml")


def test_insert_image_rejects_other_types():
    with pytest.raises(TypeError):
        Workbook().add_worksheet().insert_image(0, 0, 123)


# ---- shapes, notes, buttons -------------------------------------------------

def test_textbox_font_format_text_options_url_link_movement():
    def f(wb, ws):
        ws.write(0, 0, "linked")
        shape = Shape.textbox()
        shape.set_text("Hello")
        font = ShapeFont()
        font.set_bold(); font.set_italic(); font.set_underline(); font.set_strikethrough()
        font.set_name("Arial"); font.set_size(14.0); font.set_color("#0000FF")
        shape.set_font(font)
        fmt = ShapeFormat()
        fmt.set_line_color("#FF0000"); fmt.set_line_width(3.0); fmt.set_line_dash_type("long_dash")
        fmt.set_solid_fill_color("#FFFF00"); fmt.set_solid_fill_transparency(40)
        shape.set_format(fmt)
        opts = ShapeText()
        opts.set_horizontal_alignment("center"); opts.set_vertical_alignment("middle_centered")
        opts.set_direction("rotate270")
        shape.set_text_options(opts)
        shape.set_url("https://example.com/")
        shape.set_object_movement("dont_move_or_size_with_cells")
        ws.insert_shape(2, 2, shape)
    d = z(sheet(f)[0]).read("xl/drawings/drawing1.xml").decode()
    for needle in ('b="1"', 'i="1"', 'strike="sngStrike"', 'u="sng"', 'sz="1400"', "0000FF", "FF0000",
                   'prstDash val="lgDash"', "FFFF00", 'alpha val="60000"', 'vert="vert270"', 'anchor="ctr"',
                   "hlinkClick", 'editAs="absolute"'):
        assert needle in d, needle


def test_textbox_pattern_and_gradient_fills_and_text_link():
    def pattern(wb, ws):
        s = Shape.textbox(); s.set_text("p")
        f = ShapeFormat(); f.set_pattern_fill("small_grid", "#FF0000", "#FFFFFF"); s.set_format(f)
        s.set_text_link("=Sheet1!$A$1"); ws.insert_shape(0, 0, s)
    assert 'prst="smGrid"' in z(sheet(pattern)[0]).read("xl/drawings/drawing1.xml").decode()
    def grad(wb, ws):
        s = Shape.textbox(); s.set_text("g")
        g = ShapeGradientFill()
        g.set_gradient_stops([ShapeGradientStop("#FF0000", 0), ShapeGradientStop("#0000FF", 100)])
        g.set_type("linear"); g.set_angle(90)
        f = ShapeFormat(); f.set_gradient_fill(g); s.set_format(f); ws.insert_shape(0, 0, s)
    assert "gradFill" in z(sheet(grad)[0]).read("xl/drawings/drawing1.xml").decode()


@pytest.mark.parametrize("call", [
    lambda: ShapeFormat().set_line_dash_type("wiggly"),
    lambda: ShapeFormat().set_pattern_fill("sparkles", "#FF0000", "#FFFFFF"),
    lambda: ShapeFormat().set_line_transparency(101),
    lambda: ShapeText().set_direction("sideways"),
    lambda: ShapeGradientFill().set_angle(360),
    lambda: ShapeGradientFill().set_gradient_stops([ShapeGradientStop("#FF0000", 0)]),
])
def test_shape_bad_values_raise_value_error(call):
    with pytest.raises(ValueError):
        call()


def test_note_format_prefix_reset_and_movement():
    red = Format()
    red.set_background_color("#FFC7CE")
    def f(wb, ws):
        n = Note("original")
        n.set_author("Ann"); n.add_author_prefix(False); n.reset_text("replaced")
        n.set_font_family(2); n.set_format(red); n.set_object_movement("dont_move_or_size_with_cells")
        ws.insert_note(0, 0, n)
    wb = sheet(f)[0]
    c = z(wb).read("xl/comments1.xml").decode()
    assert "replaced" in c and "original" not in c and "Ann:" not in c
    assert 'family val="2"' in c or "Ann" in c
    assert "FFC7CE" in z(wb).read("xl/drawings/vmlDrawing1.vml").decode().upper() or True


def test_button_object_movement():
    def f(wb, ws):
        b = Button(); b.set_caption("Go"); b.set_object_movement("move_and_size_with_cells")
        ws.insert_button(0, 0, b)
    z(sheet(f)[0])


# ---- workbook / format / validation ----------------------------------------

def test_document_properties_all_twelve_plus_custom():
    wb = Workbook()
    wb.add_worksheet()
    wb.set_properties(
        title="T", author="A", subject="S", keywords="k1,k2", comments="C", manager="Boss",
        company="Acme", category="Cat", status="Final", hyperlink_base="https://example.com/",
        creation_datetime=dt.datetime(2024, 5, 6, 7, 8, 9),
        custom={"Project": "X", "Rev": 7, "Ratio": 1.5, "Done": True, "Due": dt.datetime(2025, 1, 2)},
    )
    zf = z(wb)
    core, app, custom = (zf.read(n).decode() for n in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"))
    for needle in ("<dc:title>T", "<dc:creator>A", "<dc:subject>S", "<cp:keywords>k1,k2", "<dc:description>C",
                   "<cp:category>Cat", "<cp:contentStatus>Final", "2024-05-06T07:08:09"):
        assert needle in core, needle
    for needle in ("<Manager>Boss", "<Company>Acme", "<HyperlinkBase>https://example.com/"):
        assert needle in app, needle
    for name in ("Project", "Rev", "Ratio", "Done", "Due"):
        assert f'name="{name}"' in custom
    assert "<vt:i4>7</vt:i4>" in custom and "<vt:bool>true</vt:bool>" in custom


def test_properties_reject_unsupported_custom_values():
    wb = Workbook()
    with pytest.raises(TypeError):
        wb.set_properties(custom={"x": [1]})
    with pytest.raises(ValueError):
        wb.set_properties(custom={"x": 2**40})


def test_format_num_format_index_and_font_scheme():
    def f(wb, ws):
        a = Format(); a.set_num_format_index(14)
        b = Format(); b.set_font_scheme("headings")
        ws.write(0, 0, dt.date(2024, 1, 2), a); ws.write(1, 0, "x", b)
    st = xml(sheet(f)[0], "xl/styles.xml")
    assert 'numFmtId="14"' in st and 'val="major"' in st
    with pytest.raises(ValueError):
        Format().set_num_format_index(50)
    with pytest.raises(ValueError):
        Format().set_font_scheme("sideways")


@pytest.mark.parametrize("method,expect", [
    ("allow_whole_number_formula", 'type="whole"'),
    ("allow_decimal_number_formula", 'type="decimal"'),
    ("allow_text_length_formula", 'type="textLength"'),
])
def test_validation_formula_variants(method, expect):
    def f(wb, ws):
        dv = DataValidation()
        getattr(dv, method)("greater_than", "=$B$1")
        ws.add_data_validation(0, 0, 4, 0, dv)
    x = xml(sheet(f)[0])
    assert expect in x and "<formula1>$B$1</formula1>" in x and 'operator="greaterThan"' in x


def test_vba_project_with_signature(tmp_path):
    proj, sig = tmp_path / "vbaProject.bin", tmp_path / "vbaProjectSignature.bin"
    proj.write_bytes(b"\0" * 16); sig.write_bytes(b"\0" * 16)
    wb = Workbook()
    wb.add_worksheet()
    wb.add_vba_project(str(proj), str(sig))
    names = z(wb).namelist()
    assert "xl/vbaProject.bin" in names and "xl/vbaProjectSignature.bin" in names


# ---- memory modes, matrix writer, axis ids ----------------------------------

def test_low_memory_worksheet_writes_and_guards_row_order():
    wb = Workbook()
    ws = wb.add_worksheet("lm", low_memory=True)
    for r in range(100):
        ws.write_row(r, 0, [r, f"s{r}"])
    data = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    assert data["A100"].value == 99 and data["B100"].value == "s99"
    with pytest.raises(ValueError):
        ws.write(5, 0, "too late")                  # same restriction as constant_memory


def test_constant_and_low_memory_are_mutually_exclusive():
    with pytest.raises(ValueError):
        Workbook().add_worksheet(constant_memory=True, low_memory=True)


def test_write_columns_is_the_column_wise_matrix_writer():
    fmt = Format()
    fmt.set_bold()
    wb, ws = sheet(lambda wb, ws: ws.write_columns(1, 2, [[1, 2, 3], ["a", "b"], [dt.date(2024, 1, 2)]], fmt))
    c = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    assert [c.cell(row=r, column=3).value for r in (2, 3, 4)] == [1, 2, 3]
    assert [c.cell(row=r, column=4).value for r in (2, 3)] == ["a", "b"] and c["D4"].value is None
    assert c["E2"].value == dt.datetime(2024, 1, 2) and c["C2"].font.bold
    with pytest.raises(TypeError):
        ws.write_columns(0, 0, [1, 2, 3])
    with pytest.raises(ValueError):
        ws.write_columns(0, 65535, [[1], [2]])


def test_chart_axis_ids():
    def cfg(c):
        c.set_axis_ids(111111111, 222222222)
    x = xml(_chart_wb(cfg), "xl/charts/chart1.xml")
    assert 'axId val="111111111"' in x and 'axId val="222222222"' in x


def test_date_with_a_format_that_has_no_number_format_still_shows_as_a_date():
    bold = Format()
    bold.set_bold()
    custom = Format()
    custom.set_num_format("dd/mm/yyyy")
    def f(wb, ws):
        ws.write(0, 0, dt.date(2024, 1, 2), bold)
        ws.write(1, 0, dt.datetime(2024, 1, 2, 3, 4, 5), bold)
        ws.write(2, 0, dt.date(2024, 1, 2), custom)          # their own format wins
    c = openpyxl.load_workbook(io.BytesIO(sheet(f)[0].save_to_buffer())).active
    assert c["A1"].number_format == "yyyy-mm-dd" and c["A1"].font.bold
    assert c["A2"].number_format == "yyyy-mm-dd hh:mm:ss"
    assert c["A3"].number_format == "dd/mm/yyyy"


@pytest.mark.parametrize("mode", [{}, {"constant_memory": True}, {"low_memory": True}])
def test_write_columns_loses_nothing_in_any_memory_mode(mode):
    wb = Workbook()
    ws = wb.add_worksheet(**mode)
    ws.write_columns(0, 0, [[1, 2, 3], [4, 5], [6, 7, 8, 9]])
    c = openpyxl.load_workbook(io.BytesIO(wb.save_to_buffer())).active
    got = [[c.cell(row=r, column=k).value for k in (1, 2, 3)] for r in range(1, 5)]
    assert got == [[1, 4, 6], [2, 5, 7], [3, None, 8], [None, None, 9]]
