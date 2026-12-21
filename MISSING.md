# API parity vs rust_xlsxwriter 0.106.0

**Status: complete.** Every user-facing capability of rust_xlsxwriter 0.106.0
(the current release) is exposed. The table below is the whole story of where
upstream names differ from the Python ones; nothing else is outstanding.
Checked method by method against the crate source, and again by running every
changelog item from 0.98.2 to 0.106.0 through the Python API (see
`tests/test_crate_gap_closure.py` and CHANGELOG.md).

## How upstream names map to Python

| rust_xlsxwriter | Python |
|---|---|
| `write_number`, `write_string`, `write_boolean`, `write_blank`, and every `*_with_format` form | `write(row, col, value, format=None)` (type taken from the value) |
| `write_datetime`, `write_date` (taking an `ExcelDateTime`) | `write()` with a `date`/`datetime`/`time`, or `write_date_py` / `write_datetime_py`; `write_date(r, c, y, m, d)` and `write_datetime(r, c, y, m, d, h, mi, s)` take the parts |
| `write_row_with_format`, `write_column_with_format` | `write_row` / `write_column(..., format=)` |
| `write_row_matrix` / `write_column_matrix` | `write_rows` / `write_columns` |
| `write_url_with_text` / `_with_options` / `_with_format` | `write_url(..., text=, tip=, format=)` |
| `write_rich_string_with_format` | `write_rich_string(..., format=)` |
| `protect_with_password`, `unprotect_range_with_options` | `protect(password)`, `unprotect_range(..., name, password)` |
| `set_freeze_panes` | `freeze_panes` |
| `insert_chart_with_offset`, `insert_checkbox_with_format` | `insert_chart(..., x_offset, y_offset)`, `insert_checkbox(..., format)` |
| `add_worksheet_with_constant_memory` / `_with_low_memory` | `add_worksheet(constant_memory=True)` / `add_worksheet(low_memory=True)` |
| `add_vba_project_with_signature` | `add_vba_project(path, signature=)` |
| `add_chartsheet` | `add_chartsheet()` (returns a `Worksheet`) |
| `Chart::new_column()` etc. | `Chart("column")` |
| `ChartAxis` / `ChartLegend` / `ChartTitle` (constructors are `pub(crate)`) | flat `Chart.set_x_axis_*`, `set_y_axis_*`, `set_x2_axis_*`, `set_y2_axis_*`, `set_legend_*`, `set_title_*` |
| `ChartFormat::set_line` / `set_border` / `set_solid_fill` | `ChartFormat.set_line_*`, `set_border_*`, `set_fill_*` |
| `ConditionalFormatCell::set_rule` | `set_rule_equal_to`, `set_rule_greater_than`, ... |
| `ChartTrendline::display_equation` / `display_r_squared` | `set_display_equation`, `set_display_r_squared` |
| `ShapeFormat::set_line` / `set_solid_fill` | `ShapeFormat.set_line_*`, `set_solid_fill_*` |
| `autofit_to_max_width` (deprecated upstream) | `autofit(max_width=)`, `set_autofit_max_width` |
| `Image::new_from_buffer` | `Image.from_bytes` |
| `save`, `save_to_writer` | `close(path)`, `save_to_buffer()` |
| `worksheets()`, `worksheet_from_name()`, ... | the objects returned by `add_worksheet()` |

## Declined: serde serialisation

`Worksheet.serialize()`, `serialize_headers()`, `deserialize_headers()` and
friends are generic over `T: Serialize` (a Rust struct deriving a trait), which
has no Python counterpart; a binding would have to convert dicts to
`serde_json::Value` with no guarantee upstream tolerates it the way it
tolerates a derived struct. Use `write_dataframe()`, `write_rows()` or
`write_records()` instead.

## Known limitations

**Upstream bug (icon sets).** `ConditionalFormatIconSet.set_stop_if_true()` is
accepted but `stopIfTrue` is not written by rust_xlsxwriter 0.105 and 0.106;
the five classic icon sets (arrows, traffic lights, symbols, ...) wrote it in
package 0.3.6, while the Excel-2010 sets (3 triangles, 3 stars, 5 boxes) never
did. The binding passes the call straight through. The strict xfail
`tests/test_icon_sets.py::test_multi_range_and_stop_if_true` flips to a failure
the moment upstream fixes it -- remove the marker then. Not worked around
locally. Suggested upstream report: *"ConditionalFormatIconSet::set_stop_if_true()
has no effect: `stopIfTrue=\"1\"` is missing from the `<cfRule type=\"iconSet\">`
element in 0.105.0/0.106.0 for the classic icon types although 0.99.x wrote it."*

**`set_automatic_axis()` / `set_text_axis()`** share one flag upstream, and the
`<c:auto>` element is written when it is off on a category axis and on when it
is on for a date axis. The binding mirrors this exactly.

**Pivot tables** carry no cached data (upstream); Excel builds them on open.

**Integers beyond 2**53** lose digits in Excel; a warning is raised.
