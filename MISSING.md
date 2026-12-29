# API parity vs rust_xlsxwriter 0.107.0

**Status: complete.** Every user-facing capability of rust_xlsxwriter 0.107.0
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
| `add_worksheet_with_streaming` / `_with_low_memory_streaming`, `save_to_writer_start` / `_finish` | `add_worksheet(streaming=True)` / `add_worksheet(streaming=True, low_memory=True)`, `save_to_writer_start(writer)` / `save_to_writer_finish()` (writer = any object with `write(bytes)`) |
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

**"Stop If True" on data bars, color scales and icon sets.** Excel does not
offer it for these rule types (Microsoft: "You can't select or clear the Stop
If True check box if the rule formats by using a data bar, color scale, or
icon set"), so rust_xlsxwriter 0.105+ deliberately never writes it for them
(upstream commit 02a297e, verified against files made by Excel). The setter
remains on `ConditionalFormat2ColorScale`, `ConditionalFormat3ColorScale`,
`ConditionalFormatDataBar` and `ConditionalFormatIconSet` for API symmetry and
emits a `UserWarning` when enabled. Not a bug; earlier notes calling it an
upstream regression were wrong.

**`set_automatic_axis()` / `set_text_axis()`** share one flag upstream, and the
`<c:auto>` element is written when it is off on a category axis and on when it
is on for a date axis. The binding mirrors this exactly.

**Pivot tables** carry no cached data (upstream); Excel builds them on open.

**Integers beyond 2**53** lose digits in Excel; a warning is raised.
