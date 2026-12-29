# Upgrading to 0.6.0

Written for people updating their code, and for AI assistants asked to do it.
Every row below was produced by running the same snippet on **0.3.6** (the
last release before the dependency upgrades) and on **0.5.x**.

**Summary:** no Python function, class or argument was removed or renamed, and
the Python API has no deprecations. What changed is *behaviour* (output for the
same input), a few *signatures* (new optional arguments only), *type
annotations*, and *build requirements*. Nothing needs editing unless you hit a
row in section 1, 4 or 5.

Supported and tested: Python 3.9 - 3.13.

## Upgrade checklist

1. **Python 3.8 is no longer supported** (`requires-python >= 3.9`). On 3.8 pip keeps you on the last compatible release; upgrade Python first.
2. `pip install -U rvgsrust-xlsxwriter` and run your tests.
3. If you treat warnings as errors (`-W error`, `filterwarnings = error`), see
   *Large integers* below: a new `UserWarning` can now be raised.
4. If anything compares workbook output byte-for-byte or checks column widths,
   see *autofit*, *group_rows* and *first tab* below.
5. If you run a type checker, see section 4.
6. If you build from source, you need Rust 1.89+ (section 5).

## 1. Behaviour changes (same call, different result)

```text
call                                   0.3.6                         0.6.0
-------------------------------------  ----------------------------  ----------------------------------
ws.write(r, c, datetime.time(13, 30))  text "13:30:00"               number, shown hh:mm:ss
ws.write(r, c, timedelta(hours=30))    text "1 day, 6:00:00"         number, shown [h]:mm:ss
ws.write(r, c, pd.NA)                  text "<NA>"                   blank cell
ws.write(r, c, pd.NaT)                 TypeError                     blank cell
ws.write(r, c, np.datetime64(...))     text                          real date/datetime (NaT -> blank)
ws.write(r, c, date, fmt)              bare serial "45293" if fmt    date format applied under your
                                       has no number format          format; your own num_format wins
ws.write(r, c, float("nan")) and         text "NAN"                    empty cell (NaN = missing)
  Polars/Arrow NaN in float columns
ws.write(r, c, float("inf")) and         text "INF" / "-INF"           Excel error #NUM!
  float columns with +/-inf
Categorical, Decimal, Time, Duration,    TypeError from                written (decoded / number / time /
  Null, Float16 columns                    write_dataframe               duration / empty / number)
pandas DataFrame with an unnamed         extra "__index_level_0__"     never written; named index levels
  non-range index                          column (or none: it was       still become columns; new `index=`
                                           inconsistent)                 argument: None | True | False
write_pandas/polars_dataframe          NaN -> text "NAN"; pd.NA ->   blank cells; per-row dtype
  (unsupported-column fallback)        "<NA>"; rows coerced          coercion removed
ws.write(r, c, 2**60 + 1)              silent digit loss             same value saved, plus UserWarning
ws.write_dataframe(int64 > 2**53)      silent digit loss             same, plus UserWarning (once per call)
ws.autofit() on formatted cells        width of the raw number       width of the *formatted* text
                                       (long date format: 10.7)      (long date format: 19)
group_rows() + constant_memory=True    sheet-level maximum only      per-row outline levels written
ws.set_first_tab(True) on sheet 2      firstSheet="2" (off by one)   firstSheet="1"
ws.set_print_first_page_number(5)      useFirstPageNumber="5"        firstPageNumber="5" +
                                                                     useFirstPageNumber="1"
set_tempdir("/missing")                OSError (os error 2)          OSError "Temporary file error: ..."
add_worksheet(constant_memory=True)    failed later, at write time   raises OSError immediately if the
  with an unusable temp dir                                          temp dir can't be used
output size                            ZIP64 off                     ZIP64 on (+~20 bytes); sheets over
                                                                     4 GB now save instead of failing
data bar / color scale / icon set   written for the classic       not written (Excel has no such
  .set_stop_if_true(True)            icon sets, ignored by Excel   option); now emits a UserWarning
add_table / merge_range / array formula  process abort (SIGABRT) or      ValueError ("... GB of memory") at
  over an absurdly large range            hang                          >= 32 GB estimated; UserWarning >= 2 GB
Rust panic inside a worksheet call or     pyo3_runtime.PanicException   RuntimeError (internal error) or
  while saving                            (a BaseException)             OSError (I/O such as disk full)
set_page_breaks([0])                      PanicException                no-op (zeros are ignored)
warnings from rust_xlsxwriter (e.g.       printed to stderr             Python logging, logger
  set_zoom(5) outside 10-400)                                            "rust_xlsxwriter.worksheet", WARNING
```

**How to restore the old behaviour**

- *Large integers:* convert long IDs to strings before writing
  (`df["resp_id"] = df["resp_id"].astype(str)`) if every digit matters; Excel
  stores numbers as 64-bit floats, so neither version could keep them exactly.
  To silence the warning: `warnings.filterwarnings("ignore", message=".*2\*\*53.*")`.
- *ZIP64:* `wb.use_zip_large_file(False)`.
- *autofit:* there is no switch; the new widths are the correct ones. Pin a
  width with `set_column_width()` where layout must not move.
- *NaN / infinity as text:* `ws.set_nan_value("NAN")`, `ws.set_infinity_value("INF")`, `ws.set_neg_infinity_value("-INF")` restore the old strings per worksheet (these settings always win over the new defaults).
- *stderr warnings:* `logging.getLogger("rust_xlsxwriter")` is the place to attach a handler or raise the level; with no handler configured Python's default last-resort handler still prints WARNING records to stderr.
- *Index column back:* `index=True` (every level) when calling `write_dataframe()` / `write_pandas_dataframe()`.

**`set_stop_if_true()` on data bars, color scales and icon sets.** Excel has no
"Stop If True" option for these rule types (Microsoft: the check box can't be
selected for them), so `rust_xlsxwriter` 0.105 deliberately stopped writing it;
0.3.6 wrote it for the five classic icon sets, where Excel ignored it. Remove
the call, or filter the warning if you must keep it:
`warnings.filterwarnings("ignore", message=".*Stop If True.*")`. The other nine
conditional-format types are unaffected and never warn.

**Other upstream fixes that change the XML you get** (all from
rust_xlsxwriter 0.100 - 0.106; your code needs no change): control characters
and literal `_x0041_`-style text are escaped correctly in sheet names, table
headers, formulas and strings; conditional-format priorities follow insertion
order; text-rule conditional formats escape quotes and count non-ASCII
characters correctly; strings are length-checked the way Excel counts them
(emoji count as 2); a failed save no longer truncates an existing file;
`Worksheet.set_first_tab()` unhides a hidden sheet; chart trendline orders and
periods are range-checked; invalid chart range strings are rejected.

## 2. Signature changes

All additive: every existing call keeps working.

| API | New |
|---|---|
| `Workbook.add_worksheet(name, constant_memory)` | `+ low_memory=False, streaming=False` (`constant_memory` excludes the others; `low_memory` + `streaming` is allowed) |
| `Worksheet.autofit()` | `+ max_width=None` (pixels) |
| `Workbook.add_vba_project(path)` | `+ signature=None` |
| `Workbook.set_properties(title, author, subject, keywords, comments)` | `+ manager, company, category, status, hyperlink_base, creation_datetime, custom` |
| `insert_image`, `insert_image_with_offset`, `embed_image`, `embed_image_with_format`, `insert_image_fit_to_cell*`, background image | the image argument may be a path **or** an `Image` object |

New in 0.5.0 (no old equivalent): `Image`, `ShapeFont`, `ShapeFormat`,
`ShapeText`, `ShapeGradientFill`, `ShapeGradientStop`, `PivotTable`,
`PivotTableValueField`; `Workbook.add_custom_ui`, `set_zip_compression_level`,
`set_calculation_mode`, `set_tab_ratio`; `Worksheet.add_pivot_table`,
`write_array_formula`, `write_dynamic_array_formula`, `write_dynamic_formula`,
`write_columns`, `save_to_writer_start` / `save_to_writer_finish` (streaming), `set_formula_result`, `set_formula_result_default`,
`set_hidden_zeroes`, `set_very_hidden`, `set_default_format`, ... (the full
list is in CHANGELOG.md, 0.4.0 - 0.5.0).

## 3. Deprecated and removed

- **Python API: nothing is deprecated or removed.**
- Upstream deprecated `Worksheet::autofit_to_max_width()`; the Python
  equivalent is `ws.autofit(max_width=...)` or `ws.set_autofit_max_width(...)`.
- Rust crate feature `zlib` was removed from this package's `Cargo.toml`
  (upstream deprecated it: the default zlib-rs backend is faster). Only
  matters if you build from source with `--features zlib`.

## 4. Type annotations

- About **285 setters were annotated as returning `self` but return `None`**
  (they mutate in place). The stubs now say `-> None`, so a type checker
  flags chains such as `ChartSeries().set_values(...).set_name(...)`. Those
  chains already failed at runtime with `AttributeError: 'NoneType'`. Rewrite
  as statements:

  ```text
  before:  s = ChartSeries().set_values("Sheet1!$A$1:$A$5").set_name("Sales")
  after:   s = ChartSeries()
           s.set_values("Sheet1!$A$1:$A$5")
           s.set_name("Sales")
  ```

- These **do** chain (they return `self`): `Format`, `Table`, `TableColumn`,
  `PivotTable`, `PivotTableValueField`. Everything else mutates in place.
- `from rvgsrust_xlsxwriter import Shape, Note, Button, FilterCondition,
  ChartLayout, ChartErrorBars, ChartDataTable, ChartGradientFill,
  ChartGradientStop, ChartPatternFill, ChartPoint, ProtectionOptions` always
  worked at runtime but failed type checking; fixed.
- 63 methods that existed at runtime but not in the stubs (for example
  `Format.set_border_left`) are now declared.

## 5. Build and platform

- **Python 3.9+** is required (3.8 dropped). Wheels are `cp39-abi3`.
- Building from source needs **Rust 1.89+** (was 1.88; the README badge and
  CONTRIBUTING say the same). Prebuilt wheels are unaffected.
- Dependencies: `rust_xlsxwriter` 0.99 -> 0.106, `zip` 8 -> 9 (all 8.x were
  yanked upstream).

## 6. Quick find-and-replace

```text
find                                          replace with
--------------------------------------------  ---------------------------------------------
x.set_a(..).set_b(..)  on Chart*/Shape*/Note  one statement per call (section 4)
ws.write_number / write_string / write_boolean / write_blank  ->  ws.write(row, col, value, format)
ws.autofit_to_max_width(w)                    ws.autofit(max_width=w)
wb.add_worksheet_with_constant_memory()       wb.add_worksheet(constant_memory=True)
wb.add_worksheet_with_low_memory()            wb.add_worksheet(low_memory=True)
Chart.new_column() / Chart::new_line()        Chart("column") / Chart("line")
NaN written as "NAN" text              nothing: NaN is now an empty cell
```

## 7. For AI assistants updating code against this library

Rules that avoid the most common mistakes:

1. **Statement style.** Only `Format`, `Table`, `TableColumn`, `PivotTable` and
   `PivotTableValueField` return `self`. For every other class call setters as
   separate statements; never chain, never use the return value.
2. **One writer.** Use `ws.write(row, col, value, format=None)`; the cell type
   comes from the Python value (numbers, str, bool, None, date, datetime, time,
   timedelta, Decimal, ...). There are **no** `write_number`, `write_string`,
   `write_boolean`, `write_blank` or `write_time` methods. The other writers
   that exist are `write_formula`, `write_url`, `write_rich_string`,
   `write_error`, `write_date(row, col, y, m, d)` and
   `write_datetime(row, col, y, m, d, h, mi, s)` (date parts as arguments),
   `write_date_py` / `write_datetime_py` (Python objects), and the bulk
   writers `write_row`, `write_column`, `write_rows`, `write_columns`,
   `write_records`, `write_dataframe`.
3. **Images** take a path or an `Image(...)` object; use `Image` for scaling,
   alt text or links.
4. **Charts** are `Chart("column")` etc. Axis/legend/title settings are flat
   methods on the chart: `set_x_axis_*`, `set_y_axis_*`, `set_x2_axis_*`,
   `set_y2_axis_*`, `set_legend_*`, `set_title_*`. Gridline styling is
   `set_y_axis_major_gridlines_line(chart_format)`.
5. **Streaming modes** (`constant_memory=True`, `low_memory=True`) require rows
   to be written in order; out-of-order writes raise `ValueError`.
6. **Do not invent methods.** The complete list of upstream-to-Python name
   differences is in MISSING.md; the runtime and `_core.pyi` are the source of
   truth (a test fails if they disagree).
7. **Warnings are signal.** A `UserWarning` about integers beyond 2**53 means
   digits will be lost; convert those columns to strings.
8. Excel limits apply: 1,048,576 rows, 16,384 columns, 32,767 characters per
   cell, 255 per sheet name part; violations raise `ValueError`.

A machine-readable summary of the same conventions is in `llms.txt`.
