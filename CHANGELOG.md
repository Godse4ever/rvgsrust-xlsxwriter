# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

> Upgrading from 0.3.x? See [MIGRATION.md](MIGRATION.md) for every behaviour, signature and type change in one place.

## [0.7.0]

Moves to rust_xlsxwriter 0.107.0 and exposes what it adds.

### Added
- **Streaming mode.** `Workbook.save_to_writer_start(writer)`, `add_worksheet(streaming=True)` (optionally with `low_memory=True`) and `save_to_writer_finish()` send the workbook to any object with a `write(bytes)` method, such as an open file or an HTTP response, while rows are still being added, so a large report never sits in memory. Same row-by-row rules as `constant_memory`. A failing writer (for example a closed socket) raises `OSError`.
- **Warnings go to Python's `logging`.** Anything `rust_xlsxwriter` used to print to stderr (for example a zoom outside 10-400) is now a WARNING record on a `rust_xlsxwriter.*` logger, so services and notebooks can capture, filter and test it.

### Changed
- `rust_xlsxwriter` 0.106 -> 0.107 (fixes include `embed_image()` in constant-memory worksheets, which used to panic, constant/low-memory write failures now reported as I/O errors instead of panics, and several chart and outline fixes). The existing test suite passes unchanged and the benchmark is unchanged.
- A failing zip writer (`ZipError::Io`) is now an `OSError`, like other I/O errors, instead of a `ValueError`.

## [0.6.0]

Found by a second audit: fuzzing every public method with adversarial arguments, a dependency-advisory check, and a review of the packaging and workflows.

### Changed (behaviour)
- **NaN and infinity.** `NaN` is now an empty cell everywhere (`write()`, `write_row()`, Polars/Arrow float columns; pandas already did this), and `+inf` / `-inf` are the Excel error `#NUM!`. Before, upstream wrote the *text* "NAN" / "INF" into number columns. `set_nan_value()`, `set_infinity_value()` and `set_neg_infinity_value()` still work and always win over the new defaults.
- **pandas index.** An unnamed non-range index no longer leaks in as an `__index_level_0__` column (and was inconsistently ignored for some index types). Named index levels still become columns. New `index=None | True | False` argument on `write_dataframe()` and `write_pandas_dataframe()`.

### Added
- **DataFrame column types.** `write_dataframe()` now writes categorical/dictionary columns (decoded), `decimal128`/`decimal256`, `time32`/`time64` (real times, `hh:mm:ss`), `duration` (real elapsed times, `[h]:mm:ss`, so 30 hours does not wrap), `null` and `float16` columns instead of raising `TypeError`. Binary, list, struct, map, interval and union columns have no Excel representation and still raise `TypeError`, now with a message that says so, before anything is written.

### Fixed
- **A hard process abort.** `add_table()`, `merge_range()`, `write_array_formula()` and `write_dynamic_array_formula()` reserve every cell of their range up front (about 55, 160 and 150 bytes per cell). A range such as a whole column block asked for gigabytes at once and killed the Python process (`SIGABRT`, no exception) or hung. Estimated memory of 32 GB or more is now refused with a `ValueError` naming the size; 2 GB or more emits a `UserWarning`. Conditional formats, validations and autofilters are constant-time and unaffected.
- **A panic from upstream.** `set_page_breaks([0])` / `set_vertical_page_breaks([0])` (only zeros) panicked inside rust_xlsxwriter. Zeros are now dropped before the call, as upstream intends.
- **Panics are now ordinary exceptions.** A Rust panic used to surface as `pyo3_runtime.PanicException`, which derives from `BaseException`, so `except Exception` did not catch it. Panics in worksheet calls, the bulk writers (`write_rows`, `write_records`, `write_dataframe`) and saving are now `OSError` for I/O failures (for example a full disk during a streaming write) and `RuntimeError` otherwise.
- A stray 5 KB Excel file named `x` had been committed to the repository root (it shipped in the source distribution). Removed; tests now run in a scratch directory and a test fails if a stray workbook is ever tracked again.

### Changed
- **Dependencies:** `arrow` 54 -> 58 (fixes RUSTSEC-2026-0442, an out-of-bounds read on run-end-encoded arrays; this package already rejected such columns during schema validation), with `arrow`'s unused default features (CSV, JSON, IPC) disabled. That removes 16 crates including `serde_json` (three advisories) and shrinks the build. The 9.45M-cell DataFrame benchmark is about 25% faster (8.2s -> 6.2s).
- CI runs with read-only `GITHUB_TOKEN` permissions by default.

### Added
- A weekly RustSec dependency audit (`.github/workflows/audit.yml`, `.cargo/audit.toml`) and Dependabot for Cargo and GitHub Actions. Two `pyo3` advisories are explicitly ignored because this crate never calls the affected functions; a test re-checks that.

### Known / deferred
- `pyo3` is still 0.22. Moving to a release that fixes RUSTSEC-2025-0020 and RUSTSEC-2026-0177 (>= 0.29) requires making `Workbook` and `Worksheet` thread-safe (`Send + Sync`), which is a redesign of how they hold state, so it is deliberately a separate change.

## [0.5.1]

### Added
- `set_stop_if_true(True)` on `ConditionalFormatDataBar`, `ConditionalFormat2ColorScale`, `ConditionalFormat3ColorScale` and `ConditionalFormatIconSet` now emits a `UserWarning`. Excel has no "Stop If True" option for these rule types, so nothing is ever written; the warning replaces a silent no-op.

### Documentation
- **Correction:** earlier notes (the 0.3.7 changelog entry, README, MISSING.md, MIGRATION.md, `llms.txt`, an xfail test) described the missing `stopIfTrue` on icon sets as an upstream bug and regression. It is not: rust_xlsxwriter removed it on purpose in 0.105 (commit 02a297e) because Excel doesn't support it, as Microsoft's documentation states and as verified against files created by Excel. Those notes and the test now say so.

## [0.5.0]

Closes every remaining gap against rust_xlsxwriter 0.106.0, and corrects documentation that had gone stale. After this release the whole user-facing API of the crate is exposed (see MISSING.md for how upstream names map to Python).

### Changed (breaking)
- **Python 3.8 is no longer supported.** `requires-python` is now `>=3.9` (it was never tested on 3.8: CI covers 3.9 - 3.13, and 3.8 has been end-of-life since October 2024). The wheels are built against the 3.9 stable ABI (`cp39-abi3`), so pip on Python 3.8 will refuse the install with a clear message instead of failing at import.

### Added
- **Chart axes:** `set_x2_axis_*` and `set_y2_axis_*` now have the same methods as the x/y axes (they lacked 13), `set_y_axis_date_axis` / `set_y_axis_text_axis` and the y2 equivalents, and all four axes gain `set_*_axis_major_gridlines_line()` / `minor_gridlines_line()` (style gridlines with a `ChartFormat`), `automatic_axis`, `label_layout` and `minor_unit_date_type`. `Chart.set_axis_ids()` / `set_axis2_ids()`.
- **`Image` class** (`Image(path)`, `Image.from_bytes(data)`) with `set_width/height`, `set_scale_width/height`, `set_scale_to_size`, `set_alt_text`, `set_decorative`, `set_url`, `set_object_movement`, and the file's `width()/height()/width_dpi()/height_dpi()`. Every image method (`insert_image`, `insert_image_with_offset`, `embed_image`, `embed_image_with_format`, `insert_image_fit_to_cell*`, background image) accepts a path or an `Image`.
- **Textbox styling:** `ShapeFont`, `ShapeFormat` (line, solid/pattern/gradient fill), `ShapeText` (alignment, direction), `ShapeGradientFill`, `ShapeGradientStop`, plus `Shape.set_font/set_format/set_text_options/set_url/set_text_link/set_object_movement`. `Note.set_format/set_object_movement/add_author_prefix/set_font_family/reset_text`; `Button.set_object_movement`.
- **Formulas:** `write_array_formula`, `write_dynamic_array_formula`, `write_dynamic_formula` (each with an optional `format`), and cached results via `set_formula_result()` / `set_formula_result_default()` so non-recalculating viewers show a value instead of 0.
- **Document properties:** `set_properties()` now takes all twelve (`manager`, `company`, `category`, `status`, `hyperlink_base`, `creation_datetime`) and `custom={...}` properties.
- **Worksheet:** `autofit(max_width=)`, `set_very_hidden()`, `set_hidden()`, `set_selected()`, `set_freeze_panes_top_cell()`, `set_default_row_height_pixels()`, `set_column_range_width_pixels()`, `set_column_range_hidden()`, `set_column_autofit_width()`, `set_zoom_to_fit()`, `filter_automatic_off()`, `use_x14_extensions()`, `set_default_format()`, `write_columns()`.
- `Workbook.add_worksheet(low_memory=True)`; `add_vba_project(path, signature=)`; `DataValidation.allow_whole_number_formula/decimal_number_formula/text_length_formula`; `Format.set_num_format_index()` and `set_font_scheme()`.

### Fixed
- A date or datetime written with a `Format` that sets no number format (say, only bold) showed as a bare serial number such as `45293`; the default date format is now applied underneath. A format that sets its own number format is untouched.
- `_core.pyi`: all axis methods that were typed loosely are typed; the package `__init__.pyi` was missing 12 exported names (`Shape`, `Note`, `Button`, `FilterCondition`, `ChartLayout`, ...) so `from rvgsrust_xlsxwriter import Shape` failed type checking.

### Documentation
- **MIGRATION.md** (behaviour changes with before/after output, signature changes, deprecations, type-annotation changes, build requirements, a find-and-replace table, and rules for AI assistants) and **llms.txt** (machine-readable conventions). `tests/test_migration_claims.py` checks the claims in them against the live library.
- README: removed the incorrect claim that chart gridline formatting is impossible, and the "pattern and gradient fills not exposed" / "chart formatting not exposed" / "allow_date not implemented" / "full parity as of v0.2.28" / "currently 0.99.0" statements; added sections for images, textboxes and notes, document properties, array/dynamic formulas, cached results, axes and gridlines, and `low_memory`. MISSING.md rewritten as a name-mapping table. CONTRIBUTING lists the real minimum Rust version (1.89).
- Every Python example in the README is now executed by the test suite (`tests/test_readme_examples.py`).

### Tests
- `tests/test_crate_gap_closure.py` checks each addition against the XML actually written.

## [0.4.3]

### Fixed
- **Type stubs:** 285 methods across 27 classes (e.g. `ChartSeries.set_values`, `Chart.set_title_name`, `ConditionalFormatCell.set_rule_*`, every `Sparkline` setter) were annotated as returning `self`, so type checkers accepted chaining such as `ChartSeries().set_values(...).set_name(...)`, which then failed at runtime with `AttributeError: 'NoneType' ...`. They are now annotated `-> None`, matching the runtime and the README's statement style. Methods that really do chain (the pivot table and value-field builders, among others) are unchanged. No runtime behaviour changed.
- Two tests now keep the stubs honest: one compares every return annotation to the Rust signature, the other calls the methods and checks what they return.

## [0.4.2]

Fixes from an audit for silent data corruption.

### Fixed
- `datetime.time` and `datetime.timedelta` (and pandas `Timedelta`) were written as **text** (`"13:30:15"`, `"1 days 06:00:00"`). They are now real Excel numbers shown as `hh:mm:ss` / `[h]:mm:ss`, so they can be summed and sorted. A supplied `Format` keeps its own number format.
- `pd.NA`, `pd.NaT` and numpy `NaT` were written as the text `"<NA>"` / `"NaT"` or crashed (`NaT` raised a confusing `TypeError`, partway through a write). They are now blank cells. numpy `datetime64` / `timedelta64` scalars are written as real dates / durations instead of their repr text.
- `write_pandas_dataframe()` / `write_polars_dataframe()` fallback (used when a column type isn't supported by the fast path): NaN and `pd.NA` became the text `"NAN"` / `"<NA>"` in numeric columns; they are now blank, matching the fast path. The fallback also no longer goes through `DataFrame.iterrows()`, which coerced every value in a row to a common dtype.
- `_core.pyi`: 63 methods that exist at runtime (e.g. `Format.set_border_left`, many `Chart.set_*_axis_*`) were missing from the type stubs, so type checkers rejected valid calls. They are now declared (loosely typed: `*args, **kwargs`), and a test fails if a runtime method ever lacks a stub entry again.

### Added
- A `UserWarning` when an integer beyond 2**53 is written (`write()` or an Int64/UInt64 DataFrame column). Excel stores numbers as 64-bit floats, so such values (e.g. 64-bit respondent IDs) silently lose their low digits. Convert them to strings first if every digit matters.

## [0.4.1]

### Changed
- `Worksheet.autofit()` now measures the *formatted* text (rust_xlsxwriter `enhanced_autofit`). Cells with number or date formats, e.g. `"dddd, mmmm d, yyyy"` or `"$#,##0.00"`, get correctly sized columns instead of too-narrow ones. Autofit widths for such columns will differ from earlier versions.

### Tests
- Added coverage showing `decimal.Decimal` is written as a numeric cell (it already was; no code change needed).

## [0.4.0]

### Added
- **Pivot tables:** `PivotTable`, `PivotTableValueField` and `Worksheet.add_pivot_table(row, col, pivot_table)` (rust_xlsxwriter 0.103). Row, column, filter and value fields; functions, custom names and number formats; styles, layouts and grand-total switches. Excel builds the pivot from the source range on open; the computed data isn't stored in the file.
- `Workbook.add_custom_ui(path)` to embed a custom ribbon UI XML file (rust_xlsxwriter 0.104).

## [0.3.7]

### Changed
- Updated `rust_xlsxwriter` 0.99 -> 0.106 and `zip` 8 -> 9 (all 8.x releases were yanked upstream). The deprecated `zlib` feature is dropped; the default native-Rust backend is now faster and removes the C zlib dependency.
- `add_worksheet(constant_memory=True)` and `set_tempdir()` now raise `OSError` when the temp directory can't be used (upstream `TempFileError`), instead of failing later or as `ValueError`.

### Added
- Minimum supported Rust version is now 1.89 (required by `zip` 9.8+).
- `Workbook.set_zip_compression_level(1-9)`, `Workbook.set_calculation_mode("automatic" | "manual" | "partial")`, `Workbook.set_tab_ratio(0-100)` and `Worksheet.set_hidden_zeroes(enable=True)`. Out-of-range or unknown values raise `ValueError`.

### Fixed (via upstream)
- `group_rows()` in `constant_memory=True` mode now writes per-row outline levels (#228); the documented limitation is removed.
- `set_print_first_page_number()` now writes `firstPageNumber` correctly, `set_first_tab()` is no longer off by one, and a failed `save` no longer truncates an existing file.
- Many XML escaping, chart, header/footer and conditional-format fixes; see the rust_xlsxwriter changelog for 0.100-0.106.

### Behaviour change
- `ConditionalFormatIconSet.set_stop_if_true()` no longer writes `stopIfTrue` (rust_xlsxwriter 0.105+). This is intentional: Excel has no "Stop If True" for icon sets, data bars or color scales. (This entry originally called it an upstream regression; that was wrong. See 0.5.1.)

## [0.3.6]

### Fixed
- `write_dataframe()` / `write_polars_dataframe()` / `write_pandas_dataframe()`: a number format set in `column_formats` is no longer overwritten by the default on date and datetime columns (#60).
- Very large sheets no longer fail at save with "Large file option has not been set": ZIP64 is now enabled by default. `use_zip_large_file(False)` turns it off (#59).

## [0.3.5] - 2026-09-16

Patch release, no breaking changes. Fixes a real, high-severity
performance regression introduced in 0.3.4: `close()`/`save_to_buffer()`
became effectively quadratic in row count on exports where most rows
carry an explicit `set_row_height()` call -- large real-world exports
(thousands of rows) could take many times longer than 0.3.3, or hang
outright. Reported with a precise cProfile trace and a doubling-ratio
benchmark (3.84x cost per doubling by the third data point -- true
O(n^2) is 4x) isolating the regression to exactly this pattern and
confirming it wasn't present in 0.3.3.

### Fixed

- **The 0.3.4 row-height exact-value patch was O(rows_patched x
  xml_size) instead of O(xml_size).** The bug: it located each patched
  row's `<row r="...">` element with `str::find()` starting from the
  beginning of the (already-mutated, growing) worksheet XML string,
  once per row in the patch table -- so total cost scaled with both
  the number of patched rows *and* the size of the XML those rows sit
  in, which itself grows with row count. Fixed by walking the XML once,
  left to right, recording every patched row's byte offset and
  replacement text as it's found (each row's `r="N"` is only ever
  visited once, in document order), then applying every patch in a
  single second pass that copies the XML between patches verbatim and
  splices in the replacements -- O(xml_size + rows_patched log
  rows_patched), the log factor being only the cost of sorting patches
  by position since `HashMap` iteration order isn't document order.
  The exact-value correctness fix from 0.3.4 itself is unchanged --
  same output, just not quadratic to produce.
- Added a regression test asserting `close()` time grows close to
  linearly (under 3x, generously below true O(n^2)'s 4x) across a
  doubling of rows with per-row heights, so a future change can't
  silently reintroduce this the way 0.3.4 did.

## [0.3.4] - 2026-09-16

Patch release, no breaking changes. Fixes the `set_row_height()`
quantization documented as a known limitation in 0.3.3 -- turns out it
*is* fixable, just not by calling a different upstream method.

### Fixed

- **`set_row_height()` now preserves exact point values in the output
  file.** Previously subject to an upstream pixel-rounding round-trip
  losing up to 0.25pt of precision (any height not a multiple of 3
  points came back rounded to the nearest 0.75pt -- e.g. input `20`
  round-tripped as `20.25`). The imprecision is destroyed at
  `rust_xlsxwriter`'s own row-metadata storage layer (an integer pixel
  count, `u32`, with no fractional-point storage anywhere, even
  internally) -- not reachable by calling a different upstream method,
  including `set_row_height_pixels()` (same underlying storage).

  Fixed with a post-write XML patch: `Workbook` now records the exact
  `f64` a caller passes to `set_row_height()`, keyed by (sheet, row),
  *before* upstream's lossy conversion runs. After `rust_xlsxwriter`
  serializes the workbook (via `close()` or `save_to_buffer()`, both
  now routed through one shared in-memory path), if that table is
  non-empty the generated xlsx is reopened as a zip, the `ht="..."`
  attribute on each affected row is rewritten to the exact recorded
  value (every other zip entry is copied verbatim, byte-identical
  compression and all), and the archive is rebuilt. A true no-op --
  the file is never even opened as a zip -- when `set_row_height()`
  was never called, which is the common case.

  One real subtlety resolved along the way: resolving which
  `xl/worksheets/sheetN.xml` part belongs to which sheet is **not**
  `sheet_index + 1` -- confirmed via source that chartsheets
  (`add_chartsheet()`) get their own, separate file-numbering counter
  from regular worksheets, so a chartsheet interspersed before a given
  worksheet would desync a naive index-based guess from the real file
  name. Resolved properly via `xl/workbook.xml`'s `<sheets>` order
  combined with `xl/_rels/workbook.xml.rels`'s `r:id` -> `Target`
  mapping, the same approach classic `xlsxwriter` and Excel itself use
  to resolve sheet identity.

  `set_row_height_pixels()` is untouched and was never affected --
  its input already is the storage unit, so there's no rounding to
  patch around.

## [0.3.3] - 2026-09-16

Patch release, no breaking changes. Adds a read-only `Worksheet.name`
property and documents a real, upstream, not-locally-fixable row-height
quantization limitation -- both surfaced by a user's byte-level output
comparison against classic `xlsxwriter`.

### Added

- **`Worksheet.name`.** Read-only property matching classic
  `xlsxwriter`'s `worksheet.name` attribute shape. Wraps upstream's own
  `Worksheet::name()` getter, which was never exposed in this binding
  at all. Always reflects the actual applied name -- invalid names
  already raise immediately at `add_worksheet()` time, so there's no
  separate "sanitized" name to reconcile.

### Documented (not fixed -- see MISSING.md's Known Limitations)

- **`set_row_height()` quantizes to the nearest 0.75pt (1/288") step.**
  Traced to upstream: `rust_xlsxwriter`'s own `set_row_height()`
  converts the point value to pixels, rounds to the nearest integer,
  and stores *only* that integer pixel count -- there's no
  fractional-point storage anywhere in its row metadata, even
  internally, so any height that isn't a multiple of 3 points comes
  back rounded to the nearest 0.75pt. Not fixable from this binding;
  full write-up (with the exact conversion math and a worked example
  table) is in `MISSING.md`.

## [0.3.2] - 2026-09-15

Patch release, no breaking changes. Adds a way to write genuine
Excel error-typed cells, surfaced by a user question asking whether
`set_nan_value()`/etc. could produce a true error cell (they can't --
that's upstream's own NaN/Inf string-substitution mechanism, not a
limitation of this binding).

### Added

- **`Worksheet.write_error(row, col, error_code, format=None)`.**
  Writes a genuine `t="e"` error cell for any of Excel's 8 recognized
  error codes: `#DIV/0!`, `#N/A`, `#NAME?`, `#NULL!`, `#NUM!`, `#REF!`,
  `#VALUE!`, `#GETTING_DATA`. Upstream has no way to write a literal
  error value directly -- its own mechanism is a formula whose cached
  result is an error string, so that's what this does internally:
  writes a formula that genuinely evaluates to the same error (so a
  live Excel recalculation stays consistent, not just the initial
  cached display), then overrides its cached result to match. Callers
  don't need to know any of that -- it's just
  `ws.write_error(row, col, "#NUM!")`. `#GETTING_DATA` is the one
  exception to the "genuinely evaluates to" property: it only ever
  occurs transiently during a live external-data-connection refresh
  and can't be constructed via a static formula at all, so the cached
  value is the only way to represent it, by definition.

  Design choice worth noting: this is a convenience wrapping upstream's
  two-step `write_formula()` + `set_formula_result()` mechanism, rather
  than exposing that mechanism directly -- matches this project's
  established pattern of validating a small fixed set of string values
  and raising a clean `ValueError` on anything else (`parse_border()`,
  `parse_ignore_error()`), and avoids leaking an internal
  implementation detail (formula result caching) into a Python API
  where nobody asking for an error cell should need to know about it.

## [0.3.1] - 2026-09-14

Patch release, no breaking changes. Two real gaps surfaced during a
user's migration review from classic `xlsxwriter` -- both had a plain
upstream accessor and simply weren't wrapped in the original API
parity pass, unlike the deliberate `MISSING.md` exceptions.

### Added

- **`Worksheet.set_screen_gridlines(enable)`.** Independent of the
  existing `set_print_gridlines()`, which only affects printed pages.
  Screen gridlines are on by default; writes `showGridLines="0"` only
  when disabled.
- **6 more border styles.** `set_border()`/`set_border_top()` etc.
  previously only accepted 7 of upstream's 13 `FormatBorder` variants.
  Added `medium_dashed`, `dash_dot`, `medium_dash_dot`, `dash_dot_dot`,
  `medium_dash_dot_dot`, `slant_dash_dot` -- full parity with classic
  `xlsxwriter`'s border style set now.

### Fixed

- Cleaned up a run of stray extra spaces in the "Unknown border style"
  error message (same class of cosmetic bug fixed in
  `__arrow_c_stream__()`'s error message in 0.3.0, missed there).
- README's `write_url()` example now shows the full signature
  (`format=None, text=None, tip=None`) and flags the naming difference
  from classic `xlsxwriter` for anyone migrating: the display-text
  override parameter is `text` here, not `string`.

## [0.3.0] - 2026-09-06

### Fixed (behavior change -- see note below)

- **`classify()` silently wrote `datetime.date`/`datetime.datetime`/
  `pandas.Timestamp` values as text cells instead of real Excel dates.**
  `classify()` (the internal value-to-cell-type dispatcher behind
  `write()`, `write_row()`, `write_column()`, `write_rows()`, and
  `write_records()`) had no branch matching date-like objects, so they
  fell through to the final `str(value)` fallback and were written as
  a text cell (e.g. `"2024-06-21"`) -- no error, no warning. Detection
  now uses `hasattr("toordinal")` (the standard Python date-protocol
  marker, shared by `datetime.date`, `datetime.datetime`, and
  `pandas.Timestamp`), with `hasattr("hour")` distinguishing date-only
  from a full datetime, matching `write_date_py()`/`write_datetime_py()`'s
  existing, already-correct approach.

  **This is a deliberate behavior change.** Code that was relying on
  the old (buggy) string output for a date-typed column -- for example,
  code that read the written file back and expected a string like
  `"2024-06-21"` -- will now see a real date cell (and, reading it back
  with openpyxl or similar, a `datetime.date`/`datetime.datetime`
  object) instead. `write_dataframe()` was never affected (it has its
  own Arrow-native date handling), and neither were
  `write_date_py()`/`write_datetime_py()`, which already did this
  correctly.

  A related gap in `write_value()` was fixed alongside this: a
  date/datetime `CellValue` written with *no* explicit `Format` was
  previously still stored as a plain number with Excel's default
  "General" format -- since OOXML has no distinct date cell type, this
  meant the value would render as a bare serial number (e.g. `45455`)
  in Excel and round-trip as a plain float rather than a date via
  openpyxl, even after `classify()` correctly identified it as a date.
  `write_value()` now applies the same default `"yyyy-mm-dd"`/
  `"yyyy-mm-dd hh:mm:ss"` formats already used for unformatted Arrow
  date/datetime columns in `write_dataframe()`, so a bare
  `ws.write(row, col, date_obj)` with no format argument now round-trips
  correctly. This also fixes the same latent issue in
  `write_date_py()`/`write_datetime_py()`/`write_date()`/`write_datetime()`
  when called without an explicit format.

### Changed

- Removed `classify()`'s dead `i64` extraction branch: PyO3's `f64`
  extraction already succeeds for any Python `int` and runs first, so
  the `i64` branch never executed, and even when it did it just cast
  back to `f64` anyway.
- Cleaned up a run of stray extra spaces baked into the
  `__arrow_c_stream__()` PyCapsule-name-mismatch error message.
- `write_rows()` now iterates both its row and cell loops with
  `.iter()` instead of indexing every access with `get_item()`,
  matching `write_records()`'s access pattern -- `get_item()` bounds-
  checks and wraps every access in a `PyResult`, which added up at
  100k+ rows.

## [0.2.28] - 2026-09-05

Patch release, no breaking changes. Upgrades the underlying
`rust_xlsxwriter` crate from 0.98.2 to 0.99.0.

### Changed

- **`rust_xlsxwriter` 0.98.2 -> 0.99.0.** Upstream's breaking rename of
  `XlsxError::TableNameReused` to `NameReused` doesn't affect this
  binding -- only `IoError` is pattern-matched specially, everything
  else already falls through to a generic error conversion. Upstream
  also added stricter table-name/defined-name cross-namespace
  uniqueness validation and fixed `quote_sheet_name()`/defined-name
  splitting bugs; both are reachable through this binding's existing
  `add_table()`/`define_name()` passthrough with no source changes
  needed. Full assessment in `Cargo.toml`.

## [0.2.27] - 2026-08-31

Patch release, no breaking changes. Adds manual chart layouts --
closes MISSING.md's Charts section entirely except gridline
formatting, which has no upstream API to bind to.

### Added

- **`ChartLayout`.** `set_offset(x, y)` (`0.0 < value <= 1.0` for
  each) / `set_dimensions(width, height)` (same range; only meaningful
  for plot-area and legend layouts, since title/other text objects
  size from their font instead). Silently ignores an out-of-range
  value rather than raising, matching upstream.
- **`Chart.set_title_layout()`/`set_legend_layout()`/`set_plot_area_layout()`.**

## [0.2.26] - 2026-08-31

Patch release, no breaking changes. Adds chart gradient and pattern
fills, batched into one release.

### Added

- **`ChartPatternFill`.** `set_pattern()` (all 48 upstream
  `ChartPatternFillType` variants, e.g. `dotted_5_percent`,
  `diagonal_stripes_light_downwards`, `trellis`, `weave`, `wave`,
  `zigzag`), `set_background_color()`, `set_foreground_color()`.
- **`ChartGradientStop`.** `(color, position)` -- position is 0-100
  (percent along the gradient).
- **`ChartGradientFill`.** `set_gradient_stops()` (requires 2-10 stops;
  upstream silently ignores the call otherwise rather than raising, and
  this binding doesn't second-guess that), `set_type()` (linear/
  radial/rectangular/path), `set_angle()` (0-359 degrees, linear only).
- **`ChartFormat.set_pattern_fill()`/`set_gradient_fill()`.**

## [0.2.25] - 2026-08-31

Patch release, no breaking changes. Adds chart per-point formatting.

### Added

- **`ChartPoint`.** `new()` + `set_format()` -- via
  `ChartSeries.set_points([...])`, mirroring the existing
  `set_custom_data_labels()` pattern for a list-of-objects parameter.
  Length must match the series' number of data points; pass an
  unformatted `ChartPoint()` for any point left alone (upstream skips
  writing `<c:dPt>` entirely for unformatted points). The most common
  use is coloring individual Pie chart segments.

## [0.2.24] - 2026-08-31

Patch release, no breaking changes. Adds chart data tables.

### Added

- **`ChartDataTable`.** `show_horizontal_borders()`/
  `show_vertical_borders()`/`show_outline_borders()` (all on by
  default), `show_legend_keys()` (off by default), `set_font()`,
  `set_format()` -- matches upstream's own struct exactly, no fields
  skipped. Via `Chart.set_data_table(table)`.

## [0.2.23] - 2026-08-31

Patch release, no breaking changes. Adds four chart features in one
release: legend entry deletion, object movement, decorative marking,
and scale width/height.

### Added

- **`Chart.set_legend_delete_entries(entries)`.** Hides one or more
  series names from the legend, by 0-based index matching
  `push_series()` call order.
- **`Chart.set_object_movement(option)`.** One of
  `move_and_size_with_cells` (default), `move_but_dont_size_with_cells`,
  `dont_move_or_size_with_cells`, `move_and_size_with_cells_after`.
- **`Chart.set_decorative(enable)`.** Marks the chart as decorative for
  accessibility tools (no alt text needed).
- **`Chart.set_scale_width(scale)`** / **`set_scale_height(scale)`.**
  Relative to 1.0 (100%); a syntactic alternative to `set_width()`/
  `set_height()`.

## [0.2.22] - 2026-08-31

Patch release, no breaking changes. Adds five chart axis features in
one release: label placement, tick marks, date min/max/units,
crossing, and display units -- all flatten onto the existing
`set_x_axis_*`/`set_y_axis_*` convention, for both axes.

### Added

- **`set_x/y_axis_label_position/_interval/_alignment`.**
- **`set_x/y_axis_major_tick_type/_minor_tick_type/_tick_interval`.**
- **`set_x/y_axis_min_date/_max_date`** (Python `date`/`datetime`
  objects, reusing `DataValidation.allow_date()`'s extraction
  approach) **/ `_major_unit_date_type`.**
- **`set_x/y_axis_crossing`** (string keyword `"automatic"/"min"/"max"`,
  or an int/float disambiguated by Python type into upstream's
  `CategoryNumber`/`AxisValue`) **/ `_position_between_ticks`.**
- **`set_x/y_axis_display_unit_type/_display_units_visible`.**

Two OOXML quirks worth knowing, documented directly in the source:
`set_x_axis_crossing()` actually controls the *value* axis's
`<c:crosses>` element (upstream stores crossing on the axis opposite
the one it renders on), and the same is true for
`set_x_axis_position_between_ticks()` and `<c:crossBetween>`.

## [0.2.21] - 2026-08-31

Patch release, no breaking changes. Adds combined charts.

### Added

- **`Chart.combine(other_chart)`.** Combines this chart's primary type
  with a secondary chart type (e.g. a Column chart combined with a Line
  chart), typically paired with `ChartSeries.set_secondary_axis()` on
  the combined chart's series. Upstream clones `other_chart` internally
  on the call, so later mutations to it have no effect on the already-
  combined snapshot.

## [0.2.20] - 2026-08-31

Patch release, no breaking changes. Adds chart/plot area formatting.

### Added

- **`Chart.set_chart_area_format(format)`** / **`set_plot_area_format(format)`.**
  Background formatting for the whole chart vs. just the plotted area
  between the axes. Flattened directly onto `Chart` (no new pyclass) --
  `ChartArea::new()`/`ChartPlotArea::new()` are public upstream, unlike
  the chart-axis sub-objects this project's other flattened setters
  mirror.

## [0.2.19] - 2026-08-31

Patch release, no breaking changes. Adds chart up-down bars, drop
lines, and high-low lines -- Line-chart-only decorations, only
rendered inside upstream's `c:lineChart` element (Excel silently
ignores them on other chart types, matching upstream's own lack of
validation here).

### Added

- **`Chart.set_up_down_bars(enable)`** / **`set_up_bar_format(format)`**
  / **`set_down_bar_format(format)`.**
- **`Chart.set_high_low_lines(enable)`** / **`set_high_low_lines_format(format)`.**
- **`Chart.set_drop_lines(enable)`** / **`set_drop_lines_format(format)`.**

## [0.2.18] - 2026-08-31

Patch release, no breaking changes. Closes Worksheet's remaining
MISSING.md gaps except serde serialisation.

### Added

- **Header/footer images.** `set_header_image(image_path, position)` /
  `set_footer_image(image_path, position)` (position: left/center/right),
  reusing the same plain-`image_path` convention as `insert_image()` --
  no `Image` pyclass needed. Requires a matching `&[Picture]`/`&[G]`
  placeholder already present in the header/footer text.
- **`set_header_footer_scale_with_doc()`** / **`set_header_footer_align_with_page()`.**
- **`DataValidation.allow_date()`/`allow_time()`.** Accept a Python
  `date`/`time`/`datetime` object directly (attribute lookups for
  year/month/day or hour/minute/second/microsecond, matching
  `write_date_py()`/`write_datetime_py()`'s existing approach -- no
  chrono dependency). Same 8 comparison types as the numeric rules.
- **`allow_date_formula()`/`allow_time_formula()`.** Same 8 comparison
  types, but against a cell reference instead of a literal value.

## [0.2.17] - 2026-08-29

Patch release, no breaking changes. Adds Workbook.add_chartsheet() --
closes Workbook's MISSING.md gaps entirely.

### Added

- **`Workbook.add_chartsheet()`.** No new pyclass -- upstream returns
  the same `&mut Worksheet` type from `add_chartsheet()` as from
  `add_worksheet()` (internally flagged), so every existing
  `Worksheet` method (`insert_chart`, `set_name`, `protect`, etc.)
  already works on a chartsheet. Auto-named "Chart1", "Chart2", ...
  -- rename with `set_name()`.

## [0.2.16] - 2026-08-29

Patch release, no breaking changes. Adds five of Workbook's six
MISSING.md gaps -- only Chartsheets remain.

### Added

- **Themes.** `use_excel_2023_theme()`, `use_custom_theme(path)`. Both
  must be called before `add_worksheet()` -- upstream's own
  `DefaultFormatError` otherwise, since the default format is shared
  with worksheets as they're created.
- **`set_default_format(format, row_height, col_width)`.** Same
  before-any-worksheet requirement. `col_width` must be one of
  upstream's fixed set (56, 64, 72, 80, 96, 104, 120) -- anything else
  raises.
- **VBA projects.** `add_vba_project(path)` embeds an existing
  `vbaProject.bin` (`add_vba_project_with_signature()`, for code-signed
  macros, intentionally not bound). `set_vba_name(name)` on both
  `Workbook` and `Worksheet`.
- **`read_only_recommended()`.**
- **`set_tempdir(path)`, `use_zip_large_file(enable)`.**

## [0.2.15] - 2026-08-29

Patch release, no breaking changes. Adds autofilter criteria -- the
last item in Worksheet 1e (notes, filters, views, protection, images)
besides serde serialisation.

### Added

- **`FilterCondition`.** `add_list_filter(value)` (number or string),
  `add_list_blanks_filter()`, `add_custom_filter(criteria, value)` with
  all 12 `FilterCriteria` types (`equal_to`, `not_equal_to`,
  `greater_than`, `greater_than_or_equal_to`, `less_than`,
  `less_than_or_equal_to`, `begins_with`, `does_not_begin_with`,
  `ends_with`, `does_not_end_with`, `contains`, `does_not_contain`),
  `add_custom_boolean_or()` (two custom filters combine with AND by
  default).
- **`Worksheet.filter_column(col, filter_condition)`.** Previously only
  the autofilter *range* (`autofilter()`) was exposed, not per-column
  criteria.

## [0.2.14] - 2026-08-29

Patch release, no breaking changes. Adds cell notes.

### Added

- **`Note`.** `set_author()`, `set_width()`, `set_height()`,
  `set_visible()` (notes are hidden-until-hover by default), `set_alt_text()`,
  `set_background_color()`, `set_font_name()`, `set_font_size()` --
  not `set_format()` (a full `Format` override) or
  `set_object_movement()`.
- **`Worksheet.insert_note(row, col, note)`**, **`show_all_notes(enable)`**,
  **`set_default_note_author(name)`**.

## [0.2.13] - 2026-08-29

Patch release, no breaking changes. Adds checkboxes, buttons, and
textbox shapes.

### Added

- **`insert_checkbox(row, col, value)`** / **`insert_checkbox_with_format(row,
  col, value, format)`.** Flat bool + optional `Format`, no new pyclass.
- **`Button`.** `set_caption()`, `set_macro()`, `set_width()`,
  `set_height()`, `set_alt_text()`, via `Worksheet.insert_button()`/
  `insert_button_with_offset()`.
- **`Shape`.** Textbox only -- the only shape type upstream implements.
  `Shape.textbox()`, `set_text()`, `set_width()`, `set_height()`,
  `set_alt_text()`, via `Worksheet.insert_shape()`/
  `insert_shape_with_offset()`. Fill/line/font formatting
  (`ShapeFormat`/`ShapeFont`) not yet exposed.

## [0.2.12] - 2026-08-29

Patch release, no breaking changes. Adds Worksheet image placement.

### Added

- **`insert_image_with_offset(row, col, image_path, x_offset, y_offset)`.**
- **`embed_image(row, col, image_path)`** / **`embed_image_with_format(row,
  col, image_path, format)`.** "Place in Cell" -- only renders in Excel
  365 (2023+); older Excel shows a `#VALUE!` fallback that this binding
  also writes, matching upstream. Uses Excel's rich-value cell-metadata
  mechanism rather than a classic drawing anchor.
- **`insert_image_fit_to_cell(row, col, image_path, keep_aspect_ratio=True)`**
  / **`insert_image_fit_to_cell_centered(row, col, image_path)`.** Scales
  the image to the cell but renders in every Excel version, unlike
  `embed_image()`.
- **`insert_background_image(image_path)`.**
- All five take a plain `image_path: str`, matching the existing
  `insert_image()`'s convention, rather than introducing a Python-facing
  `Image` pyclass -- none of them need to pre-configure the image beyond
  what they already take as parameters.

## [0.2.11] - 2026-08-29

Patch release, no breaking changes. Adds Worksheet protection options.

### Added

- **`ProtectionOptions`.** 15 boolean fields matching upstream's own
  `ProtectionOptions::new()` defaults exactly (`select_locked_cells`/
  `select_unlocked_cells` default to permissive; everything else,
  including `edit_objects`/`edit_scenarios`, defaults to restrictive).
- **`Worksheet.protect_with_options(options, password=None)`.** Sets
  which worksheet elements are protected; the optional password is a
  convenience that also calls `protect_with_password()` in the same
  call (upstream keeps these as two independent methods).
- **`Worksheet.unprotect_range(first_row, first_col, last_row, last_col,
  name="", password="")`.** `protect()`/`protect_with_password()`
  already existed as a single flattened `protect(password=None)`.

## [0.2.10] - 2026-08-29

Patch release, no breaking changes. Adds Worksheet view, visibility,
and sizing setters.

### Added

- **Row/column visibility and pixel sizing.** `set_row_hidden()`,
  `set_row_unhidden()`, `set_column_hidden()`, `hide_unused_rows()`,
  `set_row_height_pixels()`, `set_column_width_pixels()`,
  `set_default_row_height()`.
- **View, zoom, selection, tabs.** `set_zoom()`, `set_selection()`,
  `set_top_left_cell()`, `set_active()`, `set_first_tab()`,
  `set_right_to_left()`, `set_view_normal()`, `set_view_page_layout()`,
  `set_view_page_break_preview()`.
- **Ignored errors.** `ignore_error()`/`ignore_error_range()`, covering
  all 9 upstream `IgnoreError` types as a string parameter (e.g.
  `"number_stored_as_text"`, `"formula_error"`) with validation. Uses
  the same non-mutating row-order guard as `group_rows()` in
  constant_memory mode, so flagging an error on an earlier row after
  writing a later one isn't blocked.
- **Autofit tuning.** `set_autofit_max_width()`, `set_autofit_max_row()`
  (`autofit_to_max_width()` intentionally not bound -- upstream
  deprecates it in favor of these two plus the existing `autofit()`).
- **NaN/infinity display strings.** `set_nan_value()`,
  `set_infinity_value()`, `set_neg_infinity_value()`.
- **`clear_cell()`.** Clears both a cell's value and format
  (`clear_cell_format()` already existed for format-only clearing).

## [0.2.9] - 2026-08-29

Patch release, no breaking changes. Adds chart error bars.

### Added

- **`ChartErrorBars`.** All five upstream types (`set_type_standard_error()`
  -- the default, `set_type_fixed_value()`, `set_type_percentage()`,
  `set_type_standard_deviation()`, `set_type_custom(plus_range,
  minus_range)`), `set_direction()` (both/minus/plus), `set_end_cap()`,
  and `set_format()` (Excel only honors `ChartFormat.set_line()` on error
  bars, per upstream's own doc comment). Attached to a series via the new
  `ChartSeries.set_y_error_bars()`/`set_x_error_bars()`; horizontal bars
  only render in Excel for Scatter and Bar charts.

## [0.2.8] - 2026-08-29

Patch release, no breaking changes. Adds chart secondary axes.

### Added

- **Chart secondary axes.** `set_x2_axis_*`/`set_y2_axis_*`, mirroring
  the existing `set_x_axis_*`/`set_y_axis_*` setters (`date_axis`/
  `text_axis` stay x-only, matching the primary axis). Takes effect once
  a series is routed to the secondary axis via the existing
  `ChartSeries.set_secondary_axis()` -- calling the setters alone with
  no series on the secondary axis emits no secondary-axis XML, matching
  upstream's own `check_for_secondary_axis()` gate.

## [0.2.7] - 2026-08-19

Patch release, no breaking changes. Adds chart secondary axes and
conditional format icon sets.

### Added

- **`ConditionalFormatIconSet` and `ConditionalFormatCustomIcon`.** All
  20 icon set styles (`three_arrows` through `five_boxes`),
  `reverse_icons()`, `show_icons_only()`, and per-icon
  threshold/type/direction overrides via `set_icons()`.

  Real upstream gotcha, worked around rather than just documented: a
  freshly-constructed icon set fails `rust_xlsxwriter`'s own validation
  unless `set_icon_type()` has been called at least once --
  `ConditionalFormatIconSet::new()` leaves its internal icon-rules list
  empty, and `add_conditional_format()` requires exactly 3/4/5 entries
  matching the icon type. This binding's constructor calls
  `set_icon_type()` with upstream's own default internally, so a
  freshly-constructed instance is valid on its own -- the way a caller
  would reasonably expect -- without needing to know about this.

  Also fixed while verifying against source: two icon type names are
  reversed from what they'd suggest if guessed --
  `three_symbols`/`three_symbols_circled` map to the OOXML presets
  `3Symbols2`/`3Symbols` respectively, not the other way around.

## [0.2.6] - 2026-08-19

Patch release, no breaking changes. Adds row/column outline grouping.

### Added

- **`Worksheet.group_rows()`/`group_rows_collapsed()`/`group_columns()`/
  `group_columns_collapsed()`/`group_symbols_above()`/
  `group_symbols_to_left()`.** Collapsible outline sections for
  expandable summary reports. Groups nest up to Excel's 7-level limit.

  **Known limitation:** under `constant_memory=True`,
  `group_rows()`/`group_rows_collapsed()` don't apply per-row grouping
  to the output at all -- verified against actual output, not assumed.
  The call succeeds and the sheet records the correct maximum outline
  level in `sheetFormatPr`, but individual `<row>` elements never get
  an `outlineLevel` attribute, so Excel won't show the per-row
  collapse/expand behavior. Appears to be a `constant_memory` streaming
  limitation in `rust_xlsxwriter` itself, not fixable from this binding
  without writing worksheet XML directly. `group_columns()` is
  unaffected -- columns are a separate `<cols>` section, outside the
  row-streaming mechanism.

  Also added: `check_row_order_readonly()`, a new internal ordering
  guard for `group_rows()`/`group_rows_collapsed()` that checks a range
  hasn't already been written without advancing the `constant_memory`
  high-water mark the way `check_row_order_range()` (used by
  `set_range_format()`/`set_cell_format()`/`add_conditional_format()`)
  does -- the latter would incorrectly reject the normal way nested
  outlines are built (group the outer range, then the inner range) and
  block subsequent writes to earlier, ungrouped rows.

## [0.2.5] - 2026-08-19

Patch release, no breaking changes. Adds data validation.

### Added

- **`DataValidation` and `Worksheet.add_data_validation()`.** Dropdown
  lists (`allow_list_strings()` from a fixed string list, capped at
  Excel's 255-character limit and raising a clean `ValueError` if
  exceeded; `allow_list_formula()` from a cell range, no such limit),
  numeric and text-length range rules (`allow_whole_number()`,
  `allow_decimal_number()`, `allow_text_length()`, all 8 comparison
  types: equal/not-equal/greater/greater-or-equal/less/less-or-equal/
  between/not-between), `allow_custom()` for an arbitrary formula rule,
  `allow_any_value()` to clear a rule while keeping messages, and every
  input/error-message and behaviour setting
  (`ignore_blank`/`show_dropdown`/`show_input_message`/
  `set_input_title`/`set_input_message`/`show_error_message`/
  `set_error_title`/`set_error_message`/`set_error_style`/
  `set_multi_range`).

  Not implemented: `allow_date()`/`allow_time()` range rules (need an
  `ExcelDateTime` construction path from a Python date/time that none
  of the other rules require) and the cell-reference formula variants
  of the numeric/text-length/date/time rules. Dropdown lists -- the
  single most-requested feature this closes -- don't depend on either,
  so shipping without them was a reasonable line to draw. Both are
  candidates for a follow-up; see MISSING.md.

  `add_data_validation()` deliberately does not use the
  `constant_memory` row-order guard that `set_cell_format()`/
  `set_range_format()`/`add_conditional_format()` use: a data
  validation rule is stored in its own independent collection and
  written as a standalone XML block built from row/col numbers, not
  looked up from the per-row buffer `constant_memory` streams to disk,
  so there's nothing for that guard to protect. It can be called
  before, after, or interleaved with writes to the same range.

## [0.2.4] - 2026-08-19

Patch release, no breaking changes. One bug fix, found through an external
evaluation against real SPSS survey exports.

### Fixed

- **`write_dataframe(..., column_formats={...})` no longer materializes a
  cell for every null.** A null value in a column with a `column_formats`
  entry was being written as a formatted blank cell (`write_blank()`)
  instead of being skipped, because it reached the same code path used
  by `write()`/`write_row()`/etc for an explicit `None` + format --
  which is a different, deliberate case (a caller asking for an
  intentionally empty but styled cell) from an absent dataframe value.
  On sparse wide data -- the normal shape for survey exports, where
  most variables are not asked of most respondents -- this multiplied
  file size and write time by the sparsity ratio. Measured on a real
  1,261 x 76,480 export: **29x file size (17.0 MB → 495.8 MB), 84x
  write time (~10.1s → 847.4s)**, verified via cell counts (16,000/16,000
  cells "written" in a row with 115 real values).

  Also fixes the same bug for nullable date/datetime columns even
  without `column_formats` at all -- those columns get an automatic
  date-format entry internally, which triggered the identical
  materialization path.

  Nulls are now always skipped in `write_dataframe()`, regardless of
  column format. `write()`/`write_row()`/`write_records()`/etc are
  unaffected: an explicit `None` paired with a format there still
  produces a formatted blank cell, as before.

### Changed

- **Upgraded `rust_xlsxwriter` 0.96 → 0.98.2** (0.97.x was never
  installed as an intermediate step). MSRV raised **1.85 → 1.88**,
  required by 0.97.0's own `zip` dependency bump — not a choice this
  project made, inherited directly from upstream. See the detailed
  upgrade notes in `Cargo.toml` for what was checked at each version
  and why.

  Two upstream correctness bugs, both silently producing an *invalid*
  Excel file (not an error) rather than corrupting on a code path this
  project already tests: `set_tab_color()` + `set_print_fit_to_pages()`
  together (fixed in 0.97.1), and a sparkline plus a conditional-format
  data bar on the same worksheet (fixed in 0.98.1). Neither combination
  was covered by an existing test, so this upgrade adds one for each.

  Two panic-safety fixes in 0.98.2, relevant to this project's exposed
  API: a truncated PNG/JPEG, or a BMP with a height of `i32::MIN`,
  previously panicked while reading image dimensions in
  `insert_image()`. Because this crate builds with `panic = "unwind"`
  (not `"abort"`), this was never a process-crash risk — PyO3 already
  catches it at the FFI boundary and surfaces it as a Python exception
  — but it was an opaque `PanicException` instead of the clean
  `ValueError`/`OSError` every other image error already produces.
  Also fixed: `define_name()` with an empty sheet or variable name
  created an invalid file instead of erroring; `define_name()` passes
  its arguments straight through with no validation of its own, so
  this was a real, previously-unverified gap.

  `ryu` was already superseded by `zmij` (already enabled) as of
  0.95.0 — nothing to reconsider there. `enhanced_autofit` and
  `rust_decimal` were both considered and left disabled: the former is
  a pure quality enhancement with a new transitive dependency and no
  reported issue driving it; the latter would need explicit
  `decimal.Decimal` handling added to this project's own value
  classifier before the Cargo feature would do anything, which is new
  work beyond a version bump. Both are candidates for their own
  follow-up.

### Added

- **`Format` is now at full parity with upstream, except
  `set_font_scheme()`** (deliberately not exposed — upstream's own doc
  comment calls it "rarely, if ever, required," and it describes a
  font's role in the workbook theme rather than a cell property, an
  odd fit for this API). New: `set_quote_prefix()`, `set_hyperlink()`,
  `set_checkbox()`, `set_font_family()`, `set_font_charset()`,
  `set_font_script()`, `set_reading_direction()` (validated against
  0/1/2 with a clean `ValueError` — upstream itself only prints a
  warning to stderr and silently no-ops on an invalid value, which
  would be invisible from Python), and `unset_bold()`/`unset_italic()`/
  `unset_font_strikethrough()`/`unset_text_wrap()`/`unset_shrink()`/
  `unset_hidden()`/`unset_quote_prefix()`/`unset_checkbox()`/
  `unset_hyperlink_style()`.
- **`Worksheet.set_range_format_with_border(r1, c1, r2, c2, cell_format,
  border_format)`.** Applies interior styling and a border around the
  outside of a range in one call, handling the up-to-9 distinct
  per-position format combinations (corners, edges, interior)
  internally instead of the caller tracking them by hand.
- **`Worksheet.clear_cell_format(row, col)`.** Clears a cell's format
  while leaving its value untouched. A no-op on an unformatted or
  nonexistent cell, not an error.

## [0.2.3] - 2026-08-16

Patch release, no breaking changes. One new feature, one perf/correctness
fix, one new API surface.

### Added

- **`Workbook.save_to_buffer() -> bytes`.** Serializes the workbook to
  bytes instead of writing to a path -- useful for a web response or
  in-memory pipeline with no temp-file round trip. Mirrors `close()`
  exactly: same reentrancy guard, GIL released during the save for the
  same reason (identical serialize+deflate cost).
- **`Worksheet.set_header(text)` / `set_footer(text)`.** Thin wrappers
  over `rust_xlsxwriter`'s infallible header/footer setters. Not
  validated here; note that `&[Page]`/`&[Pages]`/`&[Tab]` bracket-style
  placeholders are normalized by the underlying crate to the older
  single-letter codes (`&P`/`&N`/`&A`) before writing -- both spellings
  are valid Excel codes and render identically, the file on disk just
  won't preserve which one was typed. Header/footer *images* still need
  an `Image` pyclass and remain unimplemented.

### Fixed

- **`write_rows()` no longer holds the dataset in memory twice.** It
  previously classified every row into a `Vec<(Vec<CellValue>, bool)>`
  before writing anything, then wrote it in a second pass -- doubling
  peak memory for the whole call, and doing the opposite of what
  `write_records()`'s own comment argues for. Now interleaves classify
  and write in a single pass, matching `write_records()`.

  This is also a small, deliberate behavior change: the old two-pass
  version had an incidental all-or-nothing guarantee on error (nothing
  written if a row failed to classify). The interleaved version doesn't
  have that -- rows before a failure are already on the sheet, same as
  `write_records()` already behaves, and now the same as each other. No
  existing code depended on the old atomicity; the new behavior is
  covered by a test rather than left implicit.

## [0.2.2] - 2026-08-15

Patch release, no breaking changes. Started as a fix for one API
annoyance (`close()` requiring the path twice) and grew to cover a
round of gaps found through real-world testing against a wide (1,261 ×
76,480) production workload.

### Fixed

- **`Workbook.close()` now uses the constructor-provided path when
  called with no argument.** `with Workbook("out.xlsx") as wb:` and
  `wb.close()` after constructing with a path no longer raise
  `TypeError`. `close(path)` still works as an explicit override, even
  when the constructor was also given a path. `close()` with no path
  anywhere raises `ValueError` instead of a bare `TypeError`.
- **`write_dataframe(column_formats=...)`** — new keyword argument, a
  `dict[str, Format]` keyed by column name. Merges the format into
  every cell of that column *as it's written*, once per column before
  the batch loop starts, not per cell. This is the actual fix for a
  correctness bug: applying a format to a whole column afterward (via
  `set_column_format()`/`set_column_range_format()`) loses to a cell's
  own number format under OOXML precedence, so a border on a date or
  datetime column was silently dropped with no error. `column_formats`
  sidesteps that by merging into the same cellXf instead of competing
  for it. Works under `constant_memory=True`. An unknown column name
  raises `ValueError` before any row is written. Omitting the argument
  is byte-identical to 0.2.1's behaviour.
- **`set_column_range_width(first_col, last_col, width)`** — new
  method, mirrors `set_column_range_format()`. Setting a uniform width
  across a wide sheet previously cost one Python→Rust call per column;
  this delegates to `rust_xlsxwriter`'s native range-width call.
- **`annotations` no longer leaks into the module namespace.** It was
  showing up in `dir(rvgsrust_xlsxwriter)` and `from ... import *` as a
  side effect of `from __future__ import annotations`.

### Added

- **`set_border_top()` / `set_border_bottom()` / `set_border_left()` /
  `set_border_right()`** as the canonical `Format` border-style names,
  matching `set_border_color()` / `set_border_diagonal()` /
  `set_border_*_color()`. The original `set_top_border()` /
  `set_bottom_border()` / `set_left_border()` / `set_right_border()`
  spellings (which reversed that word order) are kept working,
  documented as deprecated aliases rather than removed.
- **`.pyi` type stubs** (`_core.pyi`, `__init__.pyi`) and a `py.typed`
  marker. `Literal` types for every accepted enum string (border style,
  align, pattern, chart type, and so on) were read directly out of the
  `parse_*()` match arms in `src/lib.rs`, including the two `Format`
  setters (`set_align`, `set_pattern`) that silently fall back to a
  default on an unrecognised string instead of raising — documented in
  the stub since a type checker won't catch that either.
- **`Cargo.lock`**, committed for reproducible builds.

### Documentation

- README: benchmark claim now states its shape (100k rows × 8 cols vs
  pure-Python `xlsxwriter`) and adds the comparison against another
  Rust-backed writer on a wide workload (~12% faster on time; the
  larger win is GIL release during `save()` — ~20ms worst-case stall
  vs ~1,300ms, now its own row in the feature comparison table).
- README/MISSING.md: corrected an earlier audit pass that had flagged
  per-side border *styles* as entirely missing, which was a false
  positive from a naming mismatch, not an actual gap; MISSING.md
  trimmed to list only genuinely open items rather than tracking closed
  ones inline.

### Tests

- Full coverage added for every item above, including a `styles.xml`
  parity check that a single shared `Format` instance passed across
  columns of different dtypes produces one border definition, not one
  per column.

## [0.2.1] - 2026-07-29

Audit release. No public API changes; every item below is an internal fix or improvement, so upgrading from 0.2.0 requires no code changes.

### Fixed

- **`add_worksheet()` wrote to the wrong worksheet after a rejected name.**
  The worksheet was appended, then `set_name()` was called, then an index
  counter advanced. A rejected name (blank, >31 chars, or containing
  `* ? : [ ] \ /`) returned early between those steps, leaving an orphan
  worksheet while the counter stood still. The next `add_worksheet()`
  handed back that stale index, so writes landed on the orphan and the
  intended sheet saved empty -- with no exception raised. The name is now
  validated before the workbook is touched, and the index comes from the
  workbook's own worksheet vector rather than a parallel counter.
- **`add_table()` bypassed the `constant_memory` row-order guard.** It
  writes header cells at call time, so a table anchored above the current
  high-water mark silently produced a corrupt file.
- **Re-entrant workbook access panicked.** A `__str__` that touched the
  same `Workbook` during a bulk write hit `BorrowMutError`. It is now a
  `RuntimeError` that names the cause.
- **A partially-written `write_dataframe()` could be silently retried and
  duplicated.** A mid-stream schema disagreement now raises `RuntimeError`
  rather than `TypeError`, so `dataframe.py`'s per-cell fallback cannot
  rewrite rows already on the sheet.
- **`__version__` disagreed with the build files** (`0.2.0.dev0` vs
  `0.2.0`), and the module docstring claimed charts and conditional
  formatting were unimplemented while exporting them.
- **`rust-version` was wrong.** It declared 1.83; the real floor is 1.85,
  because `indexmap 2.14` requires `edition2024`, which Cargo 1.83 cannot
  parse. Now declared and enforced by a CI job.

### Performance

- **The GIL is released during `save()`.** Serialisation and deflation
  touch no Python objects but previously blocked every other thread for
  their full duration -- seconds on a large workbook.
- **Arrow string columns no longer allocate per cell.** `CellValue::Str`
  is now `Cow<str>`, so the Arrow path borrows the columnar buffer
  directly instead of allocating and dropping a `String` for every cell
  (one million allocations for a one-million-row string column).
- **`write_dataframe()` streams record batches** instead of collecting
  them. Peak memory is now bounded by one batch rather than the whole
  dataset, which makes `constant_memory=True` genuinely O(1) for
  streaming producers such as a `pyarrow.RecordBatchReader` over Parquet.
  Schema validation still happens fully up front.

### CI / packaging

- Tests run on Linux (3.9, 3.12, 3.13), macOS and Windows. Previously
  Linux/3.11 only, despite shipping wheels for three platforms -- this
  immediately surfaced a Windows-only test-teardown bug.
- `polars` is now installed in CI; its `.to_arrow()` path was never
  exercised before.
- Added an MSRV job, an sdist to the release, and a separate `lint` job.
- Removed `MANIFEST.in`, which has no effect under the maturin backend.
- 17 regression tests added; the suite is 448 passing on all platforms.

## [0.2.0] - 2026-07-28

**Core build confirmed on real hardware** (macOS, 4-core, rustc 1.83+,
`maturin develop --release`): `rust_xlsxwriter 0.96` compiles cleanly
with no source changes and no sandbox-specific dependency pins, and a
basic Workbook/add_worksheet/write/close smoke test passes. This was
run against an earlier point in this entry's history, before the
`constant_memory` row-order enforcement below and the version bump
itself -- worth re-confirming after pulling latest, but the
fundamental "does this even build" risk this project's development
sandbox couldn't resolve is now answered: yes.

### Added
- `Format` completions: per-side border colours
  (`set_border_top_color` and the other three sides), diagonal borders
  (`set_border_diagonal`, `set_border_diagonal_color`,
  `set_border_diagonal_type`), cell protection (`set_locked`,
  `set_unlocked`, `set_hidden`), `set_font_strikethrough` and
  `set_foreground_color`.
  Note the per-side border *styles* were already exposed all along, as
  `set_top_border` and friends, which reverse upstream's `set_border_top`
  word order. `MISSING.md` had wrongly listed them as missing and ranked
  them highest-value; that is corrected, along with the same mistake for
  `freeze_panes`.
- Page setup and print settings: all 19 `Worksheet` methods, mirroring
  upstream names 1:1 -- orientation, paper size, margins, print area,
  repeat rows and columns, fit-to-pages, print scale, horizontal and
  vertical page breaks, gridlines, headings, centring, black and white,
  draft and first page number. No new classes needed.
  These set worksheet metadata rather than writing cells, so none are
  guarded by the constant-memory row-order check even where they take row
  numbers. Closes `MISSING.md` section 2b.
- `Worksheet.set_column_format`, `set_column_range_format`,
  `set_row_format`, `set_cell_format` and `set_range_format`. Column and
  row formats apply to cells without a format of their own, so these are
  the way to reformat data after `write_dataframe` has written it -- the
  gap `MISSING.md` ranked first, and the reason `write_dataframe` applies
  its date formats itself rather than leaving them to the caller.
  `set_row_format` and `set_cell_format` are guarded by the constant-memory
  row-order check; the column variants target no particular row and so are
  not.
- Added `MISSING.md`, a parity audit of the exposed Python API against
  rust_xlsxwriter 0.96, with upstream `file:line` references, a suggested
  Python API shape and a priority for every gap. Listing only; nothing in
  it is implemented.
  Two items the project brief listed as gaps turned out to be false: a
  sparkline `custom_ranges` parameter does not exist in 0.96 at all, and
  workbook document properties and defined names are already exposed.
  Sparklines are at full parity, 28 of 28 methods.
- Charts, part 3: `ChartMarker`, `ChartTrendline` and `ChartDataLabel`,
  attached via `ChartSeries.set_marker`, `set_trendline`, `set_data_label`
  and `set_custom_data_labels`. Note `Chart.push_series()` does not call
  upstream's `push_series()`: that applies the chart-type defaults after
  copying the series, so on a line, radar or scatter-straight/smooth chart
  it silently overwrites a marker set beforehand. It goes through
  `add_series()` instead, which restores upstream's intended
  defaults-first, caller-wins precedence.
  Per-point labels are marked with
  `ChartDataLabel.set_custom()`, named for upstream's `to_custom()` but
  renamed because `clippy::wrong_self_convention` forbids a `to_*` method
  taking `&mut self`. All three accept a `ChartFormat`, and the
  trendline and data label also accept a `ChartFont`.
  Automatic and no-marker are methods (`set_automatic()`, `set_none()`)
  rather than marker types, matching upstream. Trendline `polynomial` and
  `moving_average` take a period, defaulting to 2. `display_equation` and
  `display_r_squared` are exposed with a `set_` prefix for consistency
  with the rest of the binding, though upstream omits it.
  This completes the chart work begun in parts 1 and 2. Still outstanding
  for the parity audit: icon sets, pattern and gradient fills, error bars,
  drop lines, high-low lines, up-down bars, data tables, combined charts,
  and chart/plot area formatting.
- Charts, part 2: `ChartFormat` and `ChartFont`, attachable to a series,
  a chart title, either axis (both the axis labels and the axis name), and
  the legend.
  `ChartLine` and `ChartSolidFill` are not exposed as separate classes.
  Upstream they exist only to be passed to `ChartFormat`, so they are
  flattened into it as `set_line_*`, `set_border_*` and `set_fill_*`, with
  the line and fill state kept per format object so successive calls
  compose. Pattern and gradient fills are logged for the parity audit.
  `set_format` is generic over `IntoChartFormat`, which upstream implements
  for `&mut ChartFormat`, so each call site passes an owned mutable clone.
  The trait itself never needs importing despite not being re-exported
  from the crate root, since it only ever appears as a bound on a generic
  parameter.
- Charts, part 1: `Chart` and `ChartSeries` classes plus
  `Worksheet.insert_chart(row, col, chart, x_offset=0, y_offset=0)`.
  Covers all 23 chart types, series ranges and options, and the title,
  x/y axis and legend settings.
  Axes, titles and legends are flattened onto `Chart` as `set_x_axis_*`,
  `set_title_*` and `set_legend_*` rather than being separate classes,
  because `ChartAxis::new`, `ChartTitle::new` and `ChartLegend::new` are
  `pub(crate)` upstream and cannot be constructed from a binding.
  Series are attached with `Chart.push_series(series)` rather than being
  passed to `insert_chart`. `Chart` does not derive `Clone` upstream, so
  pushing at insert time would mutate the only copy and silently duplicate
  series if the same chart were inserted twice, with no `remove_series` to
  undo it.
- Sparklines: a single `Sparkline` class plus
  `Worksheet.add_sparkline(row, col, sparkline)` and
  `Worksheet.add_sparkline_group(first_row, first_col, last_row, last_col,
  sparkline)`. Covers the three types, all seven point-marker toggles, all
  seven colors, line weight, custom and group min/max, style presets, date
  ranges, right-to-left, column order, and empty-cell handling.
  As with the conditional formats, enum-valued options are strings
  validated with a `ValueError` that lists the accepted values. The type
  accepts `win_lose` (upstream spells the variant `WinLose`) and also
  `win_loss`, since that is the spelling most people reach for first; both
  serialize to Excel's `type="stacked"`.
  Grouped sparklines require a 2D data range, one row per sparkline;
  passing a 1D range raises `ValueError`, as does adding a sparkline with
  no range set.
- Conditional formatting: 12 rule types, each a `#[pyclass]` wrapping the
  matching `rust_xlsxwriter` builder -- `ConditionalFormatCell`, `Blank`,
  `Duplicate`, `Error`, `Formula`, `Average`, `Top`, `Text`, `Date`,
  `2ColorScale`, `3ColorScale` and `DataBar`. Applied with
  `Worksheet.add_conditional_format(first_row, first_col, last_row,
  last_col, rule)`. Icon sets are deferred to the parity audit.
  Enum-valued options (average/date/text/top rules, scale value types,
  data bar direction and axis position) are taken as strings and validated
  with a `ValueError` that lists the accepted values, rather than being
  exposed as separate enum classes.
  Note these setters return `None` rather than `self`, so unlike `Format`
  they do not chain; adding a return value later is backwards compatible.
- Extended Arrow type support in `Worksheet.write_dataframe()`. Added
  `int8`/`int16`/`int32`, `uint8`/`uint16`/`uint32`/`uint64`, `float32`,
  `date32`/`date64`, and `timestamp` in all four units (second,
  millisecond, microsecond, nanosecond). `timestamp[ns]` matters most in
  practice: it is what pandas' default `datetime64[ns]` dtype maps to, so
  the most common real-world DataFrame previously raised `TypeError` here
  and silently fell back to the per-cell path in `dataframe.py`, where
  datetimes were written as strings. They are now real Excel dates.
- Date and timestamp columns get a number format applied automatically
  (`yyyy-mm-dd` and `yyyy-mm-dd hh:mm:ss` respectively). Without one Excel
  renders a date serial as a bare number such as `45123`, and this binding
  exposes no `set_column_format()` for the caller to fix it afterwards.
  The two formats are built once per `write_dataframe()` call and resolved
  per column, not per cell, so the inner loop cost is unchanged for
  non-temporal data.
- Timezone-aware `timestamp` columns now emit a `UserWarning` naming the
  column and its timezone, once per column at schema-validation time.
  Values are written as UTC wall-clock time, since Excel has no timezone
  concept. Use `.dt.tz_convert(None)` beforehand to pick the offset
  explicitly.
- Out-of-range dates (before 1900 or after 9999, which Excel cannot
  represent) raise `ValueError` naming the offending column and row,
  rather than surfacing `rust_xlsxwriter`'s bare
  `"Serial datetime: '-18288' outside ..."` message.
- `Workbook.add_worksheet(constant_memory=True)`: streams a worksheet's
  rows to a temp file instead of buffering the whole sheet in memory,
  via `rust_xlsxwriter`'s `constant_memory` feature. Requires rows to
  be written in non-decreasing order -- enforced by this binding layer
  itself (a clear `ValueError` on violation), since `rust_xlsxwriter`
  does not raise an error for this on its own and would otherwise
  silently produce a corrupt or incomplete `.xlsx` file.
- `Worksheet.autofilter(first_row, first_col, last_row, last_col)`:
  adds Excel's autofilter dropdown controls over a range.
- `Workbook.define_name(name, formula)`: defines a workbook-global or
  sheet-scoped (`"Sheet1!Name"`) named range/formula.
- `Table`/`TableColumn` classes and `Worksheet.add_table()`: full
  worksheet table support -- header row, total row (built-in functions
  or a custom formula), banded rows/columns, first/last column
  styling, autofilter toggle, 61 table styles, per-column formats and
  calculated-column formulas. Two methods on `Table`
  (`set_alt_text()`/`set_alt_text_title()`) exist only in
  `rust_xlsxwriter` 0.96+, not the 0.75 version everything else in
  this project has been stand-in-verified against -- see the note in
  Cargo.toml, they haven't been compiled at all yet, only confirmed
  correct by reading 0.96's source.

### Changed
- Upgraded the pinned `rust_xlsxwriter` version to 0.96 (from 0.75),
  enabling the `zmij` (faster numeric writes) and `constant_memory`
  Cargo features.
- `write_records()`/`write_dataframe()`/`merge_range()`/etc. no longer
  clone the caller's `Format` on every call -- pass a reference
  instead, since `rust_xlsxwriter`'s `write_x_with_format()` /
  `merge_range()` take `&Format`, not an owned value.
- I/O failures on `Workbook.close()` (bad path, permissions, disk
  full) now raise `OSError` instead of the generic `ValueError` used
  for parameter/limit errors, so callers can distinguish the two.
- `merge_range()` now preserves numeric and boolean cell types
  (previously stringified every merged value, which broke `SUM()` over
  a merged numeric range).

### Fixed
- Removed `panic = "abort"` from the release profile: for a PyO3
  extension this turns any Rust panic into a hard crash of the whole
  Python process instead of a catchable exception, which is a
  reliability regression, not a pure performance win.
- Several documentation inaccuracies: an unverified "drop-in
  replacement for Python xlsxwriter" claim (false -- the two projects
  are unrelated, and the APIs differ in real ways), an unverifiable
  "most feature-complete"/"full feature parity" superlative (charts,
  conditional formatting, data validation, and tables are all still
  unimplemented), a factually incorrect implication that Python's
  `XlsxWriter` package uses this project's `rust_xlsxwriter` crate (it
  doesn't -- they're separate, unrelated projects), and benchmark
  figures that were presented as current without noting they predated
  this release's `rust_xlsxwriter` upgrade.

### Tests
- Regression tests for the unsafe Arrow PyCapsule ownership-transfer
  code (`write_dataframe()`): repeated calls, multiple worksheets in
  one workbook, and the zero-row edge case.
- Tests locking in the `constant_memory` API contract and its
  row-order enforcement, including the write-column-then-write-earlier-
  row edge case (validates against the *last* row a multi-row call
  touched, not just the first).
- Tests for `autofilter()` (correct range, out-of-range rejection) and
  `define_name()`: global and sheet-scoped names, and the real
  validation rules `rust_xlsxwriter` enforces (name must start with a
  letter or underscore, and can't contain certain characters).
  Duplicate names are NOT rejected -- confirmed that's
  `rust_xlsxwriter`'s own behavior, not a gap in this binding.
- Tests for `Table`/`TableColumn`: basic creation, total row with a
  built-in function (verified the exact generated `SUBTOTAL()`
  formula, not just that it didn't crash), the custom-formula escape
  hatch for both total functions and calculated columns, per-column
  formats, banded rows/columns and other boolean options, style
  validation, and that `Table`/`TableColumn` are importable from the
  package root. Does NOT cover `set_alt_text()`/`set_alt_text_title()`
  -- see the Added section above for why those specifically couldn't
  be tested (or even compiled) at all in this environment.

## [0.1.0] - 2026-07-23

### Added
- Initial release of RVGSRust-XLSXWriter
- Core workbook and worksheet functionality
- Complete formatting API: borders, colors, fonts, alignment, patterns
- Cell merging with support for numeric and boolean cell types
- Formulas and hyperlink support
- Date/time writing capabilities
- Image insertion support
- Sheet operations: freeze panes, hide sheets, set tab colors, sheet protection
- Bulk write operations via `write_records()` for list-of-dicts data
- Zero-copy DataFrame support via `write_dataframe()` with Arrow PyCapsule Interface
- Support for int64, float64, string/utf8, large_utf8, and boolean Arrow column types
- Polars DataFrame integration with automatic Arrow conversion
- Pandas DataFrame integration with Arrow support (2.x+)
- PyArrow Table support
- Multi-threaded sheet assembly during workbook save
- Automatic multi-threading across worksheets (no configuration needed)
- Format method chaining for convenient API
- Comprehensive test suite with openpyxl validation
