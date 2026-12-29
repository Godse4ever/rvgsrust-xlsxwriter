use arrow::array::{
    Array, ArrayRef, BooleanArray, Date32Array, Date64Array, Float32Array, Float64Array,
    Int16Array, Int32Array, Int64Array, Int8Array, LargeStringArray, RecordBatch, StringArray,
    StringViewArray, TimestampMicrosecondArray, TimestampMillisecondArray,
    TimestampNanosecondArray, TimestampSecondArray, UInt16Array, UInt32Array, UInt64Array,
    UInt8Array,
};
use arrow::datatypes::{DataType as ArrowDataType, TimeUnit};
use arrow::ffi_stream::{ArrowArrayStreamReader, FFI_ArrowArrayStream};
use arrow::record_batch::RecordBatchReader;
use pyo3::prelude::*;
use pyo3::types::{PyBytes, PyCapsule, PyDict, PyDictMethods, PyList, PyListMethods, PyString};
use pyo3::PyRefMut;
use rust_xlsxwriter::{
    Color, DataValidation as RustDataValidation, DataValidationErrorStyle,
    DataValidationRule as DVRule, ExcelDateTime, Format as RustFormat, FormatAlign, FormatBorder,
    FormatPattern, Table as RustTable, TableColumn as RustTableColumn, TableFunction, TableStyle,
    Workbook as RustWorkbook, Worksheet as RustWorksheet,
};
use std::borrow::Cow;
use std::cell::{Cell, RefCell};
use std::collections::HashMap;
use std::io::{Cursor, Read, Write};
use std::sync::Arc;

// ============================================
// ERROR HELPER
// ============================================
// Converts any rust_xlsxwriter error (or other Display error) into a
// proper Python exception instead of being silently discarded, which
// is what the previous version did everywhere via `let _ = ...`.
fn to_pyerr<E: std::fmt::Display>(e: E) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(e.to_string())
}

// rust_xlsxwriter::XlsxError gets a more specific mapping than the
// generic to_pyerr() above: most of its variants (bad row/col, reused
// sheet name, merge-range overlap, etc.) really are ValueErrors -- a
// caller passed something invalid. But XlsxError::IoError wraps a
// std::io::Error from the underlying `save()`/file write (permissions,
// disk full, path doesn't exist) -- that's a different failure
// category a caller would reasonably want to catch separately (e.g.
// `except OSError` around a save() call vs `except ValueError` around
// a write() call), so it maps to Python's OSError instead. This is the
// path most likely to actually hit IoError in practice: see
// Workbook.close()'s call to save() below.
// -----------------------------------------------------------------------
// Row-height exact-value patch
// -----------------------------------------------------------------------
//
// Upstream's own Worksheet::set_row_height() converts the point value
// to pixels and rounds to the nearest integer for storage:
//   let pixel_height = (height * 4.0 / 3.0).round() as u32;
// then stores ONLY that integer pixel count -- rust_xlsxwriter's row
// metadata has no fractional-point field anywhere, even internally.
// Converting back to points for the XML `ht` attribute:
//   let height_in_chars = pixel_height as f64 * 0.75;
// reproduces the original value exactly only when it was already a
// multiple of 3 points; otherwise it's off by exactly 0.25pt in a
// fixed direction (height % 3 == 1 reads back low, == 2 reads back
// high). Confirmed via a real user's byte-level comparison against
// classic xlsxwriter (which stores/writes the exact point value with
// no unit conversion) and via direct source trace of both conversion
// steps above.
//
// Not fixable by calling a different upstream method -- the precision
// is destroyed at the storage layer (a u32), not at a conversion
// boundary reachable from any public API, including
// set_row_height_pixels() (which stores its input directly with no
// rounding at all, since pixels already are the storage unit -- that
// path was never lossy and isn't touched by any of this).
//
// The only lossless fix is a post-write XML patch: after
// rust_xlsxwriter writes the file, reopen it as a zip, rewrite the
// `ht="..."` attribute on each row the caller explicitly set a height
// on (recorded verbatim in Workbook.exact_row_heights at
// Worksheet.set_row_height() time, before precision is lost), and
// re-zip. A true no-op (returns the input unchanged, no zip touched at
// all) when no one called set_row_height() -- the common case.

// sheet_index (0-based, matches Worksheet.index and rust_xlsxwriter's
// own internal worksheets Vec position -- see add_worksheet() above
// for why those can't drift relative to each other) -> the ordered
// list of <sheet r:id="..."/> values from xl/workbook.xml's <sheets>
// element, read in document order. Deliberately NOT resolved as
// "worksheets/sheet{sheet_index+1}.xml" -- confirmed via source that
// chartsheets get their own, separate file-numbering counter
// (num_chartsheets vs num_worksheets in rust_xlsxwriter's package
// assembly), so a chartsheet interspersed before a given worksheet
// would desync any naive index-based guess from the real file name. A
// missing/malformed <sheets> element (shouldn't happen for a file this
// crate just wrote) yields an empty list, which safely resolves no
// parts, patching nothing rather than guessing wrong.
fn extract_sheet_rids_in_order(workbook_xml: &str) -> Vec<String> {
    let mut rids = Vec::new();
    let Some(sheets_start) = workbook_xml.find("<sheets") else {
        return rids;
    };
    let Some(sheets_end_rel) = workbook_xml[sheets_start..].find("</sheets>") else {
        return rids;
    };
    let sheets_block = &workbook_xml[sheets_start..sheets_start + sheets_end_rel];
    let mut search_from = 0;
    while let Some(tag_rel) = sheets_block[search_from..].find("<sheet ") {
        let tag_start = search_from + tag_rel;
        let Some(tag_end_rel) = sheets_block[tag_start..].find('>') else {
            break;
        };
        let tag = &sheets_block[tag_start..tag_start + tag_end_rel];
        if let Some(rid) = extract_attribute_value(tag, "r:id") {
            rids.push(rid.to_string());
        }
        search_from = tag_start + tag_end_rel + 1;
    }
    rids
}

// r:id -> Target, from xl/_rels/workbook.xml.rels' <Relationship
// Id="rIdN" ... Target="worksheets/sheetN.xml"/> elements. Targets in
// a rels file are relative to the part that owns the rels (xl/, for
// workbook.xml.rels), per the OOXML package-relationships convention.
fn extract_rid_to_target(rels_xml: &str) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let mut search_from = 0;
    while let Some(tag_rel) = rels_xml[search_from..].find("<Relationship ") {
        let tag_start = search_from + tag_rel;
        let Some(tag_end_rel) = rels_xml[tag_start..].find('>') else {
            break;
        };
        let tag = &rels_xml[tag_start..tag_start + tag_end_rel];
        if let (Some(id), Some(target)) = (
            extract_attribute_value(tag, "Id"),
            extract_attribute_value(tag, "Target"),
        ) {
            map.insert(id.to_string(), target.to_string());
        }
        search_from = tag_start + tag_end_rel + 1;
    }
    map
}

// Finds attr="value" within a single XML start tag's text and returns
// `value`. Anchors on `{attr}="` so e.g. looking for `r` never matches
// inside `r:id` or `spans` -- the search string includes the `="`
// itself, which only that exact attribute name can precede.
fn extract_attribute_value<'a>(tag: &'a str, attr: &str) -> Option<&'a str> {
    let needle = format!("{attr}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = start + tag[start..].find('"')?;
    Some(&tag[start..end])
}

// Rewrites the `ht="..."` attribute (or inserts one, with
// customHeight="1", if absent -- happens when the exact height the
// caller passed rounds to the sheet's default height, which upstream
// then doesn't bother writing an override for at all) on each row in
// `rows`, within one worksheet's already-generated XML text.
//
// Single forward pass over `xml`, not one `.find()` per row: an
// earlier version searched for each row's `<row r="N"` anchor with
// `out.find(...)` starting from the beginning of the (already-mutated,
// growing) string once per row in `rows` -- O(xml_size) per row
// patched, and since xml_size itself scales with row count, that's
// O(rows_patched * xml_size) overall, which is quadratic on exactly
// the export shape this feature exists for (most rows carrying an
// explicit height). Confirmed via a real user's cProfile trace and a
// doubling-ratio benchmark showing 3.84x cost per doubling by the
// third data point (true O(n^2) is 4x per doubling) -- fixed here by
// walking `xml` once, left to right, recording a (byte offset, bytes
// to replace, replacement text) patch for each row of interest as it's
// found, then applying every patch in one second pass that copies each
// "between" span verbatim and splices in the replacements -- O(xml_size
// + rows_patched log rows_patched) (the log factor is just sorting the
// patches by offset; HashMap iteration order isn't sorted, so this is
// the only way to build the second pass as one skip-and-splice
// traversal instead of the same string.find()-then-mutate pattern that
// caused the regression).
//
// Anchors on `<row r="{row+1}"` (the XML r attribute is 1-based; `row`
// here is the same 0-based value the caller passed to
// set_row_height()) -- including the closing quote in the search
// string, so row 1 can never prefix-match inside row 11's tag. A row
// in `rows` that doesn't appear in the XML at all (shouldn't happen
// for a row a successful set_row_height() call touched, but never
// assume) is silently skipped -- there's nothing to patch, not an
// error.
fn patch_row_heights_in_sheet_xml(xml: &str, rows: &HashMap<u32, f64>) -> String {
    if rows.is_empty() {
        return xml.to_string();
    }

    struct Patch {
        // Byte offset into the ORIGINAL `xml`, never the in-progress
        // output -- every patch's position is independent of any
        // other patch's replacement length, which is exactly what
        // lets the second pass below apply them all in one traversal
        // instead of needing to re-find anything after a mutation.
        start: usize,
        len: usize, // bytes to skip from `start` in the original (0 for a pure insertion)
        replacement: String,
    }

    let mut patches: Vec<Patch> = Vec::with_capacity(rows.len());
    let mut remaining = rows.len();
    let mut search_from = 0;

    while remaining > 0 {
        let Some(rel) = xml[search_from..].find("<row r=\"") else {
            break;
        };
        let row_start = search_from + rel;
        let num_start = row_start + "<row r=\"".len();
        let Some(num_len) = xml[num_start..].find('"') else {
            break;
        };
        let num_str = &xml[num_start..num_start + num_len];
        // Advance past this row's r="N" for the next search regardless
        // of whether it's one this call cares about -- this monotonic
        // advance is what keeps the whole while loop to one pass over
        // `xml`, rather than re-scanning from the start on each
        // iteration the way the old per-row `.find()` calls did.
        search_from = num_start + num_len + 1;

        let Ok(row_1_based) = num_str.parse::<u32>() else {
            continue;
        };
        let Some(row_0_based) = row_1_based.checked_sub(1) else {
            continue;
        };
        let Some(&height) = rows.get(&row_0_based) else {
            continue;
        };

        let Some(tag_end_rel) = xml[row_start..].find('>') else {
            continue;
        };
        let tag_end = row_start + tag_end_rel;
        let tag = &xml[row_start..tag_end];
        let formatted_height = height.to_string();

        if let Some(ht_val_start_rel) = tag.find("ht=\"") {
            let ht_val_start = row_start + ht_val_start_rel + "ht=\"".len();
            let Some(ht_val_len) = xml[ht_val_start..].find('"') else {
                continue;
            };
            patches.push(Patch {
                start: ht_val_start,
                len: ht_val_len,
                replacement: formatted_height,
            });
        } else {
            // No existing ht attribute -- insert right after the
            // r="N" attribute's closing quote (a pure insertion: 0
            // bytes of the original are consumed).
            let anchor_end = num_start + num_len + 1;
            patches.push(Patch {
                start: anchor_end,
                len: 0,
                replacement: format!(" ht=\"{formatted_height}\" customHeight=\"1\""),
            });
        }
        remaining -= 1;
    }

    if patches.is_empty() {
        return xml.to_string();
    }

    // HashMap iteration order isn't document order, so the patches
    // above aren't necessarily sorted by position even though they
    // were discovered while walking `xml` forward (a given `<row>`'s
    // patch is pushed as soon as it's found, in whatever order
    // `rows.get()` happened to be consulted -- no, actually: they ARE
    // discovered in document order, since the while loop walks `xml`
    // strictly left to right. This sort is defensive rather than
    // load-bearing, and its cost (O(k log k) for k patches, k <<
    // xml_size in every realistic case) is negligible next to the
    // O(xml_size) traversal itself.
    patches.sort_by_key(|p| p.start);

    let mut out = String::with_capacity(xml.len() + patches.len() * 24);
    let mut cursor = 0;
    for p in &patches {
        out.push_str(&xml[cursor..p.start]);
        out.push_str(&p.replacement);
        cursor = p.start + p.len;
    }
    out.push_str(&xml[cursor..]);
    out
}

fn read_zip_entry_to_string<R: Read + std::io::Seek>(
    archive: &mut zip::ZipArchive<R>,
    name: &str,
) -> PyResult<String> {
    let mut entry = archive.by_name(name).map_err(|e| {
        PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "row-height patch: couldn't find '{name}' in the generated xlsx: {e}"
        ))
    })?;
    let mut content = String::new();
    entry.read_to_string(&mut content).map_err(|e| {
        PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "row-height patch: couldn't read '{name}': {e}"
        ))
    })?;
    Ok(content)
}

// Entry point. `exact_heights` empty -> returns `xlsx_bytes` completely
// untouched (not even opened as a zip). Non-empty -> resolves which
// worksheet XML parts are actually affected, patches only those, and
// copies every other zip entry verbatim (raw_copy_file -- unchanged
// compression and all, so an untouched sheet's bytes are bit-identical
// to what rust_xlsxwriter itself would have produced). Any I/O or
// zip-format error here is propagated as a clean PyErr rather than
// silently falling back to the unpatched (lossy) bytes -- a failure
// this deep means something unexpected about the file's structure, and
// silently keeping the lossy output would hide that a promised exact
// round-trip didn't happen.
fn patch_row_heights(
    xlsx_bytes: Vec<u8>,
    exact_heights: &HashMap<usize, HashMap<u32, f64>>,
) -> PyResult<Vec<u8>> {
    if exact_heights.is_empty() {
        return Ok(xlsx_bytes);
    }

    let mut archive = zip::ZipArchive::new(Cursor::new(&xlsx_bytes)).map_err(|e| {
        PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "row-height patch: failed to open the generated xlsx as a zip archive: {e}"
        ))
    })?;

    let workbook_xml = read_zip_entry_to_string(&mut archive, "xl/workbook.xml")?;
    let rids_in_order = extract_sheet_rids_in_order(&workbook_xml);
    let rels_xml = read_zip_entry_to_string(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let rid_to_target = extract_rid_to_target(&rels_xml);

    let mut part_paths: HashMap<usize, String> = HashMap::new();
    for (sheet_index, rid) in rids_in_order.iter().enumerate() {
        if !exact_heights.contains_key(&sheet_index) {
            continue;
        }
        if let Some(target) = rid_to_target.get(rid) {
            part_paths.insert(sheet_index, format!("xl/{target}"));
        }
    }

    let mut patched_parts: HashMap<String, String> = HashMap::new();
    for (sheet_index, rows) in exact_heights {
        let Some(part_path) = part_paths.get(sheet_index) else {
            continue;
        };
        let xml = match patched_parts.get(part_path) {
            Some(existing) => existing.clone(),
            None => read_zip_entry_to_string(&mut archive, part_path)?,
        };
        let patched = patch_row_heights_in_sheet_xml(&xml, rows);
        patched_parts.insert(part_path.clone(), patched);
    }

    if patched_parts.is_empty() {
        // Every sheet_index in exact_heights failed to resolve to a
        // real part (shouldn't happen for a file this crate just
        // wrote) -- nothing to patch, return the original bytes rather
        // than doing a pointless rezip.
        return Ok(xlsx_bytes);
    }

    let mut out_buf: Vec<u8> = Vec::with_capacity(xlsx_bytes.len());
    {
        let mut writer = zip::ZipWriter::new(Cursor::new(&mut out_buf));
        for i in 0..archive.len() {
            let entry = archive.by_index(i).map_err(|e| {
                PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                    "row-height patch: failed to read zip entry {i}: {e}"
                ))
            })?;
            // zip 9 returns Result here (entry names can be invalid UTF-8).
            let name = entry
                .name()
                .map_err(|e| {
                    PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                        "row-height patch: zip entry {i} has an unreadable name: {e}"
                    ))
                })?
                .to_string();
            if let Some(new_xml) = patched_parts.get(&name) {
                let mut options = entry.options();
                if new_xml.len() as u64 > u64::from(u32::MAX) {
                    options = options.large_file(true);
                }
                writer.start_file(name, options).map_err(|e| {
                    PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                        "row-height patch: failed to start writing patched entry: {e}"
                    ))
                })?;
                writer.write_all(new_xml.as_bytes()).map_err(|e| {
                    PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                        "row-height patch: failed to write patched entry: {e}"
                    ))
                })?;
            } else {
                writer.raw_copy_file(entry).map_err(|e| {
                    PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                        "row-height patch: failed to copy an unpatched zip entry: {e}"
                    ))
                })?;
            }
        }
        writer.finish().map_err(|e| {
            PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                "row-height patch: failed to finalize the patched xlsx: {e}"
            ))
        })?;
    }
    Ok(out_buf)
}

fn xlsx_err_to_pyerr(e: rust_xlsxwriter::XlsxError) -> PyErr {
    match e {
        rust_xlsxwriter::XlsxError::IoError(io_err) => {
            PyErr::new::<pyo3::exceptions::PyOSError, _>(io_err.to_string())
        }
        // A failing writer (closed socket, full disk) surfaces from the zip
        // layer as ZipError::Io; it is an I/O failure like IoError, so OSError.
        rust_xlsxwriter::XlsxError::ZipError(zip::result::ZipError::Io(io_err)) => {
            PyErr::new::<pyo3::exceptions::PyOSError, _>(io_err.to_string())
        }
        // Temp dir problems are environmental (permissions, disk), not bad
        // input, so they are OSError like IoError; the message names the dir.
        e @ rust_xlsxwriter::XlsxError::TempFileError(..) => {
            PyErr::new::<pyo3::exceptions::PyOSError, _>(e.to_string())
        }
        other => PyErr::new::<pyo3::exceptions::PyValueError, _>(other.to_string()),
    }
}

// Pre-checks existence before handing off to rust_xlsxwriter so the
// error message includes the full path (the crate's own IoError
// message may not).
fn load_image(image_path: &str) -> PyResult<rust_xlsxwriter::Image> {
    if !std::path::Path::new(image_path).exists() {
        return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "file not found: '{image_path}'"
        )));
    }
    rust_xlsxwriter::Image::new(image_path).map_err(xlsx_err_to_pyerr)
}

/// An image argument is either a file path (str) or an `Image` object
/// (which can carry scaling, alt text, a hyperlink, ...).
fn image_arg(value: &Bound<'_, PyAny>) -> PyResult<rust_xlsxwriter::Image> {
    if let Ok(img) = value.downcast::<Image>() {
        return Ok(img.borrow().inner.clone());
    }
    if let Ok(path) = value.extract::<String>() {
        return load_image(&path);
    }
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
        "expected an image file path (str) or an Image object",
    ))
}

#[pyclass]
#[derive(Clone)]
struct Image {
    inner: rust_xlsxwriter::Image,
}

#[pymethods]
impl Image {
    /// Load an image from a file path (PNG, JPEG, GIF, BMP, WebP).
    #[new]
    fn py_new(path: &str) -> PyResult<Self> {
        Ok(Image {
            inner: load_image(path)?,
        })
    }

    /// Load an image from bytes already in memory.
    #[staticmethod]
    fn from_bytes(data: &[u8]) -> PyResult<Self> {
        Ok(Image {
            inner: rust_xlsxwriter::Image::new_from_buffer(data).map_err(xlsx_err_to_pyerr)?,
        })
    }

    fn set_width(&mut self, width: u32) {
        self.inner = self.inner.clone().set_width(width);
    }

    fn set_height(&mut self, height: u32) {
        self.inner = self.inner.clone().set_height(height);
    }

    fn set_scale_width(&mut self, scale: f64) {
        self.inner = self.inner.clone().set_scale_width(scale);
    }

    fn set_scale_height(&mut self, scale: f64) {
        self.inner = self.inner.clone().set_scale_height(scale);
    }

    /// Scale to fit inside width x height pixels, optionally keeping the
    /// aspect ratio.
    #[pyo3(signature = (width, height, keep_aspect_ratio=true))]
    fn set_scale_to_size(&mut self, width: f64, height: f64, keep_aspect_ratio: bool) {
        self.inner = self
            .inner
            .clone()
            .set_scale_to_size(width, height, keep_aspect_ratio);
    }

    fn set_alt_text(&mut self, alt_text: &str) {
        self.inner = self.inner.clone().set_alt_text(alt_text);
    }

    #[pyo3(signature = (enable=true))]
    fn set_decorative(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_decorative(enable);
    }

    /// One of move_and_size_with_cells, move_but_dont_size_with_cells
    /// (default for images), dont_move_or_size_with_cells or
    /// move_and_size_with_cells_after.
    fn set_object_movement(&mut self, option: &str) -> PyResult<()> {
        let parsed = parse_object_movement(option)?;
        self.inner = self.inner.clone().set_object_movement(parsed);
        Ok(())
    }

    /// Make the image a hyperlink (URL, `internal:Sheet1!A1` or `external:`).
    fn set_url(&mut self, url: &str) -> PyResult<()> {
        self.inner = self.inner.clone().set_url(url).map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// The image file's own size in pixels and DPI (as measured from the
    /// file, not affected by set_width()/set_scale_*()).
    fn width(&self) -> f64 {
        self.inner.width()
    }

    fn height(&self) -> f64 {
        self.inner.height()
    }

    fn width_dpi(&self) -> f64 {
        self.inner.width_dpi()
    }

    fn height_dpi(&self) -> f64 {
        self.inner.height_dpi()
    }
}

fn parse_header_image_position(name: &str) -> PyResult<rust_xlsxwriter::HeaderImagePosition> {
    use rust_xlsxwriter::HeaderImagePosition as P;
    match name.to_ascii_lowercase().as_str() {
        "left" => Ok(P::Left),
        "center" => Ok(P::Center),
        "right" => Ok(P::Right),
        other => Err(cf_type_err(
            "header image position",
            other,
            "left, center, right",
        )),
    }
}

fn parse_ignore_error(name: &str) -> PyResult<rust_xlsxwriter::IgnoreError> {
    use rust_xlsxwriter::IgnoreError as E;
    match name {
        "number_stored_as_text" => Ok(E::NumberStoredAsText),
        "formula_error" => Ok(E::FormulaError),
        "formula_differs" => Ok(E::FormulaDiffers),
        "formula_refers_to_empty_cells" => Ok(E::FormulaRefersToEmptyCells),
        "formula_omits_cells" => Ok(E::FormulaOmitsCells),
        "data_validation_error" => Ok(E::DataValidationError),
        "two_digit_text_year" => Ok(E::TwoDigitTextYear),
        "unlocked_cells_with_formula" => Ok(E::UnlockedCellsWithFormula),
        "inconsistent_column_formula" => Ok(E::InconsistentColumnFormula),
        other => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown ignore error type '{other}'. Expected one of: \
             number_stored_as_text, formula_error, formula_differs, \
             formula_refers_to_empty_cells, formula_omits_cells, \
             data_validation_error, two_digit_text_year, \
             unlocked_cells_with_formula, inconsistent_column_formula"
        ))),
    }
}

// Every path that mutates the workbook goes through
// RefCell::borrow_mut(). That panics on a double borrow, and a double
// borrow is genuinely reachable from Python rather than being an
// internal invariant: the bulk write paths hold the borrow across
// per-cell classify() calls, and classify() falls back to value.str()
// for unrecognised types, which runs arbitrary Python. A __str__ (or a
// __del__ triggered mid-loop) that touches the same Workbook re-enters
// borrow_mut() while the first borrow is still live.
//
// A panic there crosses the FFI boundary as pyo3's PanicException,
// which is catchable but reports only "already mutably borrowed:
// BorrowMutError" -- nothing about what the caller did or how to avoid
// it. try_borrow_mut() plus this message turns it into an ordinary,
// explicable Python exception instead.
fn reentrant_workbook_err() -> PyErr {
    PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(
        "Workbook is already being modified elsewhere. Either another thread \
         is currently writing to or saving this Workbook (the GIL is released \
         during save(), so saves genuinely overlap), or a value's \
         __str__/__repr__ (or a __del__) called back into the same Workbook \
         during a bulk write such as write_records(). Use one Workbook per \
         thread, and convert values to str before passing them in.",
    )
}

// ============================================
// COLOR HELPER
// ============================================
fn parse_color(color: &str) -> PyResult<Color> {
    if color.starts_with('#') && color.len() == 7 {
        if let (Ok(r), Ok(g), Ok(b)) = (
            u8::from_str_radix(&color[1..3], 16),
            u8::from_str_radix(&color[3..5], 16),
            u8::from_str_radix(&color[5..7], 16),
        ) {
            let rgb = ((r as u32) << 16) | ((g as u32) << 8) | (b as u32);
            return Ok(Color::RGB(rgb));
        }
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Invalid hex color '{color}': expected '#RRGGBB' with valid hex digits"
        )));
    }
    match color.to_lowercase().as_str() {
        "black" => Ok(Color::Black),
        "blue" => Ok(Color::Blue),
        "brown" => Ok(Color::Brown),
        "cyan" => Ok(Color::Cyan),
        "gray" | "grey" => Ok(Color::Gray),
        "green" => Ok(Color::Green),
        "lime" => Ok(Color::Lime),
        "magenta" => Ok(Color::Magenta),
        "navy" => Ok(Color::Navy),
        "orange" => Ok(Color::Orange),
        "pink" => Ok(Color::Pink),
        "purple" => Ok(Color::Purple),
        "red" => Ok(Color::Red),
        "silver" => Ok(Color::Silver),
        "white" => Ok(Color::White),
        "yellow" => Ok(Color::Yellow),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown color '{color}'. Expected a '#RRGGBB' hex string or one of:              black, blue, brown, cyan, gray/grey, green, lime, magenta, navy,              orange, pink, purple, red, silver, white, yellow"
        ))),
    }
}

fn parse_diagonal_border(name: &str) -> PyResult<rust_xlsxwriter::FormatDiagonalBorder> {
    use rust_xlsxwriter::FormatDiagonalBorder as D;
    match name.to_ascii_lowercase().as_str() {
        "none" => Ok(D::None),
        "up" => Ok(D::BorderUp),
        "down" => Ok(D::BorderDown),
        "up_down" => Ok(D::BorderUpDown),
        other => Err(cf_type_err(
            "diagonal border type",
            other,
            "none, up, down, up_down",
        )),
    }
}

fn parse_border(border: &str) -> PyResult<FormatBorder> {
    match border.to_lowercase().as_str() {
        "thin" => Ok(FormatBorder::Thin),
        "medium" => Ok(FormatBorder::Medium),
        "thick" => Ok(FormatBorder::Thick),
        "dashed" => Ok(FormatBorder::Dashed),
        "dotted" => Ok(FormatBorder::Dotted),
        "double" => Ok(FormatBorder::Double),
        "hair" => Ok(FormatBorder::Hair),
        "medium_dashed" => Ok(FormatBorder::MediumDashed),
        "dash_dot" => Ok(FormatBorder::DashDot),
        "medium_dash_dot" => Ok(FormatBorder::MediumDashDot),
        "dash_dot_dot" => Ok(FormatBorder::DashDotDot),
        "medium_dash_dot_dot" => Ok(FormatBorder::MediumDashDotDot),
        "slant_dash_dot" => Ok(FormatBorder::SlantDashDot),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown border style '{border}'. Expected one of: thin, medium, thick, \
             dashed, dotted, double, hair, medium_dashed, dash_dot, medium_dash_dot, \
             dash_dot_dot, medium_dash_dot_dot, slant_dash_dot"
        ))),
    }
}

// Maps each of the 8 error codes Excel recognizes to a formula that
// genuinely evaluates to that same error, so a live recalculation in
// Excel (e.g. the user hits F9) stays consistent with the cached
// result write_error() sets below -- not just a syntactically-valid
// placeholder. #GETTING_DATA is the one exception: it only ever occurs
// transiently during a live external-data-connection refresh and
// can't be constructed via a static formula at all, so NA() is used
// there purely as a harmless placeholder; the cached value is the only
// way to represent it, by definition.
fn parse_error_code(error_code: &str) -> PyResult<&'static str> {
    match error_code {
        "#DIV/0!" => Ok("1/0"),
        "#N/A" => Ok("NA()"),
        "#NAME?" => Ok("_RVGSRUST_UNDEFINED_FUNCTION_()"),
        "#NULL!" => Ok("A1 A2"),
        "#NUM!" => Ok("SQRT(-1)"),
        "#REF!" => Ok("OFFSET(A1,-1,0)"),
        "#VALUE!" => Ok("\"a\"+1"),
        "#GETTING_DATA" => Ok("NA()"),
        other => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown error code '{other}'. Expected one of: #DIV/0!, #N/A, #NAME?, \
             #NULL!, #NUM!, #REF!, #VALUE!, #GETTING_DATA"
        ))),
    }
}

fn parse_font_script(script: &str) -> PyResult<rust_xlsxwriter::FormatScript> {
    match script.to_lowercase().as_str() {
        "none" => Ok(rust_xlsxwriter::FormatScript::None),
        "superscript" => Ok(rust_xlsxwriter::FormatScript::Superscript),
        "subscript" => Ok(rust_xlsxwriter::FormatScript::Subscript),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown font script '{script}'. Expected one of: none, superscript, subscript"
        ))),
    }
}

// ============================================
// CELL VALUE CLASSIFICATION
// ============================================
// Shared by write / write_row / write_column so the Python-value-to-
// Rust-type dispatch logic exists in exactly one place instead of
// being copy-pasted four times.
//
// IMPORTANT: bool must be checked BEFORE f64/i64. Python's bool is a
// subclass of int, and PyO3's numeric extraction happily converts a
// bool into 1.0/0.0 if given the chance -- so checking numeric types
// first would silently turn True/False into numbers instead of real
// boolean cells (this was a real bug in the original ordering).
enum CellValue<'a> {
    Blank,
    // Cow rather than String so the Arrow path can borrow straight out of
    // the columnar string buffer instead of heap-allocating a String per
    // cell that is dropped again immediately after write_string(). The
    // Python paths still produce Cow::Owned, since the PyString they read
    // from is a temporary that does not outlive the classify() call.
    Str(Cow<'a, str>),
    Num(f64),
    Bool(bool),
    // Excel serial date/datetime -- days since 1899-12-30, fractional
    // part being time of day. Deliberately NOT folded into Num: Excel
    // stores dates as plain f64 and decides how to display them purely
    // from the cell's number format, so a serial written as a bare
    // number renders as "45123" rather than "2023-07-14". Keeping these
    // as distinct variants lets write_value() attach a date format.
    // Date is whole-day (yyyy-mm-dd); DateTime carries a time component.
    Date(f64),
    DateTime(f64),
    // datetime.time as a fraction of a day, shown as hh:mm:ss. Previously
    // anything that wasn't a number/str/date fell through to str() and was
    // written as TEXT ("13:30:15"), which can't be summed or sorted as a
    // time. Duration is a datetime.timedelta in days, shown as [h]:mm:ss
    // so values over 24h don't wrap.
    Time(f64),
    Duration(f64),
}

/// Excel's Conditional Formatting dialog doesn't let you tick "Stop If True"
/// for a rule that formats with a data bar, color scale or icon set
/// (Microsoft: "You can't select or clear the Stop If True check box if the
/// rule formats by using a data bar, color scale, or icon set"), so
/// rust_xlsxwriter 0.105+ deliberately never writes it for them. The setter
/// stays for API symmetry; this makes the no-op visible instead of silent.
fn warn_stop_if_true_ignored(py: Python<'_>, kind: &str) -> PyResult<()> {
    let cls = py.get_type_bound::<pyo3::exceptions::PyUserWarning>();
    PyErr::warn_bound(
        py,
        cls.as_any(),
        &format!(
            "set_stop_if_true() has no effect on {kind}: Excel doesn't offer \"Stop If True\" \
             for data bars, color scales or icon sets, so it is never written."
        ),
        1,
    )
}

/// Turn a Rust panic that escaped rust_xlsxwriter into a normal, catchable
/// Python exception. Left alone, PyO3 raises `PanicException`, which derives
/// from BaseException: `except Exception` does not catch it, so one bad input
/// (or a full disk during a streaming write) would unwind through user code.
/// I/O failures surface as OSError; anything else as RuntimeError with the
/// original message so it can be reported.
fn panic_to_pyerr(payload: Box<dyn std::any::Any + Send>) -> PyErr {
    let msg = payload
        .downcast_ref::<String>()
        .cloned()
        .or_else(|| payload.downcast_ref::<&str>().map(|s| (*s).to_string()))
        .unwrap_or_else(|| "unknown panic".to_string());
    if msg.contains("Couldn't write to xml file")
        || msg.contains("Couldn't write to")
        || msg.contains("os error")
        || msg.contains("Os {")
    {
        PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
            "I/O error while writing the workbook (disk full or unwritable temp directory?): {msg}"
        ))
    } else {
        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
            "internal error in rust_xlsxwriter (this is a bug; please report it with the call that triggered it): {msg}"
        ))
    }
}

fn guard<T>(f: impl FnOnce() -> PyResult<T>) -> PyResult<T> {
    match std::panic::catch_unwind(std::panic::AssertUnwindSafe(f)) {
        Ok(r) => r,
        Err(payload) => Err(panic_to_pyerr(payload)),
    }
}

/// Memory an area-proportional call needs. add_table() and merge_range()
/// reserve every cell of the range up front (about 55 and 160 bytes per
/// cell), so an enormous range doesn't fail with an exception: the
/// allocation aborts the whole Python process. Warn when it gets heavy and
/// refuse when it can only end in an abort or the OOM killer.
fn check_area_cost(
    py: Python<'_>,
    what: &str,
    rows: u64,
    cols: u64,
    bytes_per_cell: u64,
) -> PyResult<()> {
    const WARN_BYTES: u64 = 2 << 30;
    const REFUSE_BYTES: u64 = 32 << 30;
    let cells = rows.saturating_mul(cols);
    let bytes = cells.saturating_mul(bytes_per_cell);
    if bytes >= REFUSE_BYTES {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "{what} over {rows} rows x {cols} columns ({cells} cells) would need roughly {} GB of memory; \
             refusing, because the allocation would abort the Python process. Use a smaller range.",
            bytes >> 30
        )));
    }
    if bytes >= WARN_BYTES {
        let cls = py.get_type_bound::<pyo3::exceptions::PyUserWarning>();
        PyErr::warn_bound(
            py,
            cls.as_any(),
            &format!(
                "{what} over {rows} rows x {cols} columns ({cells} cells) needs roughly {:.1} GB of memory.",
                bytes as f64 / (1u64 << 30) as f64
            ),
            1,
        )?;
    }
    Ok(())
}

/// Largest integer an f64 holds exactly. Excel stores every number as a
/// double, so integers beyond this silently lose their low digits.
const MAX_SAFE_INT: f64 = 9_007_199_254_740_992.0;

fn warn_unsafe_ints(py: Python<'_>, what: &str) -> PyResult<()> {
    let cls = py.get_type_bound::<pyo3::exceptions::PyUserWarning>();
    PyErr::warn_bound(
        py,
        cls.as_any(),
        &format!(
            "{what} contains integers beyond 2**53 (9,007,199,254,740,992). Excel \
             stores numbers as 64-bit floats, so these lose their low digits in \
             the file (e.g. 2**60+1 is saved as 2**60). Convert such IDs to \
             strings first if you need every digit."
        ),
        1,
    )
}

// Excel's day-zero is 1899-12-30; the Unix epoch (1970-01-01) is serial
// 25569. Arrow stores all its date/time types as an offset from the Unix
// epoch, so every conversion below is (value / units_per_day) + 25569.
const EXCEL_UNIX_EPOCH_DAYS: f64 = 25569.0;

// Single source of truth for the supported-type list, so the two error
// paths (per-column schema check and resolve_arrow_column's fallback)
// can't drift apart as coverage grows.
const SUPPORTED_ARROW_TYPES: &str = "supported: int8/16/32/64, uint8/16/32/64, \
     float16/32/64, decimal128/256, string/utf8, large_utf8, utf8view, \
     categorical/dictionary (of any supported type), bool, null, date32, date64, \
     time32/time64, timestamp[s|ms|us|ns], duration[s|ms|us|ns]. Binary, list, \
     struct, map, interval and union columns have no Excel representation: \
     convert them (for example to strings) first";

fn classify(value: &Bound<'_, PyAny>) -> PyResult<CellValue<'static>> {
    if value.is_none() {
        Ok(CellValue::Blank)
    } else if let Ok(b) = value.extract::<bool>() {
        // Must stay first, before both numeric checks below: Python's
        // bool is an int subclass and PyO3 will happily coerce it to
        // f64/i64 if given the chance, silently turning True/False into
        // numbers instead of real boolean cells.
        Ok(CellValue::Bool(b))
    } else if let Ok(f) = value.extract::<f64>() {
        if f.abs() > MAX_SAFE_INT && value.is_instance_of::<pyo3::types::PyInt>() {
            warn_unsafe_ints(value.py(), "write(): a value")?;
        }
        // Numeric checks before the String check: strings don't have
        // __float__/__index__, so this never misclassifies a string --
        // it just avoids paying for a failed String-extraction attempt
        // on every number, which is the common case for numeric-heavy
        // data.
        //
        // No separate i64 branch: PyO3's f64 extraction already succeeds
        // for any Python int (CPython's number protocol coerces int to
        // float here even without an explicit __float__), and it runs
        // first, so a would-be i64 branch below this point would never
        // execute -- and even if it somehow did, it would just cast
        // back to f64 anyway. Removed as dead code.
        Ok(CellValue::Num(f))
    } else if let Ok(s) = value.extract::<String>() {
        Ok(CellValue::Str(Cow::Owned(s)))
    } else if let Some(cv) = classify_special(value)? {
        Ok(cv)
    } else if value.hasattr("toordinal")? {
        // datetime.date, datetime.datetime, and pandas.Timestamp all
        // implement toordinal() -- the standard Python date protocol
        // marker -- and nothing else classify() sees here does (plain
        // numbers and strings don't have it), so this is a safe,
        // specific signal without importing the datetime module or
        // depending on PyO3's chrono feature. Previously nothing here
        // matched a date-like object at all: it fell through silently
        // to the final str(value) fallback below and got written as a
        // text cell ("2024-06-21") instead of a real Excel date -- no
        // error, no warning. hasattr("hour") distinguishes date-only
        // (datetime.date lacks it) from a full datetime (datetime.datetime
        // and pandas.Timestamp both have it), matching write_date_py()/
        // write_datetime_py()'s own approach below.
        if value.hasattr("hour")? {
            let edt = extract_excel_datetime_full(value)?;
            Ok(CellValue::DateTime(edt.to_excel()))
        } else {
            let edt = extract_excel_date(value)?;
            Ok(CellValue::Date(edt.to_excel()))
        }
    } else if value.hasattr("total_seconds")? {
        // datetime.timedelta / pandas.Timedelta
        let secs: f64 = value.call_method0("total_seconds")?.extract()?;
        Ok(CellValue::Duration(secs / 86_400.0))
    } else if value.hasattr("hour")? && value.hasattr("microsecond")? {
        // datetime.time (date-likes were handled above via toordinal)
        let h: f64 = value.getattr("hour")?.extract()?;
        let m: f64 = value.getattr("minute")?.extract()?;
        let sec: f64 = value.getattr("second")?.extract()?;
        let us: f64 = value.getattr("microsecond")?.extract()?;
        Ok(CellValue::Time(
            (h * 3600.0 + m * 60.0 + sec + us / 1e6) / 86_400.0,
        ))
    } else {
        Ok(CellValue::Str(Cow::Owned(value.str()?.to_string())))
    }
}

/// Values that must be recognised BEFORE the generic toordinal/str paths:
/// pandas missing-value singletons (NA, NaT -- NaT even claims toordinal and
/// then crashes) and numpy datetime64/timedelta64 scalars (which otherwise
/// become their repr text). Returns None for everything else.
fn classify_special(value: &Bound<'_, PyAny>) -> PyResult<Option<CellValue<'static>>> {
    let ty = value.get_type();
    let name = ty.name()?.to_string();
    match name.as_str() {
        "NAType" | "NaTType" => Ok(Some(CellValue::Blank)),
        "datetime64" | "timedelta64" => {
            let unit = if name == "datetime64" {
                "datetime64[us]"
            } else {
                "timedelta64[us]"
            };
            let item = value
                .call_method1("astype", (unit,))?
                .call_method0("item")?;
            if item.is_none() {
                return Ok(Some(CellValue::Blank)); // numpy NaT
            }
            if item.extract::<i64>().is_ok() {
                // numpy returns a bare int when the value is outside
                // Python's datetime range.
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "{name} value is outside the range Excel can represent"
                )));
            }
            classify(&item).map(Some)
        }
        _ => Ok(None),
    }
}

// rust_xlsxwriter 0.75 exposes separate `write_x` (unformatted) and
// `write_x_with_format` methods rather than an `Option<&Format>`
// parameter, so we branch once here instead of at every call site.
/// Adapts a Python file-like object (anything with `write(bytes)`) to
/// `std::io::Write`, for streaming mode. The GIL is taken per call, so the
/// zip writer can run with it released; a Python exception from `write()`
/// becomes an `io::Error`, which surfaces as OSError.
struct PyWriter {
    target: Py<PyAny>,
}

impl std::io::Write for PyWriter {
    fn write(&mut self, buf: &[u8]) -> std::io::Result<usize> {
        Python::with_gil(|py| {
            let chunk = pyo3::types::PyBytes::new_bound(py, buf);
            let written = self
                .target
                .call_method1(py, "write", (chunk,))
                .map_err(|e| std::io::Error::other(e.to_string()))?;
            // Binary file objects return the byte count; some writers
            // (and Python's io.RawIOBase subclasses) return None for "all".
            if written.is_none(py) {
                Ok(buf.len())
            } else {
                Ok(written
                    .extract::<usize>(py)
                    .unwrap_or(buf.len())
                    .min(buf.len()))
            }
        })
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Python::with_gil(|py| {
            if self.target.bind(py).hasattr("flush").unwrap_or(false) {
                self.target
                    .call_method0(py, "flush")
                    .map_err(|e| std::io::Error::other(e.to_string()))?;
            }
            Ok(())
        })
    }
}

/// Which non-finite kind a value is, as a bit for Worksheet::nonfinite.
fn nonfinite_bit(n: f64) -> u8 {
    if n.is_nan() {
        NF_NAN
    } else if n > 0.0 {
        NF_INF
    } else {
        NF_NEG_INF
    }
}
const NF_NAN: u8 = 1;
const NF_INF: u8 = 2;
const NF_NEG_INF: u8 = 4;

fn write_value(
    sheet: &mut RustWorksheet,
    row: u32,
    col: u16,
    cv: &CellValue<'_>,
    fmt: Option<&RustFormat>,
    nf: u8,
) -> Result<(), rust_xlsxwriter::XlsxError> {
    match (cv, fmt) {
        // Excel stores neither NaN nor infinity. Unless the user chose their
        // own text with set_nan_value()/set_infinity_value()/
        // set_neg_infinity_value() (then upstream writes that text, as
        // before), NaN -- which means "missing" -- is an empty cell, as
        // pandas writes it, and +/-Infinity is Excel's #NUM! error: visible
        // and numeric-typed, instead of the text "INF" in a number column.
        (CellValue::Num(n), f) if !n.is_finite() && nf & nonfinite_bit(*n) == 0 => {
            if n.is_nan() {
                match f {
                    Some(f) => sheet.write_blank(row, col, f).map(|_| ()),
                    None => Ok(()),
                }
            } else {
                match f {
                    Some(f) => sheet.write_formula_with_format(row, col, "SQRT(-1)", f)?,
                    None => sheet.write_formula(row, col, "SQRT(-1)")?,
                };
                sheet.set_formula_result(row, col, "#NUM!");
                Ok(())
            }
        }
        (CellValue::Blank, Some(f)) => sheet.write_blank(row, col, f).map(|_| ()),
        (CellValue::Blank, None) => Ok(()), // nothing meaningful to write without a format
        (CellValue::Str(s), Some(f)) => sheet
            .write_string_with_format(row, col, s.as_ref(), f)
            .map(|_| ()),
        (CellValue::Str(s), None) => sheet.write_string(row, col, s.as_ref()).map(|_| ()),
        (CellValue::Num(n), Some(f)) => sheet.write_number_with_format(row, col, *n, f).map(|_| ()),
        (CellValue::Num(n), None) => sheet.write_number(row, col, *n).map(|_| ()),
        (CellValue::Bool(b), Some(f)) => {
            sheet.write_boolean_with_format(row, col, *b, f).map(|_| ())
        }
        (CellValue::Bool(b), None) => sheet.write_boolean(row, col, *b).map(|_| ()),
        (CellValue::Time(n), f) => {
            let fmt = match f {
                Some(f) if has_num_format(f) => f.clone(),
                Some(f) => f.clone().set_num_format("hh:mm:ss"),
                None => RustFormat::new().set_num_format("hh:mm:ss"),
            };
            sheet
                .write_number_with_format(row, col, *n, &fmt)
                .map(|_| ())
        }
        (CellValue::Duration(n), f) => {
            let fmt = match f {
                Some(f) if has_num_format(f) => f.clone(),
                Some(f) => f.clone().set_num_format("[h]:mm:ss"),
                None => RustFormat::new().set_num_format("[h]:mm:ss"),
            };
            sheet
                .write_number_with_format(row, col, *n, &fmt)
                .map(|_| ())
        }
        // from_serial_datetime() range-checks against 0.0..2_958_466.0
        // (Excel years 1900-9999) and returns Err outside it, so dates
        // Excel physically cannot represent surface as a Python
        // exception rather than being silently clamped or wrapped.
        // A caller's Format that sets no number format (say, only bold or a
        // fill) used to leave the cell showing the bare serial number
        // ("45293"). The default date/datetime format is now filled in
        // underneath it, as write_dataframe() already did; a Format that
        // does set a number format is used untouched.
        (CellValue::Date(n), Some(f)) => {
            let edt = ExcelDateTime::from_serial_datetime(*n)?;
            if has_num_format(f) {
                sheet.write_datetime_with_format(row, col, &edt, f)?;
            } else {
                let merged = f.clone().set_num_format("yyyy-mm-dd");
                sheet.write_datetime_with_format(row, col, &edt, &merged)?;
            }
            Ok(())
        }
        (CellValue::DateTime(n), Some(f)) => {
            let edt = ExcelDateTime::from_serial_datetime(*n)?;
            if has_num_format(f) {
                sheet.write_datetime_with_format(row, col, &edt, f)?;
            } else {
                let merged = f.clone().set_num_format("yyyy-mm-dd hh:mm:ss");
                sheet.write_datetime_with_format(row, col, &edt, &merged)?;
            }
            Ok(())
        }
        // No format supplied: a date/datetime cell is, at the OOXML
        // level, nothing but a plain number -- there's no distinct
        // "date" cell type. Without a date-shaped number format, Excel
        // renders the bare serial (e.g. "45455") and readers like
        // openpyxl hand it back as a float, not a date, which would
        // silently defeat the entire point of classify() detecting the
        // date in the first place. Apply the same default formats
        // already used for unformatted date/datetime Arrow columns
        // (see write_dataframe()'s col_fmts_owned above) so a bare
        // classify()-routed write (ws.write(), write_row(), etc. with
        // no format arg) still round-trips as a real date.
        (CellValue::Date(n), None) => {
            let edt = ExcelDateTime::from_serial_datetime(*n)?;
            let default_fmt = RustFormat::new().set_num_format("yyyy-mm-dd");
            sheet.write_datetime_with_format(row, col, &edt, &default_fmt)?;
            Ok(())
        }
        (CellValue::DateTime(n), None) => {
            let edt = ExcelDateTime::from_serial_datetime(*n)?;
            let default_fmt = RustFormat::new().set_num_format("yyyy-mm-dd hh:mm:ss");
            sheet.write_datetime_with_format(row, col, &edt, &default_fmt)?;
            Ok(())
        }
    }
}

fn merge_value(
    sheet: &mut RustWorksheet,
    first_row: u32,
    first_col: u16,
    last_row: u32,
    last_col: u16,
    cv: &CellValue<'_>,
    fmt: &RustFormat,
    nf: u8,
) -> Result<(), rust_xlsxwriter::XlsxError> {
    // merge_range() itself only accepts a plain &str -- confirmed this
    // is still true as of rust_xlsxwriter 0.95.0 (checked the actual
    // source directly; it isn't generic over IntoExcelData like
    // write_string/write_number/etc are), so a version bump alone
    // wouldn't fix this. The crate's own documentation demonstrates the
    // correct workaround: establish the merge (and its format) with an
    // empty string, then overwrite the anchor cell with the real typed
    // value via the appropriate write_x_with_format call. This
    // preserves numeric/boolean cell types across the merge, so e.g.
    // SUM() over a merged numeric range still works, instead of every
    // merged value silently becoming text.
    sheet.merge_range(first_row, first_col, last_row, last_col, "", fmt)?;
    write_value(sheet, first_row, first_col, cv, Some(fmt), nf)
}

// ============================================
// ARROW ZERO-COPY DATAFRAME READING
// ============================================
// Reads a Polars/Pandas/PyArrow object into native arrow-rs RecordBatches
// via the Arrow PyCapsule Interface (__arrow_c_stream__), without
// extracting individual Python objects per cell. Covers the integer and
// float widths, the three string encodings, bool, and the date/timestamp
// types; decimal, list, struct and dictionary-encoded columns are still
// tracked as follow-up work.

/// Builds a lazy RecordBatch reader over any object exposing `__arrow_c_stream__`
/// (pyarrow.Table, pandas.DataFrame 2.x+) or a `.to_arrow()` method
/// (polars.DataFrame, which returns a pyarrow object with the capsule
/// method).
fn arrow_stream_reader(obj: &Bound<'_, PyAny>) -> PyResult<ArrowArrayStreamReader> {
    let stream_source: Bound<'_, PyAny> = if obj.hasattr("__arrow_c_stream__")? {
        obj.clone()
    } else if obj.hasattr("to_arrow")? {
        obj.call_method0("to_arrow")?
    } else {
        return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "write_dataframe() expects an object exposing __arrow_c_stream__ \
             (pyarrow.Table, pandas.DataFrame) or a .to_arrow() method (polars.DataFrame)",
        ));
    };

    let capsule_obj = stream_source.call_method0("__arrow_c_stream__")?;
    let capsule = capsule_obj.downcast::<PyCapsule>().map_err(|_| {
        PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "__arrow_c_stream__() did not return a PyCapsule",
        )
    })?;

    // Validate the capsule name per the Arrow C Data Interface spec.
    // The spec mandates the name "arrow_array_stream" for stream capsules.
    // Accepting an unnamed or differently-named capsule from a buggy/malicious
    // object could hand us a pointer to an unrelated struct, causing UB in the
    // unsafe block below. PyCapsule::name() returns None for unnamed capsules.
    let capsule_name = capsule.name().ok().flatten();
    let expected = c"arrow_array_stream";
    if capsule_name != Some(expected) {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "__arrow_c_stream__() returned a PyCapsule with unexpected name {:?}; expected \"arrow_array_stream\"",
            capsule_name.map(|c| c.to_string_lossy().into_owned())
        )));
    }

    let raw_ptr = capsule.pointer() as *mut FFI_ArrowArrayStream;
    if raw_ptr.is_null() {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "__arrow_c_stream__() returned a null pointer",
        ));
    }

    // SAFETY: raw_ptr points at a valid, producer-allocated
    // ArrowArrayStream C struct for the lifetime of `capsule_obj` (which
    // we're still holding above). ptr::read takes a bitwise copy of the
    // struct -- including its function-pointer callbacks and
    // private_data pointer -- giving us an owned FFI_ArrowArrayStream
    // whose Drop impl will call the stream's release() callback exactly
    // once. Per the Arrow C Data Interface spec, once a consumer takes
    // ownership this way it MUST null out the *original* struct's
    // release field so the capsule's own destructor doesn't invoke
    // release() a second time on the same private_data (a double-free).
    let stream: FFI_ArrowArrayStream = unsafe {
        let s = std::ptr::read(raw_ptr);
        (*raw_ptr).release = None;
        s
    };

    ArrowArrayStreamReader::try_new(stream).map_err(to_pyerr)
}

/// A typed reference into one column of a RecordBatch, resolved once per
/// batch rather than re-checked on every cell.
enum ArrowColumn<'a> {
    Int8(&'a Int8Array),
    Int16(&'a Int16Array),
    Int32(&'a Int32Array),
    Int64(&'a Int64Array),
    UInt8(&'a UInt8Array),
    UInt16(&'a UInt16Array),
    UInt32(&'a UInt32Array),
    UInt64(&'a UInt64Array),
    Float32(&'a Float32Array),
    Float64(&'a Float64Array),
    Utf8(&'a StringArray),
    LargeUtf8(&'a LargeStringArray),
    // Utf8View = default string type in Polars >= 1.0 (Arrow StringView)
    Utf8View(&'a StringViewArray),
    Bool(&'a BooleanArray),
    // Date32 = days since Unix epoch, Date64 = milliseconds since Unix
    // epoch (Arrow specifies Date64 values should be exact multiples of
    // a whole day). Both render as date-only.
    Date32(&'a Date32Array),
    Date64(&'a Date64Array),
    // Timestamp[ns] is what pandas' default datetime64[ns] dtype maps to,
    // so it's the common case rather than an exotic one.
    TimestampSecond(&'a TimestampSecondArray),
    TimestampMillisecond(&'a TimestampMillisecondArray),
    TimestampMicrosecond(&'a TimestampMicrosecondArray),
    TimestampNanosecond(&'a TimestampNanosecondArray),
}

// Column types the fast path doesn't read directly are normalised first:
// categorical/dictionary columns are decoded to their values, decimals become
// numbers, null columns become empty, float16 widens to float32, and times
// and durations become Excel's fraction-of-a-day numbers (with an hh:mm:ss /
// [h]:mm:ss default format, like dates get theirs).
enum Norm {
    Keep,
    Cast(ArrowDataType),
    // Value in `units`, divided by units-per-day, shown as hh:mm:ss
    TimeDays(f64),
    // Same arithmetic, shown as [h]:mm:ss so 30 hours doesn't wrap to 06:00
    DurationDays(f64),
}

/// Default number format for a column kind (see plan_column).
fn default_num_format(kind: u8) -> Option<&'static str> {
    match kind {
        1 => Some("yyyy-mm-dd"),
        2 => Some("yyyy-mm-dd hh:mm:ss"),
        3 => Some("hh:mm:ss"),
        4 => Some("[h]:mm:ss"),
        _ => None,
    }
}

/// Apply the `index` policy to a pandas DataFrame (see
/// dataframe._pandas_for_arrow); anything else passes through unchanged.
fn prepare_index<'py>(
    py: Python<'py>,
    data: &Bound<'py, PyAny>,
    index: Option<bool>,
) -> PyResult<Bound<'py, PyAny>> {
    let module: String = data
        .get_type()
        .getattr("__module__")
        .and_then(|m| m.extract())
        .unwrap_or_default();
    if module.starts_with("pandas") {
        py.import_bound("rvgsrust_xlsxwriter.dataframe")?
            .call_method1("_pandas_for_arrow", (data, index))
    } else if index == Some(true) {
        Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "write_dataframe(index=True) only applies to pandas DataFrames; \
             Polars and Arrow tables have no index",
        ))
    } else {
        Ok(data.clone())
    }
}

fn units_per_day(unit: &TimeUnit) -> f64 {
    match unit {
        TimeUnit::Second => 86_400.0,
        TimeUnit::Millisecond => 86_400_000.0,
        TimeUnit::Microsecond => 86_400_000_000.0,
        TimeUnit::Nanosecond => 86_400_000_000_000.0,
    }
}

/// How a column of this type is written: (normalisation, default number
/// format kind: 0 none, 1 date, 2 datetime, 3 time, 4 duration). None means
/// the type has no Excel representation.
fn plan_column(dt: &ArrowDataType) -> Option<(Norm, u8)> {
    use ArrowDataType as D;
    match dt {
        D::Int8
        | D::Int16
        | D::Int32
        | D::Int64
        | D::UInt8
        | D::UInt16
        | D::UInt32
        | D::UInt64
        | D::Float32
        | D::Float64
        | D::Utf8
        | D::LargeUtf8
        | D::Utf8View
        | D::Boolean => Some((Norm::Keep, 0)),
        D::Date32 | D::Date64 => Some((Norm::Keep, 1)),
        D::Timestamp(_, _) => Some((Norm::Keep, 2)),
        D::Float16 => Some((Norm::Cast(D::Float32), 0)),
        D::Decimal128(_, _) | D::Decimal256(_, _) => Some((Norm::Cast(D::Float64), 0)),
        D::Null => Some((Norm::Cast(D::Utf8), 0)),
        D::Time32(u) | D::Time64(u) => Some((Norm::TimeDays(units_per_day(u)), 3)),
        D::Duration(u) => Some((Norm::DurationDays(units_per_day(u)), 4)),
        D::Dictionary(_, value) => {
            // Decode to the value type (string-like ones to plain Utf8).
            let target = match value.as_ref() {
                D::Utf8View | D::Utf8 => D::Utf8,
                other => other.clone(),
            };
            match plan_column(&target) {
                Some((Norm::Keep, kind)) => Some((Norm::Cast(target), kind)),
                _ => None,
            }
        }
        _ => None,
    }
}

fn apply_norm(array: &ArrayRef, norm: &Norm) -> PyResult<ArrayRef> {
    match norm {
        Norm::Keep => Ok(array.clone()),
        Norm::Cast(target) => arrow::compute::cast(array, target).map_err(to_pyerr),
        Norm::TimeDays(per_day) | Norm::DurationDays(per_day) => {
            let ints = arrow::compute::cast(array, &ArrowDataType::Int64).map_err(to_pyerr)?;
            let ints = ints
                .as_any()
                .downcast_ref::<Int64Array>()
                .expect("cast to Int64 yields an Int64Array");
            let days: Float64Array = ints.iter().map(|v| v.map(|x| x as f64 / per_day)).collect();
            Ok(Arc::new(days))
        }
    }
}

// Every downcast below is guarded by having just matched the exact
// ArrowDataType that guarantees it succeeds. Factored into a macro
// because doing it longhand across 20 variants is where a copy-paste
// type mismatch would hide.
macro_rules! arrow_col {
    ($array:expr, $variant:ident, $arr_ty:ty) => {{
        let arr = $array.as_any().downcast_ref::<$arr_ty>();
        let arr = arr.expect(concat!("arrow array is not a ", stringify!($arr_ty)));
        Ok(ArrowColumn::$variant(arr))
    }};
}

fn resolve_arrow_column(array: &dyn Array) -> PyResult<ArrowColumn<'_>> {
    // arrow-rs's invariant is that an array's concrete type always agrees
    // with array.data_type(). The expect() inside arrow_col! (rather than
    // unwrap()) means that if that invariant is ever violated -- an
    // arrow-rs bug, or a version mismatch between the arrow crate this was
    // compiled against and the one that produced the array -- the panic
    // names which type pairing broke instead of just saying "called unwrap
    // on a None value".
    match array.data_type() {
        ArrowDataType::Int8 => arrow_col!(array, Int8, Int8Array),
        ArrowDataType::Int16 => arrow_col!(array, Int16, Int16Array),
        ArrowDataType::Int32 => arrow_col!(array, Int32, Int32Array),
        ArrowDataType::Int64 => arrow_col!(array, Int64, Int64Array),
        ArrowDataType::UInt8 => arrow_col!(array, UInt8, UInt8Array),
        ArrowDataType::UInt16 => arrow_col!(array, UInt16, UInt16Array),
        ArrowDataType::UInt32 => arrow_col!(array, UInt32, UInt32Array),
        ArrowDataType::UInt64 => arrow_col!(array, UInt64, UInt64Array),
        ArrowDataType::Float32 => arrow_col!(array, Float32, Float32Array),
        ArrowDataType::Float64 => arrow_col!(array, Float64, Float64Array),
        ArrowDataType::Utf8 => arrow_col!(array, Utf8, StringArray),
        ArrowDataType::LargeUtf8 => arrow_col!(array, LargeUtf8, LargeStringArray),
        ArrowDataType::Utf8View => arrow_col!(array, Utf8View, StringViewArray),
        ArrowDataType::Boolean => arrow_col!(array, Bool, BooleanArray),
        ArrowDataType::Date32 => arrow_col!(array, Date32, Date32Array),
        ArrowDataType::Date64 => arrow_col!(array, Date64, Date64Array),
        // The timezone half of Timestamp(unit, tz) is deliberately ignored
        // here: Arrow stores tz-aware timestamps as UTC instants, so the
        // underlying i64 needs no adjustment. write_dataframe() warns once
        // per tz-aware column that Excel will show UTC wall-clock time.
        ArrowDataType::Timestamp(TimeUnit::Second, _) => {
            arrow_col!(array, TimestampSecond, TimestampSecondArray)
        }
        ArrowDataType::Timestamp(TimeUnit::Millisecond, _) => {
            arrow_col!(array, TimestampMillisecond, TimestampMillisecondArray)
        }
        ArrowDataType::Timestamp(TimeUnit::Microsecond, _) => {
            arrow_col!(array, TimestampMicrosecond, TimestampMicrosecondArray)
        }
        ArrowDataType::Timestamp(TimeUnit::Nanosecond, _) => {
            arrow_col!(array, TimestampNanosecond, TimestampNanosecondArray)
        }
        other => Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
            "write_dataframe(): column type {other:?} isn't supported yet \
             ({SUPPORTED_ARROW_TYPES})"
        ))),
    }
}

// Numeric widths all collapse to f64 because that is the only numeric
// type an XLSX cell can hold. int64/uint64 magnitudes above 2^53 lose
// precision in that conversion -- unavoidable, and equally true of the
// pre-existing Int64 path and of Excel itself.
macro_rules! num_cell {
    ($a:expr, $row:expr) => {
        if $a.is_null($row) {
            CellValue::Blank
        } else {
            CellValue::Num($a.value($row) as f64)
        }
    };
}

// Arrow temporal value -> Excel serial. $per_day is the number of the
// column's units in one day; dividing before adding the epoch offset
// keeps the magnitudes small enough to stay exact.
macro_rules! datetime_cell {
    ($a:expr, $row:expr, $per_day:expr) => {
        if $a.is_null($row) {
            CellValue::Blank
        } else {
            CellValue::DateTime($a.value($row) as f64 / $per_day + EXCEL_UNIX_EPOCH_DAYS)
        }
    };
}

// Adds column/row context to a failed Arrow cell write. Of the cell types
// write_dataframe() produces, only the temporal ones can fail for a reason
// the caller can act on -- a serial outside Excel's 1900-9999 range -- and
// upstream's message for that ("Serial datetime: '-25567' outside ...")
// doesn't say which column produced it. Everything else keeps the standard
// mapping, so IoError still surfaces as OSError rather than ValueError.
fn arrow_write_err(
    cv: &CellValue<'_>,
    column_name: &str,
    row: usize,
    e: rust_xlsxwriter::XlsxError,
) -> PyErr {
    match cv {
        CellValue::Date(_) | CellValue::DateTime(_) => {
            PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "write_dataframe(): column '{column_name}', row {row}: {e}"
            ))
        }
        _ => xlsx_err_to_pyerr(e),
    }
}

fn arrow_cell_value<'a>(col: &ArrowColumn<'a>, row: usize) -> CellValue<'a> {
    match col {
        ArrowColumn::Int8(a) => num_cell!(a, row),
        ArrowColumn::Int16(a) => num_cell!(a, row),
        ArrowColumn::Int32(a) => num_cell!(a, row),
        ArrowColumn::Int64(a) => num_cell!(a, row),
        ArrowColumn::UInt8(a) => num_cell!(a, row),
        ArrowColumn::UInt16(a) => num_cell!(a, row),
        ArrowColumn::UInt32(a) => num_cell!(a, row),
        ArrowColumn::UInt64(a) => num_cell!(a, row),
        // f32 -> f64 widens exactly, but the decimal shown in Excel is
        // the f64 rendering of the f32 value (0.1f32 becomes
        // 0.10000000149011612), which is the same behaviour pandas and
        // pyarrow give when casting.
        ArrowColumn::Float32(a) => num_cell!(a, row),
        // Deliberately not routed through num_cell!: its `as f64` would be
        // a no-op here and clippy::unnecessary_cast fires on local macro
        // expansions, which CI promotes to an error.
        ArrowColumn::Float64(a) => {
            if a.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Num(a.value(row))
            }
        }
        ArrowColumn::Utf8(a) => {
            let arr: &'a StringArray = a;
            if arr.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Str(Cow::Borrowed(arr.value(row)))
            }
        }
        ArrowColumn::LargeUtf8(a) => {
            let arr: &'a LargeStringArray = a;
            if arr.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Str(Cow::Borrowed(arr.value(row)))
            }
        }
        ArrowColumn::Utf8View(a) => {
            let arr: &'a StringViewArray = a;
            if arr.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Str(Cow::Borrowed(arr.value(row)))
            }
        }
        ArrowColumn::Bool(a) => {
            if a.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Bool(a.value(row))
            }
        }
        // Date32 is already in days, so it needs no division -- just the
        // epoch shift.
        ArrowColumn::Date32(a) => {
            if a.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Date(a.value(row) as f64 + EXCEL_UNIX_EPOCH_DAYS)
            }
        }
        ArrowColumn::Date64(a) => {
            if a.is_null(row) {
                CellValue::Blank
            } else {
                CellValue::Date(a.value(row) as f64 / 86_400_000.0 + EXCEL_UNIX_EPOCH_DAYS)
            }
        }
        ArrowColumn::TimestampSecond(a) => datetime_cell!(a, row, 86_400.0),
        ArrowColumn::TimestampMillisecond(a) => datetime_cell!(a, row, 86_400_000.0),
        ArrowColumn::TimestampMicrosecond(a) => datetime_cell!(a, row, 86_400_000_000.0),
        // A nanosecond count for a modern date (~1.7e18) exceeds f64's
        // 2^53 exact-integer range, so this loses sub-microsecond
        // precision. Excel serials cannot represent it either (one f64
        // ulp at ~45000 days is roughly 0.9us), so nothing is lost that
        // could have been stored.
        ArrowColumn::TimestampNanosecond(a) => datetime_cell!(a, row, 86_400_000_000_000.0),
    }
}

// RustFormat has no num_format getter, so compare against a copy with each
// kind of number format cleared.
fn has_num_format(f: &RustFormat) -> bool {
    f.clone().set_num_format("") != *f || f.clone().set_num_format_index(0) != *f
}

#[pyclass]
struct Format {
    inner: RustFormat,
}

impl Format {
    fn new() -> Self {
        Format {
            inner: RustFormat::new(),
        }
    }

    // Swaps the current format out for a fresh placeholder and applies
    // `op` to the *owned* original value, avoiding a clone on every
    // single setter call (RustFormat's builder methods consume `self`
    // by value, which is why this indirection exists at all).
    fn update(&mut self, op: impl FnOnce(RustFormat) -> RustFormat) {
        let current = std::mem::replace(&mut self.inner, RustFormat::new());
        self.inner = op(current);
    }
}

#[pymethods]
impl Format {
    #[new]
    fn py_new() -> Self {
        Format::new()
    }

    // All setters below return `PyRefMut<Self>` (the same object) so
    // Python code can chain calls, e.g.
    // `wb.add_format().set_bold().set_font_size(12)`. Every example
    // in this repo relies on this chaining, so the setters must
    // return self rather than None.
    fn set_bold(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_bold());
        slf
    }

    fn set_italic(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_italic());
        slf
    }

    fn set_underline(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_underline(rust_xlsxwriter::FormatUnderline::Single));
        slf
    }

    fn set_font_name<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.update(|f| f.set_font_name(name));
        slf
    }

    fn set_font_size(mut slf: PyRefMut<'_, Self>, size: f64) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_font_size(size));
        slf
    }

    fn set_font_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_font_color(c));
        Ok(slf)
    }

    fn set_background_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_background_color(c));
        Ok(slf)
    }

    fn set_border<'a>(mut slf: PyRefMut<'a, Self>, border: &str) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border(style));
        Ok(slf)
    }

    fn set_border_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| {
            f.set_border_color(c)
                .set_border_top_color(c)
                .set_border_bottom_color(c)
                .set_border_left_color(c)
                .set_border_right_color(c)
        });
        Ok(slf)
    }

    // Per-side border colours. set_border_color above sets all four at
    // once; these target one side each. The per-side border *styles* are
    // exposed both under the historical names (set_top_border etc, which
    // reverse this set_border_*_color naming) and under set_border_top()
    // etc, which match this file's naming -- see the set_top_border/
    // set_border_top block below.
    fn set_border_top_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_border_top_color(c));
        Ok(slf)
    }

    fn set_border_bottom_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_border_bottom_color(c));
        Ok(slf)
    }

    fn set_border_left_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_border_left_color(c));
        Ok(slf)
    }

    fn set_border_right_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_border_right_color(c));
        Ok(slf)
    }

    // Diagonal borders. The style and colour work like any other side; the
    // type chooses which diagonal(s) the border is drawn on.
    fn set_border_diagonal<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_diagonal(style));
        Ok(slf)
    }

    fn set_border_diagonal_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_border_diagonal_color(c));
        Ok(slf)
    }

    // One of none, up, down, up_down.
    fn set_border_diagonal_type<'a>(
        mut slf: PyRefMut<'a, Self>,
        border_type: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let parsed = parse_diagonal_border(border_type)?;
        slf.update(|f| f.set_border_diagonal_type(parsed));
        Ok(slf)
    }

    // Cell protection. These only take effect once the worksheet itself is
    // protected: everything is locked by default, so set_unlocked is what
    // makes a cell editable on a protected sheet.
    fn set_locked(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_locked());
        slf
    }

    fn set_unlocked(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_unlocked());
        slf
    }

    // Hides the cell's formula in the formula bar on a protected sheet.
    fn set_hidden(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_hidden());
        slf
    }

    fn set_font_strikethrough(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_font_strikethrough());
        slf
    }

    /// Sets the "quote prefix" (leading apostrophe) property, which tells
    /// Excel to treat a value as text even if it looks numeric -- e.g. a
    /// cell showing "123" as left-aligned text instead of a right-aligned
    /// number. Infallible in rust_xlsxwriter.
    fn set_quote_prefix(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_quote_prefix());
        slf
    }

    /// Sets the hyperlink text style (blue, underlined). Normally applied
    /// automatically by write_url()/insert_hyperlink() when no format is
    /// given; this exposes it for a caller building a custom Format that
    /// should look like a hyperlink without going through those methods.
    fn set_hyperlink(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_hyperlink());
        slf
    }

    /// Sets the checkbox display property for a cell containing a
    /// boolean value. Most callers want
    /// Worksheet.insert_checkbox() instead, which is simpler for the
    /// common case; this is here for building the format directly.
    fn set_checkbox(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_checkbox());
        slf
    }

    /// Sets the font family (1=Roman, 2=Swiss, 3=Modern, 4=Script,
    /// 5=Decorative; 0=not applicable). Rarely needed -- font_name
    /// already selects the actual typeface; this only affects the
    /// fallback family Excel substitutes if that exact font isn't
    /// installed on the machine opening the file.
    fn set_font_family(mut slf: PyRefMut<'_, Self>, font_family: u8) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_font_family(font_family));
        slf
    }

    /// Sets the font character set (rarely needed outside legacy/CJK
    /// interop scenarios -- most callers never touch this).
    fn set_font_charset(mut slf: PyRefMut<'_, Self>, font_charset: u8) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_font_charset(font_charset));
        slf
    }

    /// Sets superscript/subscript rendering: "none" (default),
    /// "superscript", or "subscript". Useful for chemical formulas,
    /// footnote markers, etc. (set_font_scheme() covers the theme font
    /// role: body / headings / none.)
    fn set_font_script<'a>(
        mut slf: PyRefMut<'a, Self>,
        script: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let parsed = parse_font_script(script)?;
        slf.update(|f| f.set_font_script(parsed));
        Ok(slf)
    }

    /// Sets text reading direction: 0 = context-dependent (default),
    /// 1 = left-to-right, 2 = right-to-left. rust_xlsxwriter itself
    /// silently no-ops and prints a warning to stderr on an out-of-range
    /// value rather than erroring -- a stderr eprintln is invisible to a
    /// Python caller and the silent no-op would look like the call
    /// succeeded, so this binding validates first and raises a clean
    /// ValueError instead of forwarding an input upstream would swallow.
    fn set_reading_direction<'a>(
        mut slf: PyRefMut<'a, Self>,
        reading_direction: u8,
    ) -> PyResult<PyRefMut<'a, Self>> {
        if reading_direction > 2 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "set_reading_direction(): expected 0 (context), 1 (left-to-right), \
                 or 2 (right-to-left), got {reading_direction}"
            )));
        }
        slf.update(|f| f.set_reading_direction(reading_direction));
        Ok(slf)
    }

    // unset_*() inverses. All infallible consuming builders in
    // rust_xlsxwriter, same shape as the set_*() methods above. Covers
    // every unset_*() upstream exposes on Format, not just the ones
    // MISSING.md named, for symmetry with the set_*() methods this
    // binding already has (checkbox, hyperlink, strikethrough included
    // since their set_*() counterparts are already exposed above).
    fn unset_bold(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_bold());
        slf
    }

    fn unset_italic(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_italic());
        slf
    }

    fn unset_font_strikethrough(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_font_strikethrough());
        slf
    }

    fn unset_text_wrap(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_text_wrap());
        slf
    }

    fn unset_shrink(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_shrink());
        slf
    }

    fn unset_hidden(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_hidden());
        slf
    }

    fn unset_quote_prefix(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_quote_prefix());
        slf
    }

    fn unset_checkbox(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_checkbox());
        slf
    }

    // Note: rust_xlsxwriter's own unset_hyperlink_style() sets
    // is_hyperlink = true, not false -- reads like an upstream bug in
    // its own source (worth reporting, not worth silently "fixing" by
    // diverging from what upstream actually does; a caller who diffs
    // behaviour against the Rust crate directly should see the same
    // thing this binding does).
    fn unset_hyperlink_style(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.unset_hyperlink_style());
        slf
    }

    // The pattern foreground colour, which pairs with set_pattern and
    // set_background_color.
    fn set_foreground_color<'a>(
        mut slf: PyRefMut<'a, Self>,
        color: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let c = parse_color(color)?;
        slf.update(|f| f.set_foreground_color(c));
        Ok(slf)
    }

    /// Deprecated: prefer set_border_top(), which matches the naming used
    /// by set_border_color()/set_border_diagonal() and is consistent with
    /// the colour setters (set_border_top_color(), etc). Kept as an alias,
    /// not removed, so existing code keeps working.
    fn set_top_border<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_top(style));
        Ok(slf)
    }

    /// Canonical name for set_top_border() -- see that method's doc comment.
    fn set_border_top<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_top(style));
        Ok(slf)
    }

    /// Deprecated: prefer set_border_bottom(). See set_top_border()'s doc
    /// comment for why.
    fn set_bottom_border<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_bottom(style));
        Ok(slf)
    }

    /// Canonical name for set_bottom_border() -- see set_top_border()'s doc
    /// comment.
    fn set_border_bottom<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_bottom(style));
        Ok(slf)
    }

    /// Deprecated: prefer set_border_left(). See set_top_border()'s doc
    /// comment for why.
    fn set_left_border<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_left(style));
        Ok(slf)
    }

    /// Canonical name for set_left_border() -- see set_top_border()'s doc
    /// comment.
    fn set_border_left<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_left(style));
        Ok(slf)
    }

    /// Deprecated: prefer set_border_right(). See set_top_border()'s doc
    /// comment for why.
    fn set_right_border<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_right(style));
        Ok(slf)
    }

    /// Canonical name for set_right_border() -- see set_top_border()'s doc
    /// comment.
    fn set_border_right<'a>(
        mut slf: PyRefMut<'a, Self>,
        border: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let style = parse_border(border)?;
        slf.update(|f| f.set_border_right(style));
        Ok(slf)
    }

    fn set_num_format<'a>(mut slf: PyRefMut<'a, Self>, format: &str) -> PyRefMut<'a, Self> {
        slf.update(|f| f.set_num_format(format));
        slf
    }

    /// One of Excel's built-in number format indexes (0-49), e.g. 14 for
    /// the locale's short date.
    fn set_num_format_index<'a>(
        mut slf: PyRefMut<'a, Self>,
        index: u8,
    ) -> PyResult<PyRefMut<'a, Self>> {
        if index > 49 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "number format index {index} outside range: 0 <= index <= 49"
            )));
        }
        slf.update(|f| f.set_num_format_index(index));
        Ok(slf)
    }

    /// "body" (default), "headings" or "none" -- which theme font family
    /// the font belongs to.
    fn set_font_scheme<'a>(
        mut slf: PyRefMut<'a, Self>,
        scheme: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        use rust_xlsxwriter::FontScheme as S;
        let parsed = match scheme.to_ascii_lowercase().as_str() {
            "body" => S::Body,
            "headings" => S::Headings,
            "none" => S::None,
            other => return Err(cf_type_err("font scheme", other, "body, headings, none")),
        };
        slf.update(|f| f.set_font_scheme(parsed));
        Ok(slf)
    }

    fn set_align<'a>(mut slf: PyRefMut<'a, Self>, align: &str) -> PyRefMut<'a, Self> {
        let alignment = match align.to_lowercase().as_str() {
            "left" => FormatAlign::Left,
            "center" => FormatAlign::Center,
            "right" => FormatAlign::Right,
            "fill" => FormatAlign::Fill,
            "justify" => FormatAlign::Justify,
            "center_across" => FormatAlign::CenterAcross,
            "distributed" => FormatAlign::Distributed,
            _ => FormatAlign::Left,
        };
        slf.update(|f| f.set_align(alignment));
        slf
    }

    fn set_vertical_align<'a>(mut slf: PyRefMut<'a, Self>, align: &str) -> PyRefMut<'a, Self> {
        let alignment = match align.to_lowercase().as_str() {
            "top" => FormatAlign::Top,
            "vcenter" | "center" => FormatAlign::VerticalCenter,
            "bottom" => FormatAlign::Bottom,
            "vdistributed" | "distributed" => FormatAlign::VerticalDistributed,
            "vjustify" | "justify" => FormatAlign::VerticalJustify,
            _ => FormatAlign::VerticalCenter,
        };
        slf.update(|f| f.set_align(alignment));
        slf
    }

    fn set_text_wrap(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_text_wrap());
        slf
    }

    fn set_shrink(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_shrink());
        slf
    }

    fn set_rotation(mut slf: PyRefMut<'_, Self>, rotation: i16) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_rotation(rotation));
        slf
    }

    fn set_indent(mut slf: PyRefMut<'_, Self>, indent: u8) -> PyRefMut<'_, Self> {
        slf.update(|f| f.set_indent(indent));
        slf
    }

    fn set_pattern<'a>(mut slf: PyRefMut<'a, Self>, pattern: &str) -> PyRefMut<'a, Self> {
        let pat = match pattern.to_lowercase().as_str() {
            "none" => FormatPattern::None,
            "solid" => FormatPattern::Solid,
            "medium_gray" => FormatPattern::MediumGray,
            "dark_gray" => FormatPattern::DarkGray,
            "light_gray" => FormatPattern::LightGray,
            "dark_horizontal" => FormatPattern::DarkHorizontal,
            "dark_vertical" => FormatPattern::DarkVertical,
            "dark_down" => FormatPattern::DarkDown,
            "dark_up" => FormatPattern::DarkUp,
            "dark_grid" => FormatPattern::DarkGrid,
            "dark_trellis" => FormatPattern::DarkTrellis,
            "light_horizontal" => FormatPattern::LightHorizontal,
            "light_vertical" => FormatPattern::LightVertical,
            "light_down" => FormatPattern::LightDown,
            "light_up" => FormatPattern::LightUp,
            "light_grid" => FormatPattern::LightGrid,
            "light_trellis" => FormatPattern::LightTrellis,
            "gray_125" => FormatPattern::Gray125,
            "gray_0625" => FormatPattern::Gray0625,
            _ => FormatPattern::None,
        };
        slf.update(|f| f.set_pattern(pat));
        slf
    }
}

// ============================================
// TABLE / TABLECOLUMN CLASSES
// ============================================
// Excel worksheet tables (Insert > Table), via rust_xlsxwriter's Table
// and TableColumn builders. Usage mirrors the crate's own: write the
// data with the normal write_*() methods first, build a Table (with
// TableColumn entries for header/total-row/formula/format options),
// then call Worksheet.add_table() over the range that data occupies.

fn parse_table_style(s: &str) -> PyResult<TableStyle> {
    match s.to_lowercase().as_str() {
        "none" => Ok(TableStyle::None),
        "light1" => Ok(TableStyle::Light1),
        "light2" => Ok(TableStyle::Light2),
        "light3" => Ok(TableStyle::Light3),
        "light4" => Ok(TableStyle::Light4),
        "light5" => Ok(TableStyle::Light5),
        "light6" => Ok(TableStyle::Light6),
        "light7" => Ok(TableStyle::Light7),
        "light8" => Ok(TableStyle::Light8),
        "light9" => Ok(TableStyle::Light9),
        "light10" => Ok(TableStyle::Light10),
        "light11" => Ok(TableStyle::Light11),
        "light12" => Ok(TableStyle::Light12),
        "light13" => Ok(TableStyle::Light13),
        "light14" => Ok(TableStyle::Light14),
        "light15" => Ok(TableStyle::Light15),
        "light16" => Ok(TableStyle::Light16),
        "light17" => Ok(TableStyle::Light17),
        "light18" => Ok(TableStyle::Light18),
        "light19" => Ok(TableStyle::Light19),
        "light20" => Ok(TableStyle::Light20),
        "light21" => Ok(TableStyle::Light21),
        "medium1" => Ok(TableStyle::Medium1),
        "medium2" => Ok(TableStyle::Medium2),
        "medium3" => Ok(TableStyle::Medium3),
        "medium4" => Ok(TableStyle::Medium4),
        "medium5" => Ok(TableStyle::Medium5),
        "medium6" => Ok(TableStyle::Medium6),
        "medium7" => Ok(TableStyle::Medium7),
        "medium8" => Ok(TableStyle::Medium8),
        "medium9" => Ok(TableStyle::Medium9),
        "medium10" => Ok(TableStyle::Medium10),
        "medium11" => Ok(TableStyle::Medium11),
        "medium12" => Ok(TableStyle::Medium12),
        "medium13" => Ok(TableStyle::Medium13),
        "medium14" => Ok(TableStyle::Medium14),
        "medium15" => Ok(TableStyle::Medium15),
        "medium16" => Ok(TableStyle::Medium16),
        "medium17" => Ok(TableStyle::Medium17),
        "medium18" => Ok(TableStyle::Medium18),
        "medium19" => Ok(TableStyle::Medium19),
        "medium20" => Ok(TableStyle::Medium20),
        "medium21" => Ok(TableStyle::Medium21),
        "medium22" => Ok(TableStyle::Medium22),
        "medium23" => Ok(TableStyle::Medium23),
        "medium24" => Ok(TableStyle::Medium24),
        "medium25" => Ok(TableStyle::Medium25),
        "medium26" => Ok(TableStyle::Medium26),
        "medium27" => Ok(TableStyle::Medium27),
        "medium28" => Ok(TableStyle::Medium28),
        "dark1" => Ok(TableStyle::Dark1),
        "dark2" => Ok(TableStyle::Dark2),
        "dark3" => Ok(TableStyle::Dark3),
        "dark4" => Ok(TableStyle::Dark4),
        "dark5" => Ok(TableStyle::Dark5),
        "dark6" => Ok(TableStyle::Dark6),
        "dark7" => Ok(TableStyle::Dark7),
        "dark8" => Ok(TableStyle::Dark8),
        "dark9" => Ok(TableStyle::Dark9),
        "dark10" => Ok(TableStyle::Dark10),
        "dark11" => Ok(TableStyle::Dark11),
        other => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "Unknown table style '{other}'. Expected 'none', 'light1'..'light21', \
             'medium1'..'medium28', or 'dark1'..'dark11'."
        ))),
    }
}

// Unlike table style (a fixed set with no escape hatch), any total-row
// function string that isn't one of the built-in names is passed
// through as a custom formula -- matches TableFunction::Custom(Formula)
// in the underlying crate, which exists for exactly this case.
fn parse_table_function(s: &str) -> TableFunction {
    match s.to_lowercase().replace('_', "").as_str() {
        "none" => TableFunction::None,
        "average" => TableFunction::Average,
        "count" => TableFunction::Count,
        "countnumbers" => TableFunction::CountNumbers,
        "max" => TableFunction::Max,
        "min" => TableFunction::Min,
        "sum" => TableFunction::Sum,
        "stddev" => TableFunction::StdDev,
        "var" => TableFunction::Var,
        _ => TableFunction::Custom(s.into()),
    }
}

#[pyclass]
struct TableColumn {
    inner: RustTableColumn,
}

impl TableColumn {
    fn new() -> Self {
        TableColumn {
            inner: RustTableColumn::new(),
        }
    }

    fn update(&mut self, op: impl FnOnce(RustTableColumn) -> RustTableColumn) {
        let current = std::mem::replace(&mut self.inner, RustTableColumn::new());
        self.inner = op(current);
    }
}

#[pymethods]
impl TableColumn {
    #[new]
    fn py_new() -> Self {
        TableColumn::new()
    }

    // All setters return self (chainable), same convention as Format.
    fn set_header<'a>(mut slf: PyRefMut<'a, Self>, caption: &str) -> PyRefMut<'a, Self> {
        slf.update(|c| c.set_header(caption));
        slf
    }

    fn set_total_function<'a>(mut slf: PyRefMut<'a, Self>, function: &str) -> PyRefMut<'a, Self> {
        let f = parse_table_function(function);
        slf.update(|c| c.set_total_function(f));
        slf
    }

    fn set_total_label<'a>(mut slf: PyRefMut<'a, Self>, label: &str) -> PyRefMut<'a, Self> {
        slf.update(|c| c.set_total_label(label));
        slf
    }

    fn set_formula<'a>(mut slf: PyRefMut<'a, Self>, formula: &str) -> PyRefMut<'a, Self> {
        slf.update(|c| c.set_formula(formula));
        slf
    }

    fn set_format<'a>(mut slf: PyRefMut<'a, Self>, format: &Format) -> PyRefMut<'a, Self> {
        let fmt = format.inner.clone();
        slf.update(|c| c.set_format(fmt));
        slf
    }

    fn set_header_format<'a>(mut slf: PyRefMut<'a, Self>, format: &Format) -> PyRefMut<'a, Self> {
        let fmt = format.inner.clone();
        slf.update(|c| c.set_header_format(fmt));
        slf
    }
}

#[pyclass]
struct Table {
    inner: RustTable,
}

impl Table {
    fn new() -> Self {
        Table {
            inner: RustTable::new(),
        }
    }

    fn update(&mut self, op: impl FnOnce(RustTable) -> RustTable) {
        let current = std::mem::replace(&mut self.inner, RustTable::new());
        self.inner = op(current);
    }
}

#[pymethods]
impl Table {
    #[new]
    fn py_new() -> Self {
        Table::new()
    }

    fn set_header_row<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_header_row(enable));
        slf
    }

    fn set_total_row<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_total_row(enable));
        slf
    }

    fn set_banded_rows<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_banded_rows(enable));
        slf
    }

    fn set_banded_columns<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_banded_columns(enable));
        slf
    }

    fn set_first_column<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_first_column(enable));
        slf
    }

    fn set_last_column<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_last_column(enable));
        slf
    }

    fn set_autofilter<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_autofilter(enable));
        slf
    }

    fn set_columns<'a>(
        mut slf: PyRefMut<'a, Self>,
        columns: Vec<PyRef<'_, TableColumn>>,
    ) -> PyRefMut<'a, Self> {
        let cols: Vec<RustTableColumn> = columns.iter().map(|c| c.inner.clone()).collect();
        slf.update(|t| t.set_columns(&cols));
        slf
    }

    fn set_name<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_name(name));
        slf
    }

    fn set_style<'a>(mut slf: PyRefMut<'a, Self>, style: &str) -> PyResult<PyRefMut<'a, Self>> {
        let s = parse_table_style(style)?;
        slf.update(|t| t.set_style(s));
        Ok(slf)
    }

    fn set_alt_text<'a>(mut slf: PyRefMut<'a, Self>, alt_text: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_alt_text(alt_text));
        slf
    }

    fn set_alt_text_title<'a>(mut slf: PyRefMut<'a, Self>, title: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_alt_text_title(title));
        slf
    }

    fn has_header_row(&self) -> bool {
        self.inner.has_header_row()
    }

    fn has_total_row(&self) -> bool {
        self.inner.has_total_row()
    }
}

// ============================================
// WORKSHEET CLASS
// ============================================
// Worksheet does NOT own a RustWorksheet. Owning a clone was the
// critical bug in the previous version: rust_xlsxwriter's
// `Workbook::add_worksheet()` hands back a `&mut Worksheet` that lives
// *inside* the workbook's own storage. Cloning it detaches the copy
// Python holds from the one the workbook will actually serialize, so
// every write made through Python silently vanished on save.
//
// Instead, each Worksheet just remembers its own index and borrows the
// worksheet fresh from the workbook (via `worksheet_from_index`, which
// rust_xlsxwriter provides for exactly this "held across calls" use
// case) every time a method is called.
#[pyclass]
struct Worksheet {
    workbook: Py<Workbook>,
    index: usize,
    // Both only meaningful when constant_memory is true. rust_xlsxwriter's
    // own constant-memory mode requires rows to be written in
    // non-decreasing order, but -- confirmed directly from its source
    // (check_dimensions/store_string in worksheet.rs) -- does NOT raise an
    // error when that's violated. It silently proceeds, which produces a
    // corrupt or incomplete .xlsx with no signal to the caller. This
    // binding layer enforces the restriction itself instead of leaving
    // callers exposed to that.
    constant_memory: bool,
    min_allowed_row: Cell<u32>,
    // Bits NF_NAN / NF_INF / NF_NEG_INF: set once the user has chosen their
    // own text with set_nan_value() etc., which then wins over the default
    // (blank for NaN, #NUM! for infinity).
    nonfinite: Cell<u8>,
}

impl Worksheet {
    fn write_rows_impl(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        rows: &Bound<'_, PyList>,
        format: Option<&Format>,
        header_format: Option<&Format>,
        write_header: bool,
    ) -> PyResult<()> {
        if rows.is_empty() {
            return Ok(());
        }

        // rows.len() is the total number of rows being written -- when
        // write_header=True, the first element IS the header row (not an
        // extra one). Adding header_rows here would double-count and push
        // min_allowed_row one row past the actual last write, incorrectly
        // rejecting valid subsequent writes in constant_memory mode.
        let last_row = start_row + rows.len() as u32 - 1;
        self.check_row_order_range(start_row, last_row)?;

        let data_fmt = format.map(|f| &f.inner);
        let head_fmt = header_format.map(|f| &f.inner);

        // Single pass: borrow the worksheet once, then for each row read
        // its values via list iteration and write them immediately.
        // Iterating with .iter() rather than indexing every row/cell
        // with get_item() avoids the per-access bounds check and
        // PyResult wrapping get_item() carries -- .iter() advances a
        // plain pointer, matching write_records()'s access pattern and
        // benchmarking faster at 100k+ rows.
        let wb_ref = self.workbook.borrow(py);
        let mut wb = wb_ref
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        let sheet = wb
            .worksheet_from_index(self.index)
            .map_err(xlsx_err_to_pyerr)?;

        for (row_num, (r, row_obj)) in (start_row..).zip(rows.iter().enumerate()) {
            let row_list = row_obj.downcast::<PyList>().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "write_rows(): each row must be a list",
                )
            })?;
            let is_header = write_header && r == 0;
            let fmt = if is_header { head_fmt } else { data_fmt };
            for (c, val) in row_list.iter().enumerate() {
                let cv = classify(&val)?;
                write_value(
                    sheet,
                    row_num,
                    start_col + c as u16,
                    &cv,
                    fmt,
                    self.nonfinite.get(),
                )
                .map_err(xlsx_err_to_pyerr)?;
            }
        }

        Ok(())
    }

    fn write_records_impl(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        records: &Bound<'_, PyList>,
        headers: Option<Vec<String>>,
        format: Option<&Format>,
        header_format: Option<&Format>,
        write_header: bool,
    ) -> PyResult<()> {
        if records.is_empty() {
            return Ok(());
        }

        // write_records() always writes rows sequentially starting at
        // start_row (optionally +1 for the header row) through
        // start_row + records.len() (+1) - 1, so the whole range can be
        // validated in one check up front instead of once per row --
        // consistent with write_records() being the bulk/low-per-call-
        // overhead path.
        let header_rows = if write_header { 1 } else { 0 };
        let last_row = start_row + header_rows + records.len() as u32 - 1;
        self.check_row_order_range(start_row, last_row)?;

        let headers: Vec<String> = match headers {
            Some(h) => h,
            None => {
                let first = records.get_item(0)?;
                let first_dict = first.downcast::<PyDict>().map_err(|_| {
                    PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                        "write_records() expects a list of dicts, or an explicit `headers` list",
                    )
                })?;
                first_dict
                    .keys()
                    .iter()
                    .map(|k| k.extract::<String>())
                    .collect::<PyResult<Vec<String>>>()?
            }
        };

        // Single pass: borrow the worksheet once, then read each dict
        // value and write it immediately. This avoids materializing a
        // full Vec<Vec<CellValue>> copy of the dataset before writing
        // (100k+ extra heap allocations for a 100k-row sheet) -- read
        // and write are interleaved instead.
        let data_fmt = format.map(|f| &f.inner);
        let head_fmt = header_format.map(|f| &f.inner);

        let wb_ref = self.workbook.borrow(py);
        let mut wb = wb_ref
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        let sheet = wb
            .worksheet_from_index(self.index)
            .map_err(xlsx_err_to_pyerr)?;

        // dict.get_item(key) converts `key` to a Python object on
        // every call (K: ToPyObject) -- passing a &str/&String there
        // allocates a brand new PyUnicode object per lookup, which
        // adds up to 500,000 allocations for a 100k-row x 5-col sheet.
        // Building each header's Python string object once up front
        // and reusing it removes that per-cell allocation.
        let header_objs: Vec<Bound<'_, PyString>> =
            headers.iter().map(|h| PyString::new_bound(py, h)).collect();

        let mut row_cursor = start_row;
        if write_header {
            for (i, h) in headers.iter().enumerate() {
                write_value(
                    sheet,
                    row_cursor,
                    start_col + i as u16,
                    &CellValue::Str(Cow::Borrowed(h.as_str())),
                    head_fmt,
                    self.nonfinite.get(),
                )
                .map_err(xlsx_err_to_pyerr)?;
            }
            row_cursor += 1;
        }

        for record in records.iter() {
            let dict = record.downcast::<PyDict>().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "write_records() expects every record to be a dict",
                )
            })?;

            // NOTE: a "read via dict.values() when this record's key
            // order matches headers" fast path was tried here and
            // reverted. A length-only check silently misaligned columns
            // when a same-length record had its keys in a different
            // order (verified this really happens); fixing that
            // required comparing actual key order too (via dict.iter(),
            // since dict.keys()/dict.values() each materialize a new
            // PyList per call and cost more than they saved). Once
            // correct, it measured as a wash against the get_item path
            // below (0.98-0.99x, i.e. not faster) -- the safety check
            // costs about what the hash lookups it would have replaced
            // cost. Not worth the added code complexity for no
            // measured benefit.
            for (i, key_obj) in header_objs.iter().enumerate() {
                let value = dict.get_item(key_obj)?;
                let cv = match value {
                    Some(v) => classify(&v)?,
                    None => CellValue::Blank,
                };
                write_value(
                    sheet,
                    row_cursor,
                    start_col + i as u16,
                    &cv,
                    data_fmt,
                    self.nonfinite.get(),
                )
                .map_err(xlsx_err_to_pyerr)?;
            }
            row_cursor += 1;
        }

        Ok(())
    }

    fn write_dataframe_impl(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        data: &Bound<'_, PyAny>,
        header_format: Option<&Format>,
        write_header: bool,
        column_formats: Option<&Bound<'_, PyDict>>,
        index: Option<bool>,
    ) -> PyResult<()> {
        // pandas keeps an index that Arrow turns into a surprise column
        // ("__index_level_0__", or a named index). Apply the explicit
        // policy first: index=None keeps named indexes only, True keeps
        // all, False drops all. Other libraries have no index.
        let prepared = prepare_index(py, data, index)?;
        let data = &prepared;
        let reader = arrow_stream_reader(data)?;
        // schema() is available from RecordBatchReader before any batch is
        // consumed, so the whole schema can still be validated up front
        // without materialising the data.
        let schema = reader.schema();
        let field_names: Vec<String> = schema.fields().iter().map(|f| f.name().clone()).collect();

        // column_formats validation and extraction happens up front, same
        // as the dtype checks below, so an unknown column name is
        // reported before any row is written rather than partway through.
        // The PyRef is only borrowed long enough to clone the underlying
        // RustFormat out of it -- everything downstream works on owned
        // RustFormat values, so there is no PyO3 lifetime to thread
        // through the batch loop.
        let mut requested_fmt_by_pos: Vec<Option<RustFormat>> =
            (0..field_names.len()).map(|_| None).collect();
        if let Some(cf) = column_formats {
            let mut unknown: Vec<String> = Vec::new();
            for (key, value) in cf.iter() {
                let name: String = key.extract()?;
                match field_names.iter().position(|n| n == &name) {
                    Some(idx) => {
                        let fmt_ref = value.extract::<PyRef<'_, Format>>()?;
                        requested_fmt_by_pos[idx] = Some(fmt_ref.inner.clone());
                    }
                    None => unknown.push(name),
                }
            }
            if !unknown.is_empty() {
                unknown.sort();
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "write_dataframe(): column_formats has key(s) not present in \
                     the dataframe: {}. Available columns: {}",
                    unknown.join(", "),
                    field_names.join(", ")
                )));
            }
        }

        // 0 = no special number format, 1 = date, 2 = datetime. Recorded
        // alongside the existing type-check loop below rather than in a
        // second pass over schema.fields().
        let mut col_kind: Vec<u8> = Vec::with_capacity(field_names.len());

        // Check every column's type up front so we fail with one clear
        // error instead of partway through a partially-written sheet.
        let mut norms: Vec<Norm> = Vec::with_capacity(field_names.len());
        for field in schema.fields() {
            let Some((norm, kind)) = plan_column(field.data_type()) else {
                return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                    "write_dataframe(): column '{}' has type {:?}, \
                     which isn't supported ({SUPPORTED_ARROW_TYPES})",
                    field.name(),
                    field.data_type()
                )));
            };
            // The timezone half of Timestamp(unit, tz): Excel has no concept
            // of one, and silently shifting someone's timestamps by their
            // UTC offset is the kind of error that only shows up much
            // later. Warned once per column, at schema-validation time, so
            // it costs nothing on the per-cell hot path.
            if let ArrowDataType::Timestamp(_, Some(tz)) = field.data_type() {
                let warn_cls = py.get_type_bound::<pyo3::exceptions::PyUserWarning>();
                PyErr::warn_bound(
                    py,
                    warn_cls.as_any(),
                    &format!(
                        "write_dataframe(): column '{}' is timezone-aware \
                         ({tz}); Excel has no timezone concept, so values \
                         are written as UTC wall-clock time. Convert with \
                         .dt.tz_convert(None) first to choose the offset \
                         yourself.",
                        field.name()
                    ),
                    1,
                )?;
            }
            col_kind.push(kind);
            norms.push(norm);
        }

        let head_fmt = header_format.map(|f| &f.inner);

        // The number of rows is not knowable without consuming the stream,
        // so only the starting row can be validated up front; the mark is
        // advanced to the true last row once the stream is exhausted.
        self.check_row_order(start_row)?;

        // Temporal columns need a number format or Excel renders the raw
        // serial. Built once for the whole call rather than per cell:
        // rust_xlsxwriter dedupes identical formats in its xf table, so a
        // per-cell Format would be correct but would allocate 100k times.
        //
        // column_formats merging happens here too, once per column
        // rather than per batch or per cell: a column's dtype and its
        // requested format are both fixed for the whole call, so the
        // merged result is the same every time it would otherwise be
        // recomputed. Merging means applying the dtype's number format
        // on top of the user's format via the builder (set_num_format
        // consumes and returns Self), not replacing one with the other
        // -- a border and a date numFmtId are independent style axes in
        // OOXML, so both survive in the same cellXf. This is the actual
        // fix for the bug column_formats exists to solve: a column
        // format applied via set_column_format()/set_column_range_format()
        // loses to a cell's own number format under OOXML precedence
        // rules, silently dropping borders on date/datetime columns.
        // Merging into the per-cell format here sidesteps that rule
        // entirely rather than tripping over it.
        let col_fmts_owned: Vec<Option<RustFormat>> = col_kind
            .iter()
            .zip(requested_fmt_by_pos.into_iter())
            .map(
                |(&kind, requested)| match (default_num_format(kind), requested) {
                    (None, requested) => requested,
                    (Some(nf), None) => Some(RustFormat::new().set_num_format(nf)),
                    // The caller's own number format wins; the default is only
                    // filled in when their Format doesn't set one (issue #60).
                    (Some(nf), Some(f)) if !has_num_format(&f) => Some(f.set_num_format(nf)),
                    (Some(_), Some(f)) => Some(f),
                },
            )
            .collect();

        let mut row_cursor = start_row;
        let mut started = false;
        let mut warned_big_int = false;

        for batch in reader {
            let batch: RecordBatch = batch.map_err(to_pyerr)?;

            // Borrowed per batch rather than once for the whole call. Pulling
            // the next batch runs the producer's callback, which for a
            // Python-implemented reader can execute arbitrary Python; holding
            // the workbook borrow across that would turn any re-entrant access
            // into an avoidable error. Re-borrowing costs one lookup per
            // batch, not per cell.
            let wb_ref = self.workbook.borrow(py);
            let mut wb = wb_ref
                .inner
                .try_borrow_mut()
                .map_err(|_| reentrant_workbook_err())?;
            let sheet = wb
                .worksheet_from_index(self.index)
                .map_err(xlsx_err_to_pyerr)?;

            // Written on the first batch rather than before the loop, so a
            // producer that yields no batches at all still writes nothing --
            // matching the previous behaviour of returning early when the
            // collected Vec was empty.
            if !started {
                started = true;
                if write_header {
                    for (i, name) in field_names.iter().enumerate() {
                        write_value(
                            sheet,
                            row_cursor,
                            start_col + i as u16,
                            &CellValue::Str(Cow::Borrowed(name.as_str())),
                            head_fmt,
                            self.nonfinite.get(),
                        )
                        .map_err(xlsx_err_to_pyerr)?;
                    }
                    row_cursor += 1;
                }
            }

            let batch = &batch;
            // The schema was validated up front from the reader's declared
            // schema, so a failure here means a batch's actual column type
            // disagrees with what the producer declared. By this point rows
            // may already be on the sheet, which makes the failure
            // unrecoverable: re-raise it as RuntimeError rather than the
            // TypeError resolve_arrow_column() produces, so that callers
            // which treat TypeError as "unsupported type, retry another way"
            // -- notably dataframe.py's per-cell fallback -- do not silently
            // re-write the same rows and duplicate them.
            let batch_err = |e: PyErr| {
                PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
                    "write_dataframe(): a record batch's column type disagrees with \
                     the stream's declared schema after {} row(s) had already been \
                     written. The worksheet is now partially written and this call \
                     cannot be safely retried. Underlying error: {e}",
                    row_cursor.saturating_sub(start_row)
                ))
            };
            let normalized: Vec<ArrayRef> = (0..batch.num_columns())
                .map(|c| apply_norm(batch.column(c), &norms[c]))
                .collect::<PyResult<Vec<_>>>()
                .map_err(batch_err)?;
            let columns: Vec<ArrowColumn<'_>> = normalized
                .iter()
                .map(|a| resolve_arrow_column(a.as_ref()))
                .collect::<PyResult<Vec<_>>>()
                .map_err(batch_err)?;

            // Column formats (including any column_formats merge) were
            // computed once before this loop, keyed by position -- same
            // for every batch, since a column's dtype and requested
            // format don't change mid-stream. This replaces what used to
            // be a per-batch match on each column's resolved ArrowColumn
            // variant with a cheap reference lookup, so the inner
            // per-cell loop below is untouched either way: passing
            // column_formats adds work before the batch loop, not inside
            // it.
            let col_fmts: Vec<Option<&RustFormat>> =
                col_fmts_owned.iter().map(|f| f.as_ref()).collect();

            // Int64/UInt64 values beyond 2**53 can't be stored exactly in
            // Excel. min/max are vectorised, so this is cheap next to the
            // per-cell writes; warn once per write_dataframe() call.
            if !warned_big_int {
                let unsafe_int = columns.iter().any(|c| match c {
                    ArrowColumn::Int64(a) => {
                        arrow::compute::min(*a).is_some_and(|v| (v as f64) < -MAX_SAFE_INT)
                            || arrow::compute::max(*a).is_some_and(|v| (v as f64) > MAX_SAFE_INT)
                    }
                    ArrowColumn::UInt64(a) => {
                        arrow::compute::max(*a).is_some_and(|v| (v as f64) > MAX_SAFE_INT)
                    }
                    _ => false,
                });
                if unsafe_int {
                    warned_big_int = true;
                    Python::with_gil(|py| warn_unsafe_ints(py, "write_dataframe(): a column"))?;
                }
            }

            for r in 0..batch.num_rows() {
                for (c, col) in columns.iter().enumerate() {
                    let cv = arrow_cell_value(col, r);
                    // A null Arrow value stays genuinely absent from the
                    // sheet, even when this column has a column_formats
                    // entry. Before this check existed, a null in a
                    // formatted column reached write_value() with
                    // Some(fmt), which matches its Blank+Some(fmt) arm
                    // and calls write_blank() -- materializing a cell
                    // whose only purpose was to carry the format. That
                    // arm is correct and stays as-is for the single-cell
                    // APIs (write(), write_row(), write_records(), ...),
                    // where an explicit None paired with a format is the
                    // caller asking for a formatted blank cell on
                    // purpose. A null in a dataframe column is a
                    // different thing -- an absent value, not a request
                    // for a styled blank -- so the skip is scoped to
                    // this loop rather than to write_value() itself.
                    //
                    // On sparse wide data (the normal shape for survey
                    // exports, where most variables are not asked of
                    // most respondents) skipping nulls here is not a
                    // minor saving: a 76,480-column sheet with ~115
                    // populated cells per row was materializing all
                    // 16,000 cells per row on the grid sheets, at 29x
                    // the file size and 84x the write time.
                    if matches!(cv, CellValue::Blank) {
                        continue;
                    }
                    let col_num = start_col + c as u16;
                    write_value(
                        sheet,
                        row_cursor,
                        col_num,
                        &cv,
                        col_fmts[c],
                        self.nonfinite.get(),
                    )
                    .map_err(|e| arrow_write_err(&cv, &field_names[c], r, e))?;
                }
                row_cursor += 1;
            }
        }

        // row_cursor now sits one past the last row written.
        self.advance_row_mark(row_cursor.saturating_sub(1));

        Ok(())
    }

    fn with_sheet<F, R>(&self, py: Python<'_>, f: F) -> PyResult<R>
    where
        F: FnOnce(&mut RustWorksheet) -> Result<R, rust_xlsxwriter::XlsxError>,
    {
        let wb_ref = self.workbook.borrow(py);
        let mut wb = wb_ref
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        let sheet = wb
            .worksheet_from_index(self.index)
            .map_err(xlsx_err_to_pyerr)?;
        guard(|| f(sheet).map_err(xlsx_err_to_pyerr))
    }

    // Call before writing to `row`. No-op unless constant_memory is set.
    // Rejects a write to any row before the highest row already written,
    // with a clear Python exception, instead of letting it through to
    // rust_xlsxwriter's silent-corruption path. Advances the tracked
    // high-water mark to `row` on success.
    fn check_row_order(&self, row: u32) -> PyResult<()> {
        if self.constant_memory {
            let min_row = self.min_allowed_row.get();
            if row < min_row {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "Cannot write to row {row}: this worksheet was created with \
                     constant_memory=True, which requires rows to be written in \
                     non-decreasing order, and row {min_row} has already been \
                     written. (rust_xlsxwriter itself does not raise an error for \
                     this -- it would silently produce a corrupt or incomplete \
                     .xlsx file instead -- so this check exists specifically to \
                     catch it here.)"
                )));
            }
            self.min_allowed_row.set(row);
        }
        Ok(())
    }

    // Same as check_row_order(), but for a call that's already known (by
    // the caller) to touch rows up through `last_row_touched` in one go
    // (write_column, merge_range, write_records, write_dataframe) --
    // validates the starting row, then advances the high-water mark to
    // the last row actually written instead of just the first, so a
    // later out-of-order call is still caught correctly.
    fn check_row_order_range(&self, first_row: u32, last_row_touched: u32) -> PyResult<()> {
        self.check_row_order(first_row)?;
        if self.constant_memory {
            self.min_allowed_row.set(last_row_touched);
        }
        Ok(())
    }

    // Same first_row check as check_row_order(), but never advances the
    // high-water mark. Used by group_rows()/group_rows_collapsed() as a
    // defensive ordering guard: rejects grouping a row range that
    // includes a row already written, on the general principle that
    // retroactively modifying an already-flushed row's metadata isn't
    // safe. (Verified separately, and documented on group_rows() itself,
    // that constant_memory mode currently doesn't apply per-row grouping
    // to the streamed output at all regardless of ordering -- this guard
    // is not what that limitation is about; it protects against writing
    // backwards, same category of hazard as check_row_order_range().)
    // check_row_order_range() would be the wrong choice here: it
    // advances the mark to the range's *last* row even though nothing
    // has actually been written yet, which incorrectly blocks two real,
    // legitimate patterns -- grouping a nested sub-range after its
    // containing range (group_rows(0, 9) then group_rows(1, 5), the
    // normal way nested outlines are built) and writing an earlier,
    // not-yet-covered row after a grouping call for a later range. The
    // mark should only advance when a row is actually consumed by a
    // write, which check_row_order() (called separately, by
    // write()/write_row()/etc) already handles.
    fn check_row_order_readonly(&self, first_row: u32) -> PyResult<()> {
        if self.constant_memory {
            let min_row = self.min_allowed_row.get();
            if first_row < min_row {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "Cannot group row {first_row}: this worksheet was created with \
                     constant_memory=True, and row {min_row} has already been \
                     written. Grouping must happen before the rows it covers are \
                     written."
                )));
            }
        }
        Ok(())
    }

    // Raises the high-water mark after a write whose extent was not known
    // in advance. write_dataframe() streams batches from the Arrow producer
    // rather than collecting them, so the total row count is unavailable
    // until the last batch has been consumed; it validates start_row up
    // front with check_row_order() and then calls this at the end.
    fn advance_row_mark(&self, row: u32) {
        if self.constant_memory && row > self.min_allowed_row.get() {
            self.min_allowed_row.set(row);
        }
    }
}

#[pymethods]
impl Worksheet {
    #[pyo3(signature = (row, col, value, format=None))]
    fn write(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        value: &Bound<'_, PyAny>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        let cv = classify(value)?;
        self.check_row_order(row)?;
        let fmt = format.map(|f| &f.inner);
        self.with_sheet(py, |sheet| {
            write_value(sheet, row, col, &cv, fmt, self.nonfinite.get())
        })
    }

    #[pyo3(signature = (row, col, values, format=None))]
    fn write_row(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        values: &Bound<'_, PyList>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = format.map(|f| &f.inner);
        let mut classified = Vec::with_capacity(values.len());
        for v in values.iter() {
            classified.push(classify(&v)?);
        }
        self.with_sheet(py, |sheet| {
            for (i, cv) in classified.iter().enumerate() {
                write_value(sheet, row, col + i as u16, cv, fmt, self.nonfinite.get())?;
            }
            Ok(())
        })
    }

    #[pyo3(signature = (row, col, values, format=None))]
    fn write_column(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        values: &Bound<'_, PyList>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        let fmt = format.map(|f| &f.inner);
        let mut classified = Vec::with_capacity(values.len());
        for v in values.iter() {
            classified.push(classify(&v)?);
        }
        if !classified.is_empty() {
            let last_row = row + (classified.len() as u32 - 1);
            self.check_row_order_range(row, last_row)?;
        }
        self.with_sheet(py, |sheet| {
            for (i, cv) in classified.iter().enumerate() {
                write_value(sheet, row + i as u32, col, cv, fmt, self.nonfinite.get())?;
            }
            Ok(())
        })
    }

    /// Write a list of columns (each a list of values) starting at
    /// (row, col): `columns[0]` goes down column `col`, `columns[1]` down
    /// `col + 1`, and so on. The column-wise counterpart of write_rows().
    #[pyo3(signature = (row, col, columns, format=None))]
    fn write_columns(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        columns: &Bound<'_, PyList>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        let fmt = format.map(|f| &f.inner);
        let mut classified: Vec<Vec<CellValue>> = Vec::with_capacity(columns.len());
        let mut max_len = 0usize;
        for column in columns.iter() {
            let column = column.downcast::<PyList>().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "write_columns() expects a list of lists (one list per column)",
                )
            })?;
            let mut vals = Vec::with_capacity(column.len());
            for v in column.iter() {
                vals.push(classify(&v)?);
            }
            max_len = max_len.max(vals.len());
            classified.push(vals);
        }
        if (col as usize) + classified.len().saturating_sub(1) > u16::MAX as usize {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "write_columns(): the columns run past the last worksheet column",
            ));
        }
        if max_len > 0 {
            self.check_row_order_range(row, row + (max_len as u32 - 1))?;
        }
        // Row-major order, not column by column: constant_memory and
        // low_memory worksheets stream each row out as soon as a later one
        // is started, and silently ignore (with only a stderr line) any
        // write to a row that was already flushed. Walking the rows keeps
        // every cell in a legal order in every mode.
        self.with_sheet(py, |sheet| {
            for i in 0..max_len {
                for (c, vals) in classified.iter().enumerate() {
                    if let Some(cv) = vals.get(i) {
                        write_value(
                            sheet,
                            row + i as u32,
                            col + c as u16,
                            cv,
                            fmt,
                            self.nonfinite.get(),
                        )?;
                    }
                }
            }
            Ok(())
        })
    }

    // write_rows() is a list-of-lists bulk write path. Unlike write_records()
    // which takes list[dict] and does a Python hash lookup per cell, this
    // takes list[list] and accesses values by position — zero hash lookups.
    // For bulk data from CSV readers, DB cursors, or any positional source,
    // this is faster than write_records().
    //
    // Classify and write are interleaved in a single pass, same as
    // write_records(): borrow the worksheet once, then for each row read
    // its values and write them immediately, rather than classifying the
    // entire dataset into a Vec<Vec<CellValue>> before writing anything.
    // An earlier version did the two-pass version -- it reads as a
    // deliberate "separate Python calls from the I/O path" optimization,
    // but it isn't one: it holds the whole dataset in memory twice (as
    // Python objects, then again as classified Rust values) for no
    // corresponding speed benefit, which write_records()'s own comment
    // already argues against for exactly this reason. Fixed to match.
    //
    // write_header=True writes the first row with header_format (matching
    // write_records() API). Default is write_header=False.
    #[pyo3(signature = (start_row, start_col, rows, format=None, header_format=None, write_header=false))]
    fn write_rows(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        rows: &Bound<'_, PyList>,
        format: Option<&Format>,
        header_format: Option<&Format>,
        write_header: bool,
    ) -> PyResult<()> {
        guard(|| {
            self.write_rows_impl(
                py,
                start_row,
                start_col,
                rows,
                format,
                header_format,
                write_header,
            )
        })
    }

    // Writes an entire list-of-dicts dataset in a single Python->Rust
    // call, instead of one call per row or per cell. This exists
    // specifically to remove the FFI-crossing bottleneck: benchmarking
    // showed per-cell write() making 500,000 individual PyO3 calls for
    // a 100k-row x 5-col sheet, where write_records() makes exactly
    // one. All Python object access here (dict lookups, key
    // extraction) happens natively against the passed-in PyList/PyDict
    // without re-entering Python bytecode, so cost scales with data
    // size, not with how many times Python and Rust hand control back
    // and forth.
    //
    // `headers` controls column order and which keys are pulled from
    // each record; if omitted, it's taken from the first record's
    // keys (insertion order, matching Python dict semantics).
    #[pyo3(signature = (start_row, start_col, records, headers=None, format=None, header_format=None, write_header=true))]
    fn write_records(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        records: &Bound<'_, PyList>,
        headers: Option<Vec<String>>,
        format: Option<&Format>,
        header_format: Option<&Format>,
        write_header: bool,
    ) -> PyResult<()> {
        guard(|| {
            self.write_records_impl(
                py,
                start_row,
                start_col,
                records,
                headers,
                format,
                header_format,
                write_header,
            )
        })
    }

    // Zero-copy bulk write from a Polars/Pandas/PyArrow object, via the
    // Arrow PyCapsule Interface. Unlike write_records(), which still
    // does a PyO3 extract() per cell, this reads directly from Arrow's
    // native columnar buffers -- no Python object is touched once the
    // initial __arrow_c_stream__() call hands over the data. See
    // SUPPORTED_ARROW_TYPES for the column types accepted; date and
    // timestamp columns get a date number format applied automatically
    // so they render as dates rather than as raw serial numbers.
    //
    // column_formats (dict[str, Format], keyed by column name) merges a
    // per-column format into every cell of that column as it's written,
    // rather than being applied afterward via set_column_format(), which
    // would lose to a cell's own number format under OOXML precedence
    // rules -- the exact bug this parameter exists to avoid. Merging
    // happens once per column before the batch loop starts (see
    // col_fmts_owned below), not per cell, so it doesn't touch the fast
    // path's per-cell cost. Unknown column names raise ValueError before
    // any row is written.
    #[pyo3(signature = (start_row, start_col, data, header_format=None, write_header=true, column_formats=None, index=None))]
    fn write_dataframe(
        &self,
        py: Python<'_>,
        start_row: u32,
        start_col: u16,
        data: &Bound<'_, PyAny>,
        header_format: Option<&Format>,
        write_header: bool,
        column_formats: Option<&Bound<'_, PyDict>>,
        index: Option<bool>,
    ) -> PyResult<()> {
        guard(|| {
            self.write_dataframe_impl(
                py,
                start_row,
                start_col,
                data,
                header_format,
                write_header,
                column_formats,
                index,
            )
        })
    }

    // Applies a conditional formatting rule to a cell range. Accepts any
    // of the ConditionalFormat* objects. Upstream's add_conditional_format
    // is generic over the ConditionalFormat trait, so the concrete type is
    // recovered by extract_cf()'s downcast chain first.
    fn add_conditional_format(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        cf: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        self.check_row_order_range(first_row, last_row)?;
        let any = extract_cf(cf)?;
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        self.with_sheet(py, |sheet| match &any {
            AnyCf::Cell(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Blank(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Duplicate(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::ErrorCf(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Formula(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Average(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Top(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Text(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Date(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Scale2(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::Scale3(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::DataBar(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
            AnyCf::IconSet(v) => sheet.add_conditional_format(r1, c1, r2, c2, v).map(|_| ()),
        })
    }

    /// The range argument here is the primary validated range; call
    /// DataValidation.set_multi_range() beforehand to validate a
    /// different (or additional) set of cells instead -- that call
    /// replaces this range entirely rather than adding to it.
    ///
    /// Deliberately does NOT call check_row_order_range(): unlike
    /// write()/set_cell_format()/etc, a data validation rule is stored
    /// in its own independent collection (self.data_validations,
    /// confirmed against worksheet.rs) and written as a standalone
    /// <dataValidations> block built from plain row/col numbers, not
    /// looked up from the per-row content buffer constant_memory
    /// streams to disk. There's nothing for the row-order guard to
    /// protect here, and requiring it would incorrectly block calling
    /// this before, after, or interleaved with the writes to the same
    /// range in constant_memory mode, none of which are actually
    /// unsafe.
    fn add_data_validation(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        validation: &DataValidation,
    ) -> PyResult<()> {
        let dv = validation.inner.clone();
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        self.with_sheet(py, |sheet| {
            sheet.add_data_validation(r1, c1, r2, c2, &dv)?;
            Ok(())
        })
    }

    // Adds a single sparkline to one cell.
    fn add_sparkline(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        sparkline: &Sparkline,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let inner = sparkline.inner.clone();
        // rustfmt's fn_call_width (default 60) applies to the argument
        // list of with_sheet: "py, |sheet| sheet.add_sparkline(row, col,
        // &inner).map(|_| ())" is 61 chars, so the closure body has to go
        // in a block. This is why the pre-existing insert_image call next
        // door fits on one line at exactly 60 and this one doesn't.
        self.with_sheet(py, |sheet| {
            sheet.add_sparkline(row, col, &inner).map(|_| ())
        })
    }

    // Adds a grouped sparkline spanning a range of cells. Grouped
    // sparklines share one set of options and, with set_group_max/min, one
    // scale.
    fn add_sparkline_group(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        sparkline: &Sparkline,
    ) -> PyResult<()> {
        self.check_row_order_range(first_row, last_row)?;
        let inner = sparkline.inner.clone();
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        // Split across two statements rather than chaining .map(|_| ()):
        // the chained form is 61 chars wide and rustfmt's chain_width
        // default is 60, so it would get reflowed. A two-statement closure
        // body also can't be collapsed back to a single expression.
        self.with_sheet(py, |sheet| {
            sheet.add_sparkline_group(r1, c1, r2, c2, &inner)?;
            Ok(())
        })
    }

    // Inserts a chart at a cell, optionally offset within it by a number
    // of pixels. Series are attached to the chart beforehand with
    // Chart.push_series().
    #[pyo3(signature = (row, col, chart, x_offset=0, y_offset=0))]
    fn insert_chart(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        chart: &Chart,
        x_offset: u32,
        y_offset: u32,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let inner = &chart.inner;
        self.with_sheet(py, |sheet| {
            sheet.insert_chart_with_offset(row, col, inner, x_offset, y_offset)?;
            Ok(())
        })
    }

    // Applies a format to a whole column. Cells written afterwards inherit
    // it unless they carry a format of their own. This is the escape hatch
    // that was missing when write_dataframe gained date support: without
    // it a caller had no way to reformat a column after the fact.
    fn set_column_format(&self, py: Python<'_>, col: u16, format: &Format) -> PyResult<()> {
        let fmt = &format.inner;
        self.with_sheet(py, |sheet| {
            sheet.set_column_format(col, fmt)?;
            Ok(())
        })
    }

    fn set_column_range_format(
        &self,
        py: Python<'_>,
        first_col: u16,
        last_col: u16,
        format: &Format,
    ) -> PyResult<()> {
        let fmt = &format.inner;
        self.with_sheet(py, |sheet| {
            sheet.set_column_range_format(first_col, last_col, fmt)?;
            Ok(())
        })
    }

    /// Set a uniform width across a range of columns in a single call,
    /// instead of one set_column_width() call per column. Mirrors
    /// set_column_range_format() above. See rust_xlsxwriter's
    /// Worksheet::set_column_range_width().
    fn set_column_range_width(
        &self,
        py: Python<'_>,
        first_col: u16,
        last_col: u16,
        width: f64,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_column_range_width(first_col, last_col, width)?;
            Ok(())
        })
    }

    fn set_row_format(&self, py: Python<'_>, row: u32, format: &Format) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = &format.inner;
        self.with_sheet(py, |sheet| {
            sheet.set_row_format(row, fmt)?;
            Ok(())
        })
    }

    fn set_cell_format(&self, py: Python<'_>, row: u32, col: u16, format: &Format) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = &format.inner;
        self.with_sheet(py, |sheet| {
            sheet.set_cell_format(row, col, fmt)?;
            Ok(())
        })
    }

    fn set_range_format(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        format: &Format,
    ) -> PyResult<()> {
        self.check_row_order_range(first_row, last_row)?;
        let fmt = &format.inner;
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        self.with_sheet(py, |sheet| {
            sheet.set_range_format(r1, c1, r2, c2, fmt)?;
            Ok(())
        })
    }

    /// Like set_range_format(), but also builds a border around the
    /// outside of the range -- up to 9 different per-cell format
    /// combinations (4 corners x 2 sides, 4 edges x 1 side, interior
    /// with none) constructed and applied internally by rust_xlsxwriter,
    /// which is exactly the bookkeeping a caller would otherwise have to
    /// do by hand to put a single border around a rectangular range.
    /// cell_format supplies the interior styling (fill, number format,
    /// etc); border_format supplies the border style/color that gets
    /// distributed around the edge.
    fn set_range_format_with_border(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        cell_format: &Format,
        border_format: &Format,
    ) -> PyResult<()> {
        self.check_row_order_range(first_row, last_row)?;
        let cell_fmt = &cell_format.inner;
        let border_fmt = &border_format.inner;
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        self.with_sheet(py, |sheet| {
            sheet.set_range_format_with_border(r1, c1, r2, c2, cell_fmt, border_fmt)?;
            Ok(())
        })
    }

    /// Clears the format previously applied to a cell (via any of the
    /// write_with_format()-style methods, set_cell_format(), etc),
    /// leaving the cell's value untouched. Infallible in
    /// rust_xlsxwriter -- clearing a cell that was never formatted, or
    /// that doesn't exist yet, is a no-op rather than an error.
    fn clear_cell_format(&self, py: Python<'_>, row: u32, col: u16) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet.clear_cell_format(row, col);
            Ok(())
        })
    }

    // Clears both the value and the format of a cell, leaving it blank.
    // Same row-order guard as clear_cell_format() above, for the same
    // reason (a cell that's already been streamed out in constant_memory
    // mode can't be retroactively cleared).
    fn clear_cell(&self, py: Python<'_>, row: u32, col: u16) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet.clear_cell(row, col);
            Ok(())
        })
    }

    // ---- row/column visibility and sizing ----

    fn set_row_hidden(&self, py: Python<'_>, row: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_row_hidden(row).map(|_| ()))
    }

    fn set_row_unhidden(&self, py: Python<'_>, row: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_row_unhidden(row).map(|_| ()))
    }

    fn set_column_hidden(&self, py: Python<'_>, col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_column_hidden(col).map(|_| ()))
    }

    fn hide_unused_rows(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.hide_unused_rows(enable);
            Ok(())
        })
    }

    fn set_row_height_pixels(&self, py: Python<'_>, row: u32, height: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_row_height_pixels(row, height).map(|_| ())
        })
    }

    fn set_column_width_pixels(&self, py: Python<'_>, col: u16, width: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_column_width_pixels(col, width).map(|_| ())
        })
    }

    fn set_default_row_height(&self, py: Python<'_>, height: f64) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_default_row_height(height);
            Ok(())
        })
    }

    // ---- zoom, selection, tabs, protection ----

    /// Hide zero values in cells (Excel's "Show a zero in cells that have
    /// zero value" turned off).
    #[pyo3(signature = (enable=true))]
    fn set_hidden_zeroes(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_hidden_zeroes(enable);
            Ok(())
        })
    }

    fn set_zoom(&self, py: Python<'_>, zoom: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_zoom(zoom);
            Ok(())
        })
    }

    fn set_selection(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .set_selection(first_row, first_col, last_row, last_col)
                .map(|_| ())
        })
    }

    fn set_top_left_cell(&self, py: Python<'_>, row: u32, col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_top_left_cell(row, col).map(|_| ()))
    }

    fn set_active(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_active(enable);
            Ok(())
        })
    }

    fn set_first_tab(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_first_tab(enable);
            Ok(())
        })
    }

    fn set_right_to_left(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_right_to_left(enable);
            Ok(())
        })
    }

    fn set_view_normal(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_view_normal();
            Ok(())
        })
    }

    fn set_view_page_layout(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_view_page_layout();
            Ok(())
        })
    }

    fn set_view_page_break_preview(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_view_page_break_preview();
            Ok(())
        })
    }

    // ---- ignored errors ----
    // Metadata about a cell/range, not a value write -- same
    // non-mutating row-order guard as group_rows()/group_rows_collapsed()
    // (see check_row_order_readonly() above), so flagging an error on an
    // earlier row after writing a later one isn't blocked.

    fn ignore_error(&self, py: Python<'_>, row: u32, col: u16, error_type: &str) -> PyResult<()> {
        self.check_row_order_readonly(row)?;
        let kind = parse_ignore_error(error_type)?;
        self.with_sheet(py, |sheet| sheet.ignore_error(row, col, kind).map(|_| ()))
    }

    fn ignore_error_range(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        error_type: &str,
    ) -> PyResult<()> {
        self.check_row_order_readonly(first_row)?;
        let kind = parse_ignore_error(error_type)?;
        self.with_sheet(py, |sheet| {
            sheet
                .ignore_error_range(first_row, first_col, last_row, last_col, kind)
                .map(|_| ())
        })
    }

    // ---- autofit tuning ----
    // Upstream deprecates autofit_to_max_width() in favor of
    // set_autofit_max_width() + autofit() (both already exposed below/
    // pre-existing) -- not binding the deprecated method.

    fn set_autofit_max_width(&self, py: Python<'_>, max_width: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_autofit_max_width(max_width);
            Ok(())
        })
    }

    fn set_autofit_max_row(&self, py: Python<'_>, max_row: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_autofit_max_row(max_row);
            Ok(())
        })
    }

    // ---- NaN / infinity display strings ----

    fn set_nan_value(&self, py: Python<'_>, value: &str) -> PyResult<()> {
        self.nonfinite.set(self.nonfinite.get() | NF_NAN);
        self.with_sheet(py, |sheet| {
            sheet.set_nan_value(value);
            Ok(())
        })
    }

    fn set_infinity_value(&self, py: Python<'_>, value: &str) -> PyResult<()> {
        self.nonfinite.set(self.nonfinite.get() | NF_INF);
        self.with_sheet(py, |sheet| {
            sheet.set_infinity_value(value);
            Ok(())
        })
    }

    fn set_neg_infinity_value(&self, py: Python<'_>, value: &str) -> PyResult<()> {
        self.nonfinite.set(self.nonfinite.get() | NF_NEG_INF);
        self.with_sheet(py, |sheet| {
            sheet.set_neg_infinity_value(value);
            Ok(())
        })
    }

    // ---- page setup and printing ----
    // Sheet-level page properties. None of these are guarded by the
    // constant-memory row-order check: they set worksheet metadata rather
    // than writing cells, so they are order-independent even though some
    // take row numbers.

    fn set_landscape(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_landscape();
            Ok(())
        })
    }

    fn set_portrait(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_portrait();
            Ok(())
        })
    }

    // Excel's numeric paper size codes: 1 = Letter, 9 = A4, 8 = A3.
    fn set_paper_size(&self, py: Python<'_>, paper_size: u8) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_paper_size(paper_size);
            Ok(())
        })
    }

    // true prints down then across, false across then down.
    fn set_page_order(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_page_order(enable);
            Ok(())
        })
    }

    // Margins in inches.
    fn set_margins(
        &self,
        py: Python<'_>,
        left: f64,
        right: f64,
        top: f64,
        bottom: f64,
        header: f64,
        footer: f64,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_margins(left, right, top, bottom, header, footer);
            Ok(())
        })
    }

    fn set_print_area(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
    ) -> PyResult<()> {
        let (r1, c1, r2, c2) = (first_row, first_col, last_row, last_col);
        self.with_sheet(py, |sheet| {
            sheet.set_print_area(r1, c1, r2, c2)?;
            Ok(())
        })
    }

    // Rows repeated at the top of every printed page.
    fn set_repeat_rows(&self, py: Python<'_>, first_row: u32, last_row: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_repeat_rows(first_row, last_row)?;
            Ok(())
        })
    }

    // Columns repeated at the left of every printed page.
    fn set_repeat_columns(&self, py: Python<'_>, first_col: u16, last_col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_repeat_columns(first_col, last_col)?;
            Ok(())
        })
    }

    // Scale the sheet to fit a given number of pages. 0 means automatic.
    fn set_print_fit_to_pages(&self, py: Python<'_>, width: u16, height: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_fit_to_pages(width, height);
            Ok(())
        })
    }

    // Percentage, 10 to 400. Mutually exclusive with fit-to-pages in Excel.
    fn set_print_scale(&self, py: Python<'_>, scale: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_scale(scale);
            Ok(())
        })
    }

    // Horizontal page breaks, given as the row numbers to break above.
    fn set_page_breaks(&self, py: Python<'_>, breaks: Vec<u32>) -> PyResult<()> {
        // Upstream strips 0 (a break "above row 0" is meaningless) and then
        // unwraps the last element, so [0] -- all zeros -- used to panic.
        let breaks: Vec<u32> = breaks.into_iter().filter(|b| *b != 0).collect();
        self.with_sheet(py, |sheet| {
            sheet.set_page_breaks(&breaks)?;
            Ok(())
        })
    }

    // Vertical page breaks. Note upstream takes u32 column numbers here,
    // not the u16 used elsewhere.
    fn set_vertical_page_breaks(&self, py: Python<'_>, breaks: Vec<u32>) -> PyResult<()> {
        let breaks: Vec<u32> = breaks.into_iter().filter(|b| *b != 0).collect();
        self.with_sheet(py, |sheet| {
            sheet.set_vertical_page_breaks(&breaks)?;
            Ok(())
        })
    }

    fn set_print_gridlines(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_gridlines(enable);
            Ok(())
        })
    }

    // Screen gridlines are on by default; this is the "View > Show >
    // Gridlines" checkbox equivalent, independent of set_print_gridlines()
    // above (which only affects printed pages).
    fn set_screen_gridlines(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_screen_gridlines(enable);
            Ok(())
        })
    }

    // Print the row numbers and column letters.
    fn set_print_headings(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_headings(enable);
            Ok(())
        })
    }

    fn set_print_center_horizontally(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_center_horizontally(enable);
            Ok(())
        })
    }

    fn set_print_center_vertically(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_center_vertically(enable);
            Ok(())
        })
    }

    fn set_print_black_and_white(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_black_and_white(enable);
            Ok(())
        })
    }

    fn set_print_draft(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_draft(enable);
            Ok(())
        })
    }

    fn set_print_first_page_number(&self, py: Python<'_>, page_number: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_print_first_page_number(page_number);
            Ok(())
        })
    }

    #[pyo3(signature = (first_row, first_col, last_row, last_col, value, format=None))]
    fn merge_range(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        value: &Bound<'_, PyAny>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        let cv = classify(value)?;
        self.check_row_order_range(first_row, last_row)?;
        check_area_cost(
            py,
            "merge_range()",
            u64::from(last_row.abs_diff(first_row)) + 1,
            u64::from(last_col.abs_diff(first_col)) + 1,
            160,
        )?;
        let default_fmt = RustFormat::new();
        let fmt: &RustFormat = format.map(|f| &f.inner).unwrap_or(&default_fmt);
        self.with_sheet(py, |sheet| {
            merge_value(
                sheet,
                first_row,
                first_col,
                last_row,
                last_col,
                &cv,
                fmt,
                self.nonfinite.get(),
            )
        })
    }

    fn set_column_width(&self, py: Python<'_>, col: u16, width: f64) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_column_width(col, width).map(|_| ()))
    }

    // Upstream's own set_row_height() rounds the point value to pixels
    // for storage (integer u32), so anything that isn't a multiple of 3
    // points comes back rounded to the nearest 0.75pt -- see
    // exact_row_heights' doc comment on Workbook and patch_row_heights()
    // below for the full story and the fix. Recorded only after the
    // upstream call succeeds, so a failed call (e.g. row out of range)
    // never pollutes the table with a height that was never actually
    // applied.
    fn set_row_height(&self, py: Python<'_>, row: u32, height: f64) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_row_height(row, height).map(|_| ()))?;
        let wb_ref = self.workbook.borrow(py);
        wb_ref
            .exact_row_heights
            .borrow_mut()
            .entry(self.index)
            .or_default()
            .insert(row, height);
        Ok(())
    }

    fn freeze_panes(&self, py: Python<'_>, row: u32, col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_freeze_panes(row, col).map(|_| ()))
    }

    // KNOWN LIMITATION, verified against actual output rather than
    // assumed: in constant_memory mode, individual <row> elements do
    // NOT get an outlineLevel attribute at all -- only
    // <sheetFormatPr outlineLevelRow="N"/> (the sheet-wide maximum
    // level) is written. This appears to be a constant_memory
    // streaming limitation in rust_xlsxwriter itself: per-row content
    // is flushed as each row is written, and grouping metadata isn't
    // picked up into that per-row output the way it is in the default
    // (buffered) mode. group_rows() still succeeds and still records
    // the correct max level, so it isn't rejected outright -- but the
    // visual per-row grouping in Excel will not actually appear when
    // constant_memory=True is used. Not worked around here (would mean
    // writing worksheet XML directly); worth reporting upstream.
    //
    // The row-order guard below (check_row_order_readonly(), not the
    // mutating check_row_order_range() that set_range_format()/
    // set_cell_format()/add_conditional_format() use) is kept
    // regardless: it protects the specific case of grouping a row
    // range that includes rows already written, which is a real
    // ordering hazard independent of the limitation above, and it
    // deliberately doesn't advance the high-water mark the way an
    // actual write would -- see that method's own comment for why
    // check_row_order_range() would incorrectly break the normal
    // nested-outline pattern (outer range grouped first, then inner)
    // and block subsequent writes to earlier, ungrouped rows.
    //
    // group_columns()/group_columns_collapsed()/group_symbols_above/
    // group_symbols_to_left() don't touch per-row content at all
    // (columns are a separate <cols> section, symbols-position is a
    // worksheet-level flag), so none of this applies to them -- no
    // guard needed and no constant_memory limitation, same as
    // set_column_width()/set_tab_color() below.
    fn group_rows(&self, py: Python<'_>, first_row: u32, last_row: u32) -> PyResult<()> {
        self.check_row_order_readonly(first_row)?;
        self.with_sheet(py, |sheet| {
            sheet.group_rows(first_row, last_row)?;
            Ok(())
        })
    }

    /// Same as group_rows(), but the group starts collapsed. The row
    /// immediately after last_row becomes the summary/toggle row --
    /// confirmed against worksheet.rs's group_rows_collapsed(), which
    /// sets the collapsed property on last_row + 1, not on last_row
    /// itself.
    fn group_rows_collapsed(&self, py: Python<'_>, first_row: u32, last_row: u32) -> PyResult<()> {
        self.check_row_order_readonly(first_row)?;
        self.with_sheet(py, |sheet| {
            sheet.group_rows_collapsed(first_row, last_row)?;
            Ok(())
        })
    }

    fn group_columns(&self, py: Python<'_>, first_col: u16, last_col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.group_columns(first_col, last_col)?;
            Ok(())
        })
    }

    /// Same as group_columns(), but the group starts collapsed. The
    /// column immediately after last_col becomes the summary/toggle
    /// column, same pattern as group_rows_collapsed().
    fn group_columns_collapsed(
        &self,
        py: Python<'_>,
        first_col: u16,
        last_col: u16,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.group_columns_collapsed(first_col, last_col)?;
            Ok(())
        })
    }

    /// Places the [+]/[-] row outline toggle above each group instead of
    /// below (Excel's default). A worksheet-level display setting, not
    /// per-group -- call once, it affects every group_rows() on the
    /// sheet.
    fn group_symbols_above(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.group_symbols_above(enable);
            Ok(())
        })
    }

    /// Places the [+]/[-] column outline toggle to the left of each
    /// group instead of the right (Excel's default). Worksheet-level,
    /// same as group_symbols_above().
    fn group_symbols_to_left(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.group_symbols_to_left(enable);
            Ok(())
        })
    }

    fn set_tab_color(&self, py: Python<'_>, color: &str) -> PyResult<()> {
        let c = parse_color(color)?;
        self.with_sheet(py, |sheet| {
            sheet.set_tab_color(c);
            Ok(())
        })
    }

    // set_header()/set_footer() are infallible in rust_xlsxwriter (they
    // return &mut Worksheet for chaining, not Result) -- Excel's 256
    // character limit on the combined header/footer string, including
    // control characters, isn't checked here or upstream; an oversized
    // string is silently truncated by Excel when the file is opened,
    // not rejected at write time. See
    // https://rustxlsxwriter.github.io/worksheet/headers.html for the
    // &L/&C/&R section-alignment codes. This binding doesn't validate
    // the string, but it isn't a raw pass-through either: rust_xlsxwriter
    // normalizes Excel's newer &[Page]/&[Pages]/&[Tab] bracket syntax to
    // the older single-letter codes (&P/&N/&A) before writing, confirmed
    // against actual output rather than assumed -- both forms are valid
    // Excel codes and render identically once opened, this crate just
    // doesn't preserve which spelling was given.
    fn set_header(&self, py: Python<'_>, text: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_header(text);
            Ok(())
        })
    }

    fn set_footer(&self, py: Python<'_>, text: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_footer(text);
            Ok(())
        })
    }

    // Requires a matching &[Picture]/&[G] placeholder already present in
    // the header/footer text (set via set_header()/set_footer() above) --
    // upstream raises ParameterError otherwise, which this just
    // propagates rather than pre-validating itself.
    fn set_header_image(&self, py: Python<'_>, image_path: &str, position: &str) -> PyResult<()> {
        let image = load_image(image_path)?;
        let parsed = parse_header_image_position(position)?;
        self.with_sheet(py, |sheet| {
            sheet.set_header_image(&image, parsed).map(|_| ())
        })
    }

    fn set_footer_image(&self, py: Python<'_>, image_path: &str, position: &str) -> PyResult<()> {
        let image = load_image(image_path)?;
        let parsed = parse_header_image_position(position)?;
        self.with_sheet(py, |sheet| {
            sheet.set_footer_image(&image, parsed).map(|_| ())
        })
    }

    fn set_header_footer_scale_with_doc(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_header_footer_scale_with_doc(enable);
            Ok(())
        })
    }

    fn set_header_footer_align_with_page(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_header_footer_align_with_page(enable);
            Ok(())
        })
    }

    fn hide(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_hidden(true);
            Ok(())
        })
    }

    // protect() enables worksheet protection.
    //
    // IMPORTANT: calling protect() with no password (or password=None)
    // still enables Excel sheet protection, but with an empty-string
    // password. In Excel, an empty-string password means the sheet IS
    // protected (editing is blocked) but anyone can unprotect it
    // without entering a password. This is intentional -- it deters
    // casual edits without requiring secret management -- but callers
    // should be aware it is NOT a security mechanism. Pass a non-empty
    // password string if you want password-gated unprotection.
    #[pyo3(signature = (password=None))]
    fn protect(&self, py: Python<'_>, password: Option<&str>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            match password {
                Some(p) => {
                    sheet.protect_with_password(p);
                }
                None => {
                    sheet.protect();
                }
            }
            Ok(())
        })
    }

    // Sets which worksheet elements are protected/unprotected (rather
    // than the simple on/off of protect() above). Optionally also sets
    // a password in the same call -- protect_with_options() and
    // protect_with_password() write independent fields upstream, so
    // combining them here is just a convenience, not a real upstream
    // method.
    #[pyo3(signature = (options, password=None))]
    fn protect_with_options(
        &self,
        py: Python<'_>,
        options: &ProtectionOptions,
        password: Option<&str>,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.protect_with_options(&options.inner);
            if let Some(p) = password {
                sheet.protect_with_password(p);
            }
            Ok(())
        })
    }

    // name/password default to upstream's own defaults ("" -- name
    // becomes "Range1"/"Range2"/... automatically, password becomes
    // no password).
    #[pyo3(signature = (first_row, first_col, last_row, last_col, name="", password=""))]
    fn unprotect_range(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        name: &str,
        password: &str,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .unprotect_range_with_options(
                    first_row, first_col, last_row, last_col, name, password,
                )
                .map(|_| ())
        })
    }

    #[pyo3(signature = (row, col, formula, format=None))]
    fn write_formula(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        formula: &str,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = format.map(|f| &f.inner);
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_formula_with_format(row, col, formula, f)
                .map(|_| ()),
            None => sheet.write_formula(row, col, formula).map(|_| ()),
        })
    }

    /// Legacy (CSE) array formula over a range, e.g.
    /// write_array_formula(0, 0, 2, 0, "{=SUM(B1:C3*B1:C3)}").
    #[pyo3(signature = (first_row, first_col, last_row, last_col, formula, format=None))]
    fn write_array_formula(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        formula: &str,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(first_row)?;
        check_area_cost(
            py,
            "write_array_formula()",
            u64::from(last_row.abs_diff(first_row)) + 1,
            u64::from(last_col.abs_diff(first_col)) + 1,
            150,
        )?;
        self.with_sheet(py, |sheet| {
            match format {
                Some(f) => sheet.write_array_formula_with_format(
                    first_row, first_col, last_row, last_col, formula, &f.inner,
                ),
                None => {
                    sheet.write_array_formula(first_row, first_col, last_row, last_col, formula)
                }
            }
            .map(|_| ())
        })
    }

    /// Dynamic-array formula over an explicit spill range.
    #[pyo3(signature = (first_row, first_col, last_row, last_col, formula, format=None))]
    fn write_dynamic_array_formula(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        formula: &str,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(first_row)?;
        check_area_cost(
            py,
            "write_dynamic_array_formula()",
            u64::from(last_row.abs_diff(first_row)) + 1,
            u64::from(last_col.abs_diff(first_col)) + 1,
            150,
        )?;
        self.with_sheet(py, |sheet| {
            match format {
                Some(f) => sheet.write_dynamic_array_formula_with_format(
                    first_row, first_col, last_row, last_col, formula, &f.inner,
                ),
                None => sheet
                    .write_dynamic_array_formula(first_row, first_col, last_row, last_col, formula),
            }
            .map(|_| ())
        })
    }

    /// Dynamic formula in a single cell (spills as far as Excel needs).
    #[pyo3(signature = (row, col, formula, format=None))]
    fn write_dynamic_formula(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        formula: &str,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            match format {
                Some(f) => sheet.write_dynamic_formula_with_format(row, col, formula, &f.inner),
                None => sheet.write_dynamic_formula(row, col, formula),
            }
            .map(|_| ())
        })
    }

    /// Default cell format, row height (pixels) and column width (pixels)
    /// for the whole sheet. Call before writing with any other format.
    fn set_default_format(
        &self,
        py: Python<'_>,
        format: &Format,
        row_height: u32,
        col_width: u32,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .set_default_format(&format.inner, row_height, col_width)
                .map(|_| ())
        })
    }

    /// hide() is set_hidden(True); set_hidden(False) unhides.
    #[pyo3(signature = (enable=true))]
    fn set_hidden(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_hidden(enable);
            Ok(())
        })
    }

    // Writes a genuine Excel error-typed cell (t="e" in the XML, and
    // openpyxl reads it back as cell.data_type == "e") rather than a
    // string that merely looks like an error. Excel has no way to write
    // a literal error value directly -- upstream's own mechanism is a
    // formula whose cached result is an error string, so that's what
    // this does under the hood: writes a real formula that evaluates to
    // the same error (see parse_error_code() above for exactly which
    // one per code), then overrides its cached result to match. Callers
    // don't need to know any of that; it's just write_error(row, col,
    // "#NUM!"). Unlike set_nan_value()/set_infinity_value(), which
    // substitute a *string* for an unrepresentable float and were never
    // going to produce a true error cell (that's how upstream's own
    // NaN/Inf handling works, not a limitation of this binding).
    #[pyo3(signature = (row, col, error_code, format=None))]
    fn write_error(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        error_code: &str,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let formula = parse_error_code(error_code)?;
        let fmt = format.map(|f| &f.inner);
        self.with_sheet(py, |sheet| {
            match fmt {
                Some(f) => sheet.write_formula_with_format(row, col, formula, f)?,
                None => sheet.write_formula(row, col, formula)?,
            };
            sheet.set_formula_result(row, col, error_code);
            Ok(())
        })
    }

    // write_url writes a hyperlink cell. Optional `text` overrides the
    // display label (defaults to the URL itself). Optional `tip` sets the
    // tooltip that appears on hover. Both map to rust_xlsxwriter's Url
    // builder, which was introduced in 0.75.
    #[pyo3(signature = (row, col, url, format=None, text=None, tip=None))]
    fn write_url(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        url: &str,
        format: Option<&Format>,
        text: Option<&str>,
        tip: Option<&str>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        // Build the Url value via the builder chain. Url::set_text/set_tip
        // consume self and return Url, so we fold the optional fields in.
        // Pass `link` by value (not &link): write_url/write_url_with_format
        // take `impl Into<Url>`, which Url satisfies but &Url does not.
        let link = {
            let mut u = rust_xlsxwriter::Url::new(url);
            if let Some(t) = text {
                u = u.set_text(t);
            }
            if let Some(t) = tip {
                u = u.set_tip(t);
            }
            u
        };
        let fmt = format.map(|f| &f.inner);
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_url_with_format(row, col, link.clone(), f)
                .map(|_| ()),
            None => sheet.write_url(row, col, link).map(|_| ()),
        })
    }

    #[pyo3(signature = (row, col, year, month, day, hour, min, sec, format=None))]
    fn write_datetime(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        year: u16,
        month: u8,
        day: u8,
        hour: u16,
        min: u8,
        sec: f64,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = format.map(|f| &f.inner);
        let dt = ExcelDateTime::from_ymd(year, month, day)
            .map_err(xlsx_err_to_pyerr)?
            .and_hms(hour, min, sec)
            .map_err(xlsx_err_to_pyerr)?;
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_datetime_with_format(row, col, &dt, f)
                .map(|_| ()),
            None => sheet.write_datetime(row, col, &dt).map(|_| ()),
        })
    }

    #[pyo3(signature = (row, col, year, month, day, format=None))]
    fn write_date(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        year: u16,
        month: u8,
        day: u8,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let fmt = format.map(|f| &f.inner);
        let dt = ExcelDateTime::from_ymd(year, month, day).map_err(xlsx_err_to_pyerr)?;
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_datetime_with_format(row, col, &dt, f)
                .map(|_| ()),
            None => sheet.write_datetime(row, col, &dt).map(|_| ()),
        })
    }

    // write_datetime_py / write_date_py accept Python datetime/date objects
    // directly, instead of separate year/month/day/hour/min/sec args.
    // The existing write_datetime()/write_date() with individual components
    // are kept for backwards compatibility.
    //
    // Python's datetime module is accessed via PyO3's bound interface:
    // we pull year/month/day/hour/minute/second out of the Python object
    // with attribute lookups rather than using a special datetime extractor,
    // which avoids a dependency on PyO3's chrono feature.
    #[pyo3(signature = (row, col, dt, format=None))]
    fn write_datetime_py(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        dt: &Bound<'_, PyAny>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let year: u16 = dt.getattr("year")?.extract()?;
        let month: u8 = dt.getattr("month")?.extract()?;
        let day: u8 = dt.getattr("day")?.extract()?;
        let hour: u16 = dt.getattr("hour")?.extract()?;
        let minute: u8 = dt.getattr("minute")?.extract()?;
        let second: u8 = dt.getattr("second")?.extract()?;
        let microsecond: u32 = dt.getattr("microsecond")?.extract()?;
        let sec_frac = second as f64 + microsecond as f64 / 1_000_000.0;
        let fmt = format.map(|f| &f.inner);
        let edt = ExcelDateTime::from_ymd(year, month, day)
            .map_err(xlsx_err_to_pyerr)?
            .and_hms(hour, minute, sec_frac)
            .map_err(xlsx_err_to_pyerr)?;
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_datetime_with_format(row, col, &edt, f)
                .map(|_| ()),
            None => sheet.write_datetime(row, col, &edt).map(|_| ()),
        })
    }

    #[pyo3(signature = (row, col, date, format=None))]
    fn write_date_py(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        date: &Bound<'_, PyAny>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let year: u16 = date.getattr("year")?.extract()?;
        let month: u8 = date.getattr("month")?.extract()?;
        let day: u8 = date.getattr("day")?.extract()?;
        let fmt = format.map(|f| &f.inner);
        let edt = ExcelDateTime::from_ymd(year, month, day).map_err(xlsx_err_to_pyerr)?;
        self.with_sheet(py, |sheet| match fmt {
            Some(f) => sheet
                .write_datetime_with_format(row, col, &edt, f)
                .map(|_| ()),
            None => sheet.write_datetime(row, col, &edt).map(|_| ()),
        })
    }

    // write_rich_string writes a cell containing multiple text fragments
    // with different formats (bold, italic, colors, etc.). The `parts`
    // argument is a list of (text, format_or_none) tuples:
    //
    //   ws.write_rich_string(0, 0, [
    //       ("Hello, ", None),
    //       ("bold part", bold_fmt),
    //       (" and back to normal", None),
    //   ])
    //
    // At least one fragment must carry a non-None format, or Excel will
    // store the result as plain text. rust_xlsxwriter raises an XlsxError
    // if given an empty list or all-None formats, which surfaces here as
    // ValueError.
    //
    // Lifetime strategy: rather than fighting the borrow checker trying to
    // hold &RustFormat refs from PyRef borrows alongside the workbook
    // borrow in with_sheet(), we materialise owned (String, RustFormat)
    // pairs first, then build the &[(&str, &RustFormat)] slice over that
    // owned Vec inside the closure. The clone cost is negligible -- rich
    // strings are short by definition (Excel's own cell limit applies).
    #[pyo3(signature = (row, col, parts, format=None))]
    fn write_rich_string(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        parts: Vec<(String, Option<Py<Format>>)>,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        if parts.is_empty() {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "write_rich_string(): parts list must not be empty",
            ));
        }
        // Build owned (text, format_clone) pairs. Cloning RustFormat is
        // cheap (it's a pure value type) and lets us avoid the lifetime
        // entanglement of holding PyRef borrows across the with_sheet call.
        let owned: Vec<(RustFormat, String)> = parts
            .into_iter()
            .map(|(text, fmt_py)| {
                let fmt_owned = match fmt_py {
                    Some(f) => f.borrow(py).inner.clone(),
                    None => RustFormat::new(),
                };
                (fmt_owned, text)
            })
            .collect();

        // Build the &[(&RustFormat, &str)] slice that rust_xlsxwriter expects.
        // Note: upstream API is (&Format, &str) -- format first, text second.
        let rich_parts: Vec<(&RustFormat, &str)> = owned
            .iter()
            .map(|(fmt, text)| (fmt, text.as_str()))
            .collect();

        let cell_fmt = format.map(|f| &f.inner);
        self.with_sheet(py, |sheet| match cell_fmt {
            Some(f) => sheet
                .write_rich_string_with_format(row, col, &rich_parts, f)
                .map(|_| ()),
            None => sheet.write_rich_string(row, col, &rich_parts).map(|_| ()),
        })
    }

    fn insert_image(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| sheet.insert_image(row, col, &image).map(|_| ()))
    }

    fn insert_image_with_offset(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
        x_offset: u32,
        y_offset: u32,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| {
            sheet
                .insert_image_with_offset(row, col, &image, x_offset, y_offset)
                .map(|_| ())
        })
    }

    // "Place in Cell" -- only renders in Excel 365 (2023+); older Excel
    // shows #VALUE!. insert_image_fit_to_cell() below works everywhere.
    fn embed_image(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| sheet.embed_image(row, col, &image).map(|_| ()))
    }

    #[pyo3(signature = (row, col, image_path, format))]
    fn embed_image_with_format(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
        format: &Format,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| {
            sheet
                .embed_image_with_format(row, col, &image, &format.inner)
                .map(|_| ())
        })
    }

    // Scales the image to fit the cell (over the cell, not embedded in
    // it, so -- unlike embed_image() -- this renders in every Excel
    // version).
    #[pyo3(signature = (row, col, image_path, keep_aspect_ratio=true))]
    fn insert_image_fit_to_cell(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
        keep_aspect_ratio: bool,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| {
            sheet
                .insert_image_fit_to_cell(row, col, &image, keep_aspect_ratio)
                .map(|_| ())
        })
    }

    fn insert_image_fit_to_cell_centered(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        image_path: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| {
            sheet
                .insert_image_fit_to_cell_centered(row, col, &image)
                .map(|_| ())
        })
    }

    // No row-order guard: this sets a whole-sheet background, not a
    // per-row object.
    fn insert_background_image(
        &self,
        py: Python<'_>,
        image_path: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let image = image_arg(image_path)?;
        self.with_sheet(py, |sheet| {
            sheet.insert_background_image(&image);
            Ok(())
        })
    }

    // ---- checkboxes, buttons, shapes ----

    #[pyo3(signature = (row, col, value, format=None))]
    fn insert_checkbox(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        value: bool,
        format: Option<&Format>,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            match format {
                Some(f) => sheet.insert_checkbox_with_format(row, col, value, &f.inner),
                None => sheet.insert_checkbox(row, col, value),
            }
            .map(|_| ())
        })
    }

    fn insert_button(&self, py: Python<'_>, row: u32, col: u16, button: &Button) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet.insert_button(row, col, &button.inner).map(|_| ())
        })
    }

    fn insert_button_with_offset(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        button: &Button,
        x_offset: u32,
        y_offset: u32,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet
                .insert_button_with_offset(row, col, &button.inner, x_offset, y_offset)
                .map(|_| ())
        })
    }

    // Only Textbox shapes are supported upstream -- see the Shape
    // pyclass below.
    fn insert_shape(&self, py: Python<'_>, row: u32, col: u16, shape: &Shape) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet.insert_shape(row, col, &shape.inner).map(|_| ())
        })
    }

    fn insert_shape_with_offset(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        shape: &Shape,
        x_offset: u32,
        y_offset: u32,
    ) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet
                .insert_shape_with_offset(row, col, &shape.inner, x_offset, y_offset)
                .map(|_| ())
        })
    }

    // ---- cell notes ----

    fn insert_note(&self, py: Python<'_>, row: u32, col: u16, note: &Note) -> PyResult<()> {
        self.check_row_order(row)?;
        self.with_sheet(py, |sheet| {
            sheet.insert_note(row, col, &note.inner).map(|_| ())
        })
    }

    fn show_all_notes(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.show_all_notes(enable);
            Ok(())
        })
    }

    fn set_default_note_author(&self, py: Python<'_>, name: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_default_note_author(name);
            Ok(())
        })
    }

    // ---- autofilter criteria ----
    // No row-order guard: this is column metadata, not a row write, and
    // upstream's own filter_column() already requires autofilter() to
    // have been called first (with a clear ParameterError if not).

    fn filter_column(
        &self,
        py: Python<'_>,
        col: u16,
        filter_condition: &FilterCondition,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .filter_column(col, &filter_condition.inner)
                .map(|_| ())
        })
    }

    // Sets the codename used to refer to this worksheet from VBA. Only
    // meaningful alongside Workbook.add_vba_project().
    fn set_vba_name(&self, py: Python<'_>, name: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_vba_name(name).map(|_| ()))
    }

    /// Fit every column to its contents. With `max_width` (in pixels) no
    /// column grows wider than that, which keeps a column of long free-text
    /// answers from stretching to Excel's 255-character maximum.
    #[pyo3(signature = (max_width=None))]
    fn autofit(&self, py: Python<'_>, max_width: Option<u32>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            if let Some(w) = max_width {
                sheet.set_autofit_max_width(w);
            }
            sheet.autofit();
            Ok(())
        })
    }

    /// Mark a column as auto-fitted at `width` (pixels) without measuring.
    fn set_column_autofit_width(&self, py: Python<'_>, col: u16, width: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_column_autofit_width(col, width).map(|_| ())
        })
    }

    /// Cached result shown for the formula at (row, col) by viewers that
    /// don't recalculate (previews, pandas/openpyxl reads). Excel itself
    /// recalculates on open. Call after write_formula() for that cell.
    fn set_formula_result(&self, py: Python<'_>, row: u32, col: u16, result: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_formula_result(row, col, result);
            Ok(())
        })
    }

    /// Cached result for every formula that has no explicit one. The
    /// default is "0".
    fn set_formula_result_default(&self, py: Python<'_>, result: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_formula_result_default(result);
            Ok(())
        })
    }

    /// Hide the sheet so that Excel's Unhide dialog doesn't list it either
    /// (only the VBA editor can unhide it).
    #[pyo3(signature = (enable=true))]
    fn set_very_hidden(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_very_hidden(enable);
            Ok(())
        })
    }

    /// Select the sheet in addition to the active one (grouped sheets).
    #[pyo3(signature = (enable=true))]
    fn set_selected(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_selected(enable);
            Ok(())
        })
    }

    /// Top-left visible cell of the scrolling pane for freeze panes.
    fn set_freeze_panes_top_cell(&self, py: Python<'_>, row: u32, col: u16) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_freeze_panes_top_cell(row, col).map(|_| ())
        })
    }

    fn set_default_row_height_pixels(&self, py: Python<'_>, height: u32) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_default_row_height_pixels(height);
            Ok(())
        })
    }

    fn set_column_range_width_pixels(
        &self,
        py: Python<'_>,
        first_col: u16,
        last_col: u16,
        width: u32,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .set_column_range_width_pixels(first_col, last_col, width)
                .map(|_| ())
        })
    }

    fn set_column_range_hidden(
        &self,
        py: Python<'_>,
        first_col: u16,
        last_col: u16,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .set_column_range_hidden(first_col, last_col)
                .map(|_| ())
        })
    }

    #[pyo3(signature = (enable=true))]
    fn set_zoom_to_fit(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.set_zoom_to_fit(enable);
            Ok(())
        })
    }

    /// Turn the autofilter's filtering off without removing the dropdowns.
    fn filter_automatic_off(&self, py: Python<'_>) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.filter_automatic_off();
            Ok(())
        })
    }

    #[pyo3(signature = (enable=true))]
    fn use_x14_extensions(&self, py: Python<'_>, enable: bool) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet.use_x14_extensions(enable);
            Ok(())
        })
    }

    fn set_name(&self, py: Python<'_>, name: &str) -> PyResult<()> {
        self.with_sheet(py, |sheet| sheet.set_name(name).map(|_| ()))
    }

    // Read-only, matching classic xlsxwriter's worksheet.name attribute
    // shape. Invalid names already raise immediately at add_worksheet()
    // time (see the comment there), so this always reflects the actual
    // applied name -- there's no separate "sanitized" name to reconcile.
    #[getter]
    fn name(&self, py: Python<'_>) -> PyResult<String> {
        self.with_sheet(py, |sheet| Ok(sheet.name()))
    }

    // Adds Excel's autofilter dropdown controls to the header row of a
    // range (first_row is typically the header row; data rows follow
    // below it). Does not itself hide/filter any rows -- that's a
    // display-time Excel feature, not something this writes into the
    // file -- it just adds the filter UI and the range it applies to.
    fn autofilter(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
    ) -> PyResult<()> {
        self.with_sheet(py, |sheet| {
            sheet
                .autofilter(first_row, first_col, last_row, last_col)
                .map(|_| ())
        })
    }

    // Adds an Excel worksheet table over first_row..=last_row,
    // first_col..=last_col. Expects the data in that range to already
    // have been written via write()/write_row()/write_records()/etc --
    // add_table() itself only adds the table structure (headers, total
    // row, banding, style), it doesn't write cell values.
    //
    // Deliberately NOT going through check_row_order()/
    // check_row_order_range() (the constant_memory row-order guard):
    // rust_xlsxwriter's own usage pattern for tables is to write data
    // first (advancing the row high-water mark past the table's rows),
    // *then* call add_table() over that already-written range --
    // meaning first_row here is routinely a row at or before ones
    // already written, which is correct and expected, not a backward
    // write. Applying the cell-write guard here would incorrectly
    // reject that normal usage.
    fn add_table(
        &self,
        py: Python<'_>,
        first_row: u32,
        first_col: u16,
        last_row: u32,
        last_col: u16,
        table: &Table,
    ) -> PyResult<()> {
        // add_table() writes real cells immediately, not only at save time:
        // upstream's implementation calls write_string_with_format() for each
        // header caption (worksheet.rs, add_table) and likewise for a total
        // row. It was therefore the one cell-writing method on this class
        // without a constant_memory row-order check, which left exactly the
        // silent-corruption path check_row_order() exists to close -- an
        // add_table() anchored above the current high-water mark would be
        // accepted here and quietly produce a damaged .xlsx.
        self.check_row_order_range(first_row, last_row)?;
        check_area_cost(
            py,
            "add_table()",
            u64::from(last_row.abs_diff(first_row)) + 1,
            u64::from(last_col.abs_diff(first_col)) + 1,
            55,
        )?;
        let t = table.inner.clone();
        self.with_sheet(py, |sheet| {
            sheet
                .add_table(first_row, first_col, last_row, last_col, &t)
                .map(|_| ())
        })
    }

    /// Add a pivot table anchored at (row, col). Excel builds the pivot
    /// from the source data on open; nothing is written to the cells here.
    fn add_pivot_table(
        &self,
        py: Python<'_>,
        row: u32,
        col: u16,
        pivot_table: &PivotTable,
    ) -> PyResult<()> {
        let t = pivot_table.inner.clone();
        self.with_sheet(py, |sheet| sheet.add_pivot_table(row, col, &t).map(|_| ()))
    }
}

// ============================================
// WORKBOOK CLASS
// ============================================
// subclass=true so the Python wrapper in python/rvgsrust_xlsxwriter/
// __init__.py (which extends this to add __enter__/__exit__ context
// manager support) can inherit from it. Without this flag PyO3
// generates an unsubclassable native type and the Python `class
// Workbook(_CoreWorkbook):` line raises TypeError at import time.
#[pyclass(subclass)]
struct Workbook {
    inner: RefCell<RustWorkbook>,
    // sheet_index (Worksheet.index -- 0-based creation order, confirmed
    // to match rust_xlsxwriter's own internal worksheets Vec position
    // 1:1, see add_worksheet() below) -> { row (0-based) -> the exact
    // f64 the caller passed to set_row_height() }. Populated only when
    // set_row_height() is actually called; empty otherwise, so the
    // patch step in close()/save_to_buffer() below is a true no-op
    // (skipped entirely) for the common case. See patch_row_heights()
    // for why this exists: upstream's own set_row_height() rounds the
    // point value to an integer pixel count for storage, so anything
    // that isn't already a multiple of 3 points comes back off by up
    // to 0.25pt -- confirmed via source trace, not fixable by calling
    // a different upstream method, since the imprecision is baked into
    // the storage layer (a u32 pixel count), not a conversion step.
    exact_row_heights: RefCell<HashMap<usize, HashMap<u32, f64>>>,
}

#[pymethods]
impl Workbook {
    #[new]
    fn new() -> Self {
        // ZIP64 on by default: without it any part over 4 GB (roughly 150M
        // cells on one sheet) fails at save time (issue #59).
        let mut inner = RustWorkbook::new();
        inner.use_zip_large_file(true);
        Workbook {
            inner: RefCell::new(inner),
            exact_row_heights: RefCell::new(HashMap::new()),
        }
    }

    // constant_memory=True routes to rust_xlsxwriter's
    // add_worksheet_with_constant_memory() instead of add_worksheet(),
    // streaming each row to a temp file as it's written instead of
    // buffering the whole sheet in memory. It comes with a hard
    // restriction, confirmed directly from rust_xlsxwriter 0.96's own
    // source (src/performance.rs's "Restrictions when using constant
    // memory mode" section): rows must be written in non-decreasing
    // order -- once you've written to row n, you can no longer write to
    // any row < n.
    //
    // IMPORTANT: violating that restriction does NOT raise a clean
    // error. Checked this directly too (worksheet.rs's check_dimensions
    // and store_string): the row-order check only affects internal
    // dimension-tracking bookkeeping, not whether the write is allowed
    // to proceed -- an out-of-order write on a constant_memory
    // worksheet silently continues rather than returning an XlsxError.
    // The underlying crate does not protect you here; the caller must
    // guarantee monotonic row order.
    //
    // write_records() and write_dataframe() both already write
    // strictly row-by-row in increasing order (see their
    // implementations below), so they're safe to use with
    // constant_memory=True. Plain write()/write_row()/write_column()/
    // merge_range() calls are NOT restricted from being called out of
    // order by anything in this binding layer -- doing so on a
    // constant_memory worksheet is the caller's responsibility to avoid.
    /// Begin a streaming save: workbook parts and every `streaming=True`
    /// worksheet are written to `writer` (any object with `write(bytes)`,
    /// such as an open binary file or an HTTP response) while the data is
    /// being added. Call it before adding streaming worksheets, then
    /// `save_to_writer_finish()`. use_zip_large_file() and add_vba_project()
    /// must come first; close()/save_to_buffer() can't be used afterwards.
    fn save_to_writer_start(&self, writer: &Bound<'_, PyAny>) -> PyResult<()> {
        if !writer.hasattr("write")? {
            return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                "save_to_writer_start() needs an object with a write(bytes) method",
            ));
        }
        let sink = PyWriter {
            target: writer.clone().unbind(),
        };
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .save_to_writer_start(sink)
            .map_err(xlsx_err_to_pyerr)
    }

    /// Finish a streaming save: writes the remaining worksheets and the
    /// zip directory, then the writer holds a complete .xlsx.
    fn save_to_writer_finish(&self, py: Python<'_>) -> PyResult<()> {
        let mut wb = self
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        guard(|| {
            let _ = py;
            wb.save_to_writer_finish().map_err(xlsx_err_to_pyerr)
        })
    }

    #[pyo3(signature = (name=None, constant_memory=false, low_memory=false, streaming=false))]
    fn add_worksheet(
        slf: Py<Self>,
        py: Python<'_>,
        name: Option<&str>,
        constant_memory: bool,
        low_memory: bool,
        streaming: bool,
    ) -> PyResult<Py<Worksheet>> {
        if constant_memory && (low_memory || streaming) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "constant_memory is an alternative to low_memory and streaming; \
                 low_memory + streaming together is the one allowed combination",
            ));
        }
        // Low-memory worksheets share constant memory's restrictions (rows
        // written in order, no later edits to flushed rows), so they get
        // the same row-order guard.
        let row_by_row = constant_memory || low_memory || streaming;
        let index = {
            let wb_ref = slf.borrow(py);
            let mut wb = wb_ref
                .inner
                .try_borrow_mut()
                .map_err(|_| reentrant_workbook_err())?;

            // Validate the name BEFORE touching the workbook.
            //
            // set_name() runs exactly this validator internally
            // (utility::validate_sheetname, reached via the public
            // check_sheet_name wrapper), so the accepted/rejected set and the
            // resulting XlsxError variant are unchanged. What changes is the
            // ordering: previously the worksheet was appended first and
            // set_name()'s error propagated afterwards, which left an
            // unnamed worksheet in the workbook while the index counter had
            // not advanced. The next add_worksheet() then handed back an
            // index pointing at that orphan, so every subsequent write went
            // to the wrong sheet -- silently, and the intended sheet saved
            // empty. Validating first means a rejected name mutates nothing.
            if let Some(n) = name {
                rust_xlsxwriter::utility::check_sheet_name(n).map_err(xlsx_err_to_pyerr)?;
            }

            // Take the index from the workbook's own worksheet vector rather
            // than a counter maintained alongside it. The two cannot drift if
            // there is only one of them; the drift was the bug above.
            let idx = wb.worksheets().len();

            let sheet = if constant_memory {
                // Fallible since rust_xlsxwriter 0.100: the temp file is now
                // created here, so an unwritable temp dir is a clean error.
                wb.add_worksheet_with_constant_memory()
                    .map_err(xlsx_err_to_pyerr)?
            } else if streaming && low_memory {
                wb.add_worksheet_with_low_memory_streaming()
                    .map_err(xlsx_err_to_pyerr)?
            } else if streaming {
                wb.add_worksheet_with_streaming()
                    .map_err(xlsx_err_to_pyerr)?
            } else if low_memory {
                wb.add_worksheet_with_low_memory()
                    .map_err(xlsx_err_to_pyerr)?
            } else {
                wb.add_worksheet()
            };
            // Pre-validated above, so this cannot fail on name grounds; the
            // mapping is kept rather than unwrapped so a future upstream
            // validation change surfaces as an exception, not a panic.
            if let Some(n) = name {
                sheet.set_name(n).map_err(xlsx_err_to_pyerr)?;
            }
            idx
        };
        Py::new(
            py,
            Worksheet {
                workbook: slf.clone_ref(py),
                index,
                constant_memory: row_by_row,
                min_allowed_row: Cell::new(0),
                nonfinite: Cell::new(0),
            },
        )
    }

    // A chartsheet is a worksheet consisting of only a single chart --
    // upstream returns the same &mut Worksheet type from add_chartsheet()
    // as from add_worksheet() (internally flagged via
    // Worksheet::new_chartsheet()), so this wraps the same way as
    // add_worksheet() above: no separate pyclass, and every Worksheet
    // method (insert_chart, set_name, protect, etc.) already works on it.
    // Auto-named "Chart1", "Chart2", ... -- rename with set_name()
    // afterwards.
    fn add_chartsheet(slf: Py<Self>, py: Python<'_>) -> PyResult<Py<Worksheet>> {
        let index = {
            let wb_ref = slf.borrow(py);
            let mut wb = wb_ref
                .inner
                .try_borrow_mut()
                .map_err(|_| reentrant_workbook_err())?;
            let idx = wb.worksheets().len();
            wb.add_chartsheet();
            idx
        };
        Py::new(
            py,
            Worksheet {
                workbook: slf.clone_ref(py),
                index,
                constant_memory: false,
                min_allowed_row: Cell::new(0),
                nonfinite: Cell::new(0),
            },
        )
    }

    fn add_format(&self, py: Python<'_>) -> PyResult<Py<Format>> {
        Py::new(py, Format::new())
    }

    // `py` is injected by pyo3 and is not part of the Python-visible
    // signature, so this remains `wb.close(path)` from Python.
    //
    // Routes through save_to_buffer() internally rather than calling
    // rust_xlsxwriter's own save(path) directly, so the row-height
    // patch below (see patch_row_heights()) can run on the bytes
    // before anything reaches disk -- confirmed save()/save_to_buffer()
    // are otherwise equivalent (both just call the same internal
    // save_internal(), writing to a File vs an in-memory Cursor
    // respectively), so this changes nothing about the unpatched
    // output, only adds the patch step and moves the disk write to
    // after it.
    fn close(&self, py: Python<'_>, path: &str) -> PyResult<()> {
        let mut guard = self
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;

        // save_to_buffer() is the single longest operation in the library
        // -- it serialises every worksheet and deflates the whole archive
        // -- and it touches no Python objects at all. Holding the GIL
        // across it stalls every other thread in the process for the
        // entire duration, which for a large workbook is seconds.
        //
        // Soundness of releasing it here:
        //  - Ungil is satisfied via Send (pyo3 0.22 marker.rs: `unsafe impl<T:
        //    Send> Ungil for T`). rust_xlsxwriter's types contain no Rc,
        //    RefCell, Cell or raw pointers anywhere in the crate, so Workbook
        //    is auto-Send and `&mut Workbook` is Send with it.
        //  - The RefMut guard is held across the release, which keeps this the
        //    only live mutable borrow. Another thread that acquires the GIL and
        //    calls into the same Workbook hits try_borrow_mut() and gets the
        //    RuntimeError above rather than a second &mut.
        //  - RefCell's borrow flag is not atomic, but every access to it still
        //    happens under the GIL: the guard is created before the release and
        //    dropped after the re-acquire. Nothing touches the flag while the
        //    GIL is released.
        //
        // The row-height patch below runs after allow_threads returns
        // (GIL held) rather than inside it -- it constructs PyErr on
        // its error paths, which needs the GIL, and it's a small
        // string-level patch over already-serialised XML, not the
        // heavy serialise-and-deflate work above, so the GIL-hold cost
        // here is minor even in the row-height-patching case (which is
        // itself the uncommon path -- the empty-table case doesn't even
        // open the file as a zip).
        let workbook: &mut RustWorkbook = &mut guard;
        let buf: Vec<u8> = py
            .allow_threads(move || {
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| workbook.save_to_buffer()))
            })
            .map_err(panic_to_pyerr)?
            .map_err(xlsx_err_to_pyerr)?;
        let buf = patch_row_heights(buf, &self.exact_row_heights.borrow())?;
        std::fs::write(path, buf).map_err(|e| {
            PyErr::new::<pyo3::exceptions::PyOSError, _>(format!("failed to write '{path}': {e}"))
        })?;
        Ok(())
    }

    // Same operation as close(), same cost, same GIL-release rationale
    // (see the comment on close() above) -- this only differs in where
    // the bytes end up. Returning Vec<u8> instead of writing a path is
    // what a web service needs (respond with the bytes directly, no
    // temp-file round trip), and it's also how you'd get the file into
    // an in-memory zip or a streamed HTTP response.
    //
    // rust_xlsxwriter's save_to_buffer() takes &mut self and does not
    // consume the workbook, so in principle it could be called more than
    // once, or interleaved with close() -- this binding doesn't add any
    // restriction against that. Whether that produces something useful
    // (rather than just wasted work) is between the caller and
    // rust_xlsxwriter, not something this layer polices.
    fn save_to_buffer(&self, py: Python<'_>) -> PyResult<Py<PyBytes>> {
        let mut guard = self
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        let workbook: &mut RustWorkbook = &mut guard;
        let buf: Vec<u8> = py
            .allow_threads(move || {
                std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| workbook.save_to_buffer()))
            })
            .map_err(panic_to_pyerr)?
            .map_err(xlsx_err_to_pyerr)?;
        let buf = patch_row_heights(buf, &self.exact_row_heights.borrow())?;
        Ok(PyBytes::new_bound(py, &buf).unbind())
    }

    // Defines a named range/formula usable in Excel formulas and the
    // Name Box. `name` can be a plain name for a workbook-global
    // definition ("MyRange"), or "SheetName!Name" for a name scoped to
    // one worksheet (matches rust_xlsxwriter's own convention for
    // distinguishing the two -- see its define_name() docs). `formula`
    // is the range/formula the name refers to, e.g. "Sheet1!$A$1:$A$10".
    fn define_name(&self, name: &str, formula: &str) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .define_name(name, formula)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    // Must be called before add_worksheet() -- rejects otherwise with
    // upstream's own DefaultFormatError, matching set_default_format()'s
    // own requirement below.
    fn use_excel_2023_theme(&self) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .use_excel_2023_theme()
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    // path can be an Excel .thmx/.xlsx file, or a bare theme1.xml
    // extracted from one. Must be called before add_worksheet(); pair
    // with set_default_format() to match the theme's font, per
    // upstream's own doc note.
    fn use_custom_theme(&self, path: &str) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .use_custom_theme(path)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    // Must be called before add_worksheet() -- rejects with
    // DefaultFormatError otherwise, since the default format is shared
    // with worksheets as they're created.
    fn set_default_format(&self, format: &Format, row_height: u32, col_width: u32) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_default_format(&format.inner, row_height, col_width)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    // Embeds an existing VBA project (.bin, extracted from an
    // xlsm/xlsm-enabled file) so the output can be saved as .xlsm.
    // add_vba_project_with_signature() (code-signed macros) isn't
    // exposed -- a reasonable line to draw for a Low-priority item.
    /// Embed a VBA project (.bin). With `signature`, also embed the
    /// project's digital signature (.bin) so signed macros stay signed.
    #[pyo3(signature = (path, signature=None))]
    fn add_vba_project(&self, path: &str, signature: Option<&str>) -> PyResult<()> {
        let mut wb = self
            .inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?;
        match signature {
            Some(sig) => wb.add_vba_project_with_signature(path, sig),
            None => wb.add_vba_project(path),
        }
        .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    fn set_vba_name(&self, name: &str) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_vba_name(name)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    fn read_only_recommended(&self) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .read_only_recommended();
        Ok(())
    }

    fn set_tempdir(&self, path: &str) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_tempdir(path)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// Zip compression level, 1 (fastest) to 9 (smallest). Default is 6.
    fn set_zip_compression_level(&self, level: u8) -> PyResult<()> {
        if !(1..=9).contains(&level) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "zip compression level {level} outside range: 1 <= level <= 9"
            )));
        }
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_zip_compression_level(level);
        Ok(())
    }

    /// Formula calculation mode: "automatic" (default), "manual" or "partial".
    fn set_calculation_mode(&self, mode: &str) -> PyResult<()> {
        use rust_xlsxwriter::CalculationMode as M;
        let m = match mode.to_ascii_lowercase().as_str() {
            "automatic" => M::Automatic,
            "manual" => M::Manual,
            "partial" => M::Partial,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "unknown calculation mode '{mode}': expected 'automatic', 'manual' or 'partial'"
                )))
            }
        };
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_calculation_mode(m);
        Ok(())
    }

    /// Ratio (0-100) of the window width given to the sheet tabs versus the
    /// horizontal scroll bar.
    fn set_tab_ratio(&self, ratio: u8) -> PyResult<()> {
        if ratio > 100 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "tab ratio {ratio} outside range: 0 <= ratio <= 100"
            )));
        }
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_tab_ratio(ratio);
        Ok(())
    }

    /// Embed a custom ribbon UI (customUI XML) file in the workbook.
    fn add_custom_ui(&self, path: &str) -> PyResult<()> {
        if !std::path::Path::new(path).exists() {
            return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(format!(
                "file not found: '{path}'"
            )));
        }
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .add_custom_ui(path)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    fn use_zip_large_file(&self, enable: bool) -> PyResult<()> {
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .use_zip_large_file(enable);
        Ok(())
    }

    /// Document properties. `creation_datetime` is a Python datetime/date;
    /// `custom` maps names to str, int, float, bool or datetime values.
    #[pyo3(signature = (title=None, author=None, subject=None, keywords=None, comments=None,
                        manager=None, company=None, category=None, status=None,
                        hyperlink_base=None, creation_datetime=None, custom=None))]
    #[allow(clippy::too_many_arguments)]
    fn set_properties(
        &self,
        title: Option<&str>,
        author: Option<&str>,
        subject: Option<&str>,
        keywords: Option<&str>,
        comments: Option<&str>,
        manager: Option<&str>,
        company: Option<&str>,
        category: Option<&str>,
        status: Option<&str>,
        hyperlink_base: Option<&str>,
        creation_datetime: Option<&Bound<'_, PyAny>>,
        custom: Option<&Bound<'_, pyo3::types::PyDict>>,
    ) -> PyResult<()> {
        let mut props = rust_xlsxwriter::DocProperties::new();
        if let Some(v) = title {
            props = props.set_title(v);
        }
        if let Some(v) = author {
            props = props.set_author(v);
        }
        if let Some(v) = subject {
            props = props.set_subject(v);
        }
        if let Some(v) = keywords {
            props = props.set_keywords(v);
        }
        if let Some(v) = comments {
            props = props.set_comment(v);
        }
        if let Some(v) = manager {
            props = props.set_manager(v);
        }
        if let Some(v) = company {
            props = props.set_company(v);
        }
        if let Some(v) = category {
            props = props.set_category(v);
        }
        if let Some(v) = status {
            props = props.set_status(v);
        }
        if let Some(v) = hyperlink_base {
            props = props.set_hyperlink_base(v);
        }
        if let Some(v) = creation_datetime {
            props = props.set_creation_datetime(&doc_datetime(v)?);
        }
        if let Some(d) = custom {
            for (k, v) in d.iter() {
                let name: String = k.extract().map_err(|_| {
                    PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                        "custom property names must be strings",
                    )
                })?;
                if v.is_instance_of::<pyo3::types::PyBool>() {
                    props = props.set_custom_property(name, v.extract::<bool>()?);
                } else if v.is_instance_of::<pyo3::types::PyInt>() {
                    let n: i32 = v.extract().map_err(|_| {
                        PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                            "custom property '{name}': integers must fit in 32 bits; use a float or str"
                        ))
                    })?;
                    props = props.set_custom_property(name, n);
                } else if v.is_instance_of::<pyo3::types::PyFloat>() {
                    props = props.set_custom_property(name, v.extract::<f64>()?);
                } else if v.is_instance_of::<pyo3::types::PyString>() {
                    props = props.set_custom_property(name, v.extract::<String>()?);
                } else if v.hasattr("toordinal")? {
                    props = props.set_custom_property(name, &doc_datetime(&v)?);
                } else {
                    return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                        "custom property '{name}': unsupported type {}; use str, int, float, bool or datetime",
                        v.get_type().name()?
                    )));
                }
            }
        }
        self.inner
            .try_borrow_mut()
            .map_err(|_| reentrant_workbook_err())?
            .set_properties(&props);
        Ok(())
    }
}

fn doc_datetime(value: &Bound<'_, PyAny>) -> PyResult<ExcelDateTime> {
    // Built from calendar fields: ExcelDateTime::from_serial_datetime()
    // carries no year/month/day, which the document-property writers need
    // (a serial-based value was written as "0-00-00T00:00:00Z").
    if !value.hasattr("toordinal")? {
        return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "expected a datetime.date or datetime.datetime",
        ));
    }
    let year: u16 = value.getattr("year")?.extract()?;
    let month: u8 = value.getattr("month")?.extract()?;
    let day: u8 = value.getattr("day")?.extract()?;
    let date = ExcelDateTime::from_ymd(year, month, day).map_err(xlsx_err_to_pyerr)?;
    if value.hasattr("hour")? {
        let hour: u16 = value.getattr("hour")?.extract()?;
        let minute: u8 = value.getattr("minute")?.extract()?;
        let second: u8 = value.getattr("second")?.extract()?;
        return date
            .and_hms(hour, minute, second)
            .map_err(xlsx_err_to_pyerr);
    }
    Ok(date)
}

// ============================================
// MODULE INITIALIZATION
// ============================================
// ============================================
// DATA VALIDATION
// ============================================
// Deliberately smaller than upstream's full surface for this first cut:
// implemented are whole-number/decimal-number/text-length range rules,
// string dropdown lists, a cell-range-reference dropdown, a custom
// formula rule, "allow any value", and every input/error-message and
// behaviour setting. NOT implemented, and left for a follow-up:
// allow_date()/allow_time() (need an ExcelDateTime construction path
// from a Python date/time, not just a numeric/string value like
// everything else here) and the allow_*_formula() variants that compare
// against a cell reference instead of a literal (whole_number/
// decimal_number/text_length/date/time each have one). Dropdown lists --
// the single most-requested feature this closes -- don't depend on
// either, so shipping without them is a reasonable line to draw rather
// than blocking the whole feature on the date/time plumbing.
// -----------------------------------------------------------------------
// ProtectionOptions
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ProtectionOptions {
    inner: rust_xlsxwriter::ProtectionOptions,
}

#[pymethods]
impl ProtectionOptions {
    // Defaults match upstream's own ProtectionOptions::new() exactly:
    // selecting cells stays allowed and chart/chartsheet contents stay
    // editable by default; everything else defaults to protected/off.
    #[new]
    #[pyo3(signature = (
        select_locked_cells=true,
        select_unlocked_cells=true,
        format_cells=false,
        format_columns=false,
        format_rows=false,
        insert_columns=false,
        insert_rows=false,
        insert_links=false,
        delete_columns=false,
        delete_rows=false,
        sort=false,
        use_autofilter=false,
        use_pivot_tables=false,
        edit_scenarios=false,
        edit_objects=false,
        contents=true,
    ))]
    fn new(
        select_locked_cells: bool,
        select_unlocked_cells: bool,
        format_cells: bool,
        format_columns: bool,
        format_rows: bool,
        insert_columns: bool,
        insert_rows: bool,
        insert_links: bool,
        delete_columns: bool,
        delete_rows: bool,
        sort: bool,
        use_autofilter: bool,
        use_pivot_tables: bool,
        edit_scenarios: bool,
        edit_objects: bool,
        contents: bool,
    ) -> Self {
        ProtectionOptions {
            inner: rust_xlsxwriter::ProtectionOptions {
                select_locked_cells,
                select_unlocked_cells,
                format_cells,
                format_columns,
                format_rows,
                insert_columns,
                insert_rows,
                insert_links,
                delete_columns,
                delete_rows,
                sort,
                use_autofilter,
                use_pivot_tables,
                edit_scenarios,
                edit_objects,
                contents,
            },
        }
    }
}

// -----------------------------------------------------------------------
// Button
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct Button {
    inner: rust_xlsxwriter::Button,
}

#[pymethods]
impl Button {
    #[new]
    fn new() -> Self {
        Button {
            inner: rust_xlsxwriter::Button::new(),
        }
    }

    // Upstream default caption is "Button 1", "Button 2" etc; caption
    // over 255 characters is silently ignored by upstream (eprintln!,
    // no error), not rejected here either.
    fn set_caption(&mut self, caption: &str) {
        self.inner = self.inner.clone().set_caption(caption);
    }

    fn set_macro(&mut self, name: &str) {
        self.inner = self.inner.clone().set_macro(name);
    }

    fn set_width(&mut self, width: u32) {
        self.inner = self.inner.clone().set_width(width);
    }

    fn set_height(&mut self, height: u32) {
        self.inner = self.inner.clone().set_height(height);
    }

    fn set_alt_text(&mut self, alt_text: &str) {
        self.inner = self.inner.clone().set_alt_text(alt_text);
    }

    fn set_object_movement(&mut self, option: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_object_movement(parse_object_movement(option)?);
        Ok(())
    }
}

// -----------------------------------------------------------------------
// Shape
// -----------------------------------------------------------------------
// Only the Textbox shape type exists upstream (rust_xlsxwriter implements no
// other Excel shape types). The whole of its API is exposed: text, size,
// alt text, font (ShapeFont), line/fill (ShapeFormat, including pattern and
// gradient fills), text alignment/direction (ShapeText), url, text link and
// object movement.

#[pyclass]
#[derive(Clone)]
struct Shape {
    inner: rust_xlsxwriter::Shape,
}

#[pymethods]
impl Shape {
    #[staticmethod]
    fn textbox() -> Self {
        Shape {
            inner: rust_xlsxwriter::Shape::textbox(),
        }
    }

    fn set_text(&mut self, text: &str) {
        self.inner = self.inner.clone().set_text(text);
    }

    fn set_width(&mut self, width: u32) {
        self.inner = self.inner.clone().set_width(width);
    }

    fn set_height(&mut self, height: u32) {
        self.inner = self.inner.clone().set_height(height);
    }

    fn set_alt_text(&mut self, alt_text: &str) {
        self.inner = self.inner.clone().set_alt_text(alt_text);
    }

    fn set_font(&mut self, font: &ShapeFont) {
        self.inner = self.inner.clone().set_font(&font.inner);
    }

    /// Line and fill of the textbox (see ShapeFormat).
    fn set_format(&mut self, format: &ShapeFormat) {
        self.inner = self.inner.clone().set_format(&format.inner);
    }

    /// Text alignment and direction inside the textbox.
    fn set_text_options(&mut self, text_options: &ShapeText) {
        self.inner = self.inner.clone().set_text_options(&text_options.inner);
    }

    /// Make the textbox a hyperlink (URL, `internal:Sheet1!A1`, `external:`).
    fn set_url(&mut self, url: &str) -> PyResult<()> {
        self.inner = self.inner.clone().set_url(url).map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// Link the textbox text to a cell, e.g. "=Sheet1!$A$1".
    fn set_text_link(&mut self, cell: &str) {
        self.inner = self.inner.clone().set_text_link(cell);
    }

    /// move_and_size_with_cells, move_but_dont_size_with_cells,
    /// dont_move_or_size_with_cells or move_and_size_with_cells_after.
    fn set_object_movement(&mut self, option: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_object_movement(parse_object_movement(option)?);
        Ok(())
    }
}

// -----------------------------------------------------------------------
// Shape (textbox) styling: ShapeFont, ShapeText, ShapeFormat, gradients
// -----------------------------------------------------------------------

fn parse_shape_dash(name: &str) -> PyResult<rust_xlsxwriter::ShapeLineDashType> {
    use rust_xlsxwriter::ShapeLineDashType as E;
    match name.to_ascii_lowercase().as_str() {
        "solid" => Ok(E::Solid),
        "round_dot" => Ok(E::RoundDot),
        "square_dot" => Ok(E::SquareDot),
        "dash" => Ok(E::Dash),
        "dash_dot" => Ok(E::DashDot),
        "long_dash" => Ok(E::LongDash),
        "long_dash_dot" => Ok(E::LongDashDot),
        "long_dash_dot_dot" => Ok(E::LongDashDotDot),
        other => Err(cf_type_err("shape line dash type", other, "solid, round_dot, square_dot, dash, dash_dot, long_dash, long_dash_dot, long_dash_dot_dot")),
    }
}
fn parse_shape_pattern(name: &str) -> PyResult<rust_xlsxwriter::ShapePatternFillType> {
    use rust_xlsxwriter::ShapePatternFillType as E;
    match name.to_ascii_lowercase().as_str() {
        "dotted5_percent" => Ok(E::Dotted5Percent),
        "dotted10_percent" => Ok(E::Dotted10Percent),
        "dotted20_percent" => Ok(E::Dotted20Percent),
        "dotted25_percent" => Ok(E::Dotted25Percent),
        "dotted30_percent" => Ok(E::Dotted30Percent),
        "dotted40_percent" => Ok(E::Dotted40Percent),
        "dotted50_percent" => Ok(E::Dotted50Percent),
        "dotted60_percent" => Ok(E::Dotted60Percent),
        "dotted70_percent" => Ok(E::Dotted70Percent),
        "dotted75_percent" => Ok(E::Dotted75Percent),
        "dotted80_percent" => Ok(E::Dotted80Percent),
        "dotted90_percent" => Ok(E::Dotted90Percent),
        "diagonal_stripes_light_downwards" => Ok(E::DiagonalStripesLightDownwards),
        "diagonal_stripes_light_upwards" => Ok(E::DiagonalStripesLightUpwards),
        "diagonal_stripes_dark_downwards" => Ok(E::DiagonalStripesDarkDownwards),
        "diagonal_stripes_dark_upwards" => Ok(E::DiagonalStripesDarkUpwards),
        "diagonal_stripes_wide_downwards" => Ok(E::DiagonalStripesWideDownwards),
        "diagonal_stripes_wide_upwards" => Ok(E::DiagonalStripesWideUpwards),
        "vertical_stripes_light" => Ok(E::VerticalStripesLight),
        "horizontal_stripes_light" => Ok(E::HorizontalStripesLight),
        "vertical_stripes_narrow" => Ok(E::VerticalStripesNarrow),
        "horizontal_stripes_narrow" => Ok(E::HorizontalStripesNarrow),
        "vertical_stripes_dark" => Ok(E::VerticalStripesDark),
        "horizontal_stripes_dark" => Ok(E::HorizontalStripesDark),
        "stripes_backslashes" => Ok(E::StripesBackslashes),
        "stripes_forward_slashes" => Ok(E::StripesForwardSlashes),
        "horizontal_stripes_alternating" => Ok(E::HorizontalStripesAlternating),
        "vertical_stripes_alternating" => Ok(E::VerticalStripesAlternating),
        "small_confetti" => Ok(E::SmallConfetti),
        "large_confetti" => Ok(E::LargeConfetti),
        "zigzag" => Ok(E::Zigzag),
        "wave" => Ok(E::Wave),
        "diagonal_brick" => Ok(E::DiagonalBrick),
        "horizontal_brick" => Ok(E::HorizontalBrick),
        "weave" => Ok(E::Weave),
        "plaid" => Ok(E::Plaid),
        "divot" => Ok(E::Divot),
        "dotted_grid" => Ok(E::DottedGrid),
        "dotted_diamond" => Ok(E::DottedDiamond),
        "shingle" => Ok(E::Shingle),
        "trellis" => Ok(E::Trellis),
        "sphere" => Ok(E::Sphere),
        "small_grid" => Ok(E::SmallGrid),
        "large_grid" => Ok(E::LargeGrid),
        "small_checkerboard" => Ok(E::SmallCheckerboard),
        "large_checkerboard" => Ok(E::LargeCheckerboard),
        "outlined_diamond_grid" => Ok(E::OutlinedDiamondGrid),
        "solid_diamond_grid" => Ok(E::SolidDiamondGrid),
        other => Err(cf_type_err("shape pattern fill type", other, "dotted5_percent, dotted10_percent, dotted20_percent, dotted25_percent, dotted30_percent, dotted40_percent, dotted50_percent, dotted60_percent, dotted70_percent, dotted75_percent, dotted80_percent, dotted90_percent, diagonal_stripes_light_downwards, diagonal_stripes_light_upwards, diagonal_stripes_dark_downwards, diagonal_stripes_dark_upwards, diagonal_stripes_wide_downwards, diagonal_stripes_wide_upwards, vertical_stripes_light, horizontal_stripes_light, vertical_stripes_narrow, horizontal_stripes_narrow, vertical_stripes_dark, horizontal_stripes_dark, stripes_backslashes, stripes_forward_slashes, horizontal_stripes_alternating, vertical_stripes_alternating, small_confetti, large_confetti, zigzag, wave, diagonal_brick, horizontal_brick, weave, plaid, divot, dotted_grid, dotted_diamond, shingle, trellis, sphere, small_grid, large_grid, small_checkerboard, large_checkerboard, outlined_diamond_grid, solid_diamond_grid")),
    }
}
fn parse_shape_halign(name: &str) -> PyResult<rust_xlsxwriter::ShapeTextHorizontalAlignment> {
    use rust_xlsxwriter::ShapeTextHorizontalAlignment as E;
    match name.to_ascii_lowercase().as_str() {
        "default" => Ok(E::Default),
        "left" => Ok(E::Left),
        "center" => Ok(E::Center),
        "right" => Ok(E::Right),
        other => Err(cf_type_err(
            "shape text horizontal alignment",
            other,
            "default, left, center, right",
        )),
    }
}
fn parse_shape_valign(name: &str) -> PyResult<rust_xlsxwriter::ShapeTextVerticalAlignment> {
    use rust_xlsxwriter::ShapeTextVerticalAlignment as E;
    match name.to_ascii_lowercase().as_str() {
        "top" => Ok(E::Top),
        "middle" => Ok(E::Middle),
        "bottom" => Ok(E::Bottom),
        "top_centered" => Ok(E::TopCentered),
        "middle_centered" => Ok(E::MiddleCentered),
        "bottom_centered" => Ok(E::BottomCentered),
        other => Err(cf_type_err(
            "shape text vertical alignment",
            other,
            "top, middle, bottom, top_centered, middle_centered, bottom_centered",
        )),
    }
}
fn parse_shape_direction(name: &str) -> PyResult<rust_xlsxwriter::ShapeTextDirection> {
    use rust_xlsxwriter::ShapeTextDirection as E;
    match name.to_ascii_lowercase().as_str() {
        "horizontal" => Ok(E::Horizontal),
        "rotate270" => Ok(E::Rotate270),
        "rotate90" => Ok(E::Rotate90),
        "rotate90_east_asian" => Ok(E::Rotate90EastAsian),
        "stacked" => Ok(E::Stacked),
        other => Err(cf_type_err(
            "shape text direction",
            other,
            "horizontal, rotate270, rotate90, rotate90_east_asian, stacked",
        )),
    }
}
fn parse_shape_gradient_type(name: &str) -> PyResult<rust_xlsxwriter::ShapeGradientFillType> {
    use rust_xlsxwriter::ShapeGradientFillType as E;
    match name.to_ascii_lowercase().as_str() {
        "linear" => Ok(E::Linear),
        "radial" => Ok(E::Radial),
        "rectangular" => Ok(E::Rectangular),
        "path" => Ok(E::Path),
        other => Err(cf_type_err(
            "shape gradient fill type",
            other,
            "linear, radial, rectangular, path",
        )),
    }
}

#[pyclass]
#[derive(Clone)]
struct ShapeFont {
    inner: rust_xlsxwriter::ShapeFont,
}

#[pymethods]
impl ShapeFont {
    #[new]
    fn py_new() -> Self {
        ShapeFont {
            inner: rust_xlsxwriter::ShapeFont::new(),
        }
    }
    fn set_bold(&mut self) {
        self.inner = self.inner.clone().set_bold();
    }
    fn unset_bold(&mut self) {
        self.inner = self.inner.clone().unset_bold();
    }
    fn set_italic(&mut self) {
        self.inner = self.inner.clone().set_italic();
    }
    fn set_underline(&mut self) {
        self.inner = self.inner.clone().set_underline();
    }
    fn set_strikethrough(&mut self) {
        self.inner = self.inner.clone().set_strikethrough();
    }
    fn set_color(&mut self, color: &str) -> PyResult<()> {
        self.inner = self.inner.clone().set_color(parse_color(color)?);
        Ok(())
    }
    fn set_name(&mut self, name: &str) {
        self.inner = self.inner.clone().set_name(name);
    }
    fn set_size(&mut self, size: f64) {
        self.inner = self.inner.clone().set_size(size);
    }
    fn set_right_to_left(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_right_to_left(enable);
    }
    fn set_pitch_family(&mut self, family: u8) {
        self.inner = self.inner.clone().set_pitch_family(family);
    }
    fn set_character_set(&mut self, character_set: u8) {
        self.inner = self.inner.clone().set_character_set(character_set);
    }
}

#[pyclass]
#[derive(Clone)]
struct ShapeText {
    inner: rust_xlsxwriter::ShapeText,
}

#[pymethods]
impl ShapeText {
    #[new]
    fn py_new() -> Self {
        ShapeText {
            inner: rust_xlsxwriter::ShapeText::new(),
        }
    }
    /// default, left, center or right.
    fn set_horizontal_alignment(&mut self, alignment: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_horizontal_alignment(parse_shape_halign(alignment)?);
        Ok(())
    }
    /// top, middle, bottom, top_centered, middle_centered or bottom_centered.
    fn set_vertical_alignment(&mut self, alignment: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_vertical_alignment(parse_shape_valign(alignment)?);
        Ok(())
    }
    /// horizontal, rotate270, rotate90, rotate90_east_asian or stacked.
    fn set_direction(&mut self, direction: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_direction(parse_shape_direction(direction)?);
        Ok(())
    }
}

#[pyclass]
#[derive(Clone)]
struct ShapeGradientStop {
    inner: rust_xlsxwriter::ShapeGradientStop,
}

#[pymethods]
impl ShapeGradientStop {
    /// position is 0-100 (percent along the gradient).
    #[new]
    fn py_new(color: &str, position: u8) -> PyResult<Self> {
        Ok(ShapeGradientStop {
            inner: rust_xlsxwriter::ShapeGradientStop::new(parse_color(color)?, position),
        })
    }
}

#[pyclass]
#[derive(Clone)]
struct ShapeGradientFill {
    inner: rust_xlsxwriter::ShapeGradientFill,
}

#[pymethods]
impl ShapeGradientFill {
    #[new]
    fn py_new() -> Self {
        ShapeGradientFill {
            inner: rust_xlsxwriter::ShapeGradientFill::new(),
        }
    }
    /// Between 2 and 10 stops (upstream ignores other counts).
    fn set_gradient_stops(
        &mut self,
        py: Python<'_>,
        stops: Vec<Py<ShapeGradientStop>>,
    ) -> PyResult<()> {
        if !(2..=10).contains(&stops.len()) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "a gradient needs 2 to 10 stops, got {}",
                stops.len()
            )));
        }
        let owned: Vec<_> = stops.iter().map(|s| s.borrow(py).inner.clone()).collect();
        self.inner = self.inner.clone().set_gradient_stops(&owned);
        Ok(())
    }
    /// linear (default), radial, rectangular or path.
    fn set_type(&mut self, gradient_type: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_type(parse_shape_gradient_type(gradient_type)?);
        Ok(())
    }
    /// Degrees, 0-359; only meaningful for the linear type.
    fn set_angle(&mut self, angle: u16) -> PyResult<()> {
        if angle > 359 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "gradient angle {angle} outside range: 0 <= angle <= 359"
            )));
        }
        self.inner = self.inner.clone().set_angle(angle);
        Ok(())
    }
}

#[pyclass]
#[derive(Clone)]
struct ShapeFormat {
    inner: rust_xlsxwriter::ShapeFormat,
    line: rust_xlsxwriter::ShapeLine,
    solid: rust_xlsxwriter::ShapeSolidFill,
}

impl ShapeFormat {
    fn apply_line(&mut self) {
        self.inner = self.inner.clone().set_line(&self.line);
    }
    fn apply_solid(&mut self) {
        self.inner = self.inner.clone().set_solid_fill(&self.solid);
    }
}

#[pymethods]
impl ShapeFormat {
    #[new]
    fn py_new() -> Self {
        ShapeFormat {
            inner: rust_xlsxwriter::ShapeFormat::new(),
            line: rust_xlsxwriter::ShapeLine::new(),
            solid: rust_xlsxwriter::ShapeSolidFill::new(),
        }
    }
    fn set_line_color(&mut self, color: &str) -> PyResult<()> {
        self.line = self.line.clone().set_color(parse_color(color)?);
        self.apply_line();
        Ok(())
    }
    fn set_line_width(&mut self, width: f64) {
        self.line = self.line.clone().set_width(width);
        self.apply_line();
    }
    /// solid, round_dot, square_dot, dash, dash_dot, long_dash,
    /// long_dash_dot or long_dash_dot_dot.
    fn set_line_dash_type(&mut self, dash_type: &str) -> PyResult<()> {
        self.line = self
            .line
            .clone()
            .set_dash_type(parse_shape_dash(dash_type)?);
        self.apply_line();
        Ok(())
    }
    /// 0-100 percent.
    fn set_line_transparency(&mut self, transparency: u8) -> PyResult<()> {
        if transparency > 100 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "transparency {transparency} outside range: 0 <= transparency <= 100"
            )));
        }
        self.line = self.line.clone().set_transparency(transparency);
        self.apply_line();
        Ok(())
    }
    #[pyo3(signature = (enable=true))]
    fn set_line_hidden(&mut self, enable: bool) {
        self.line = self.line.clone().set_hidden(enable);
        self.apply_line();
    }
    fn set_no_line(&mut self) {
        self.inner = self.inner.clone().set_no_line();
    }
    fn set_solid_fill_color(&mut self, color: &str) -> PyResult<()> {
        self.solid = self.solid.clone().set_color(parse_color(color)?);
        self.apply_solid();
        Ok(())
    }
    /// 0-100 percent.
    fn set_solid_fill_transparency(&mut self, transparency: u8) -> PyResult<()> {
        if transparency > 100 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "transparency {transparency} outside range: 0 <= transparency <= 100"
            )));
        }
        self.solid = self.solid.clone().set_transparency(transparency);
        self.apply_solid();
        Ok(())
    }
    fn set_no_fill(&mut self) {
        self.inner = self.inner.clone().set_no_fill();
    }
    /// pattern is one of the 48 Excel patterns, e.g. "dotted5_percent",
    /// "small_grid", "wave", "diagonal_stripes_light_downwards".
    fn set_pattern_fill(
        &mut self,
        pattern: &str,
        foreground: &str,
        background: &str,
    ) -> PyResult<()> {
        let fill = rust_xlsxwriter::ShapePatternFill::new()
            .set_pattern(parse_shape_pattern(pattern)?)
            .set_foreground_color(parse_color(foreground)?)
            .set_background_color(parse_color(background)?);
        self.inner = self.inner.clone().set_pattern_fill(&fill);
        Ok(())
    }
    fn set_gradient_fill(&mut self, fill: &ShapeGradientFill) {
        self.inner = self.inner.clone().set_gradient_fill(&fill.inner);
    }
}

// -----------------------------------------------------------------------
// Note
// -----------------------------------------------------------------------
// The full Note API: text, author (and its prefix), sizing, visibility,
// font, background colour, a cell Format and object movement.

#[pyclass]
#[derive(Clone)]
struct Note {
    inner: rust_xlsxwriter::Note,
}

#[pymethods]
impl Note {
    #[new]
    fn new(text: &str) -> Self {
        Note {
            inner: rust_xlsxwriter::Note::new(text),
        }
    }

    // Default "Author" is used if never set, either here or via
    // Worksheet.set_default_note_author().
    fn set_author(&mut self, name: &str) {
        self.inner = self.inner.clone().set_author(name);
    }

    fn set_width(&mut self, width: u32) {
        self.inner = self.inner.clone().set_width(width);
    }

    fn set_height(&mut self, height: u32) {
        self.inner = self.inner.clone().set_height(height);
    }

    // Upstream default is hidden (only shown on hover/via
    // show_all_notes()); set_visible(True) keeps it always shown.
    fn set_visible(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_visible(enable);
    }

    fn set_alt_text(&mut self, alt_text: &str) {
        self.inner = self.inner.clone().set_alt_text(alt_text);
    }

    fn set_background_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_background_color(parsed);
        Ok(())
    }

    fn set_font_name(&mut self, font_name: &str) {
        self.inner = self.inner.clone().set_font_name(font_name);
    }

    fn set_font_family(&mut self, font_family: u8) {
        self.inner = self.inner.clone().set_font_family(font_family);
    }

    /// Prefix the note text with "Author:" (the default is on).
    fn add_author_prefix(&mut self, enable: bool) {
        self.inner = self.inner.clone().add_author_prefix(enable);
    }

    /// Replace the note's text.
    fn reset_text(&mut self, text: &str) {
        self.inner.reset_text(text);
    }

    /// Cell-style formatting of the note box (see Format).
    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(&format.inner);
    }

    fn set_object_movement(&mut self, option: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_object_movement(parse_object_movement(option)?);
        Ok(())
    }

    fn set_font_size(&mut self, font_size: f64) {
        self.inner = self.inner.clone().set_font_size(font_size);
    }
}

// -----------------------------------------------------------------------
// FilterCondition
// -----------------------------------------------------------------------

// Accepts a number or a string, matching upstream's IntoFilterData
// (implemented for &str/f64/i32) -- same shape as cf_value() above for
// conditional formats.
enum FilterVal {
    Num(f64),
    Str(String),
}

fn filter_value(value: &Bound<'_, PyAny>) -> PyResult<FilterVal> {
    if let Ok(f) = value.extract::<f64>() {
        Ok(FilterVal::Num(f))
    } else if let Ok(s) = value.extract::<String>() {
        Ok(FilterVal::Str(s))
    } else {
        Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "filter value must be a number or a string",
        ))
    }
}

fn parse_filter_criteria(name: &str) -> PyResult<rust_xlsxwriter::FilterCriteria> {
    use rust_xlsxwriter::FilterCriteria as C;
    match name {
        "equal_to" => Ok(C::EqualTo),
        "not_equal_to" => Ok(C::NotEqualTo),
        "greater_than" => Ok(C::GreaterThan),
        "greater_than_or_equal_to" => Ok(C::GreaterThanOrEqualTo),
        "less_than" => Ok(C::LessThan),
        "less_than_or_equal_to" => Ok(C::LessThanOrEqualTo),
        "begins_with" => Ok(C::BeginsWith),
        "does_not_begin_with" => Ok(C::DoesNotBeginWith),
        "ends_with" => Ok(C::EndsWith),
        "does_not_end_with" => Ok(C::DoesNotEndWith),
        "contains" => Ok(C::Contains),
        "does_not_contain" => Ok(C::DoesNotContain),
        other => Err(dv_type_err(
            "filter criteria",
            other,
            "equal_to, not_equal_to, greater_than, greater_than_or_equal_to, \
             less_than, less_than_or_equal_to, begins_with, does_not_begin_with, \
             ends_with, does_not_end_with, contains, does_not_contain",
        )),
    }
}

#[pyclass]
#[derive(Clone)]
struct FilterCondition {
    inner: rust_xlsxwriter::FilterCondition,
}

#[pymethods]
impl FilterCondition {
    #[new]
    fn new() -> Self {
        FilterCondition {
            inner: rust_xlsxwriter::FilterCondition::new(),
        }
    }

    // value is a number or a string, e.g. matching an exact cell value
    // shown in Excel's AutoFilter dropdown list.
    fn add_list_filter(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        match filter_value(value)? {
            FilterVal::Num(f) => self.inner = self.inner.clone().add_list_filter(f),
            FilterVal::Str(s) => self.inner = self.inner.clone().add_list_filter(s.as_str()),
        }
        Ok(())
    }

    fn add_list_blanks_filter(&mut self) {
        self.inner = self.inner.clone().add_list_blanks_filter();
    }

    // Up to two custom filters can be added; they combine with AND by
    // default -- call add_custom_boolean_or() to combine with OR instead.
    fn add_custom_filter(&mut self, criteria: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_filter_criteria(criteria)?;
        match filter_value(value)? {
            FilterVal::Num(f) => self.inner = self.inner.clone().add_custom_filter(parsed, f),
            FilterVal::Str(s) => {
                self.inner = self.inner.clone().add_custom_filter(parsed, s.as_str())
            }
        }
        Ok(())
    }

    fn add_custom_boolean_or(&mut self) {
        self.inner = self.inner.clone().add_custom_boolean_or();
    }
}

fn dv_type_err(kind: &str, got: &str, expected: &str) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "Unknown {kind} '{got}'. Expected one of: {expected}"
    ))
}

const DV_RULE_KINDS: &str = "equal_to, not_equal_to, greater_than, \
    greater_than_or_equal_to, less_than, less_than_or_equal_to, between, not_between";

fn parse_dv_rule_i32(rule_type: &str, v1: i32, v2: Option<i32>) -> PyResult<DVRule<i32>> {
    match rule_type.to_lowercase().as_str() {
        "equal_to" => Ok(DVRule::EqualTo(v1)),
        "not_equal_to" => Ok(DVRule::NotEqualTo(v1)),
        "greater_than" => Ok(DVRule::GreaterThan(v1)),
        "greater_than_or_equal_to" => Ok(DVRule::GreaterThanOrEqualTo(v1)),
        "less_than" => Ok(DVRule::LessThan(v1)),
        "less_than_or_equal_to" => Ok(DVRule::LessThanOrEqualTo(v1)),
        "between" | "not_between" => {
            let v2 = v2.ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "'{rule_type}' requires a second value"
                ))
            })?;
            if rule_type == "between" {
                Ok(DVRule::Between(v1, v2))
            } else {
                Ok(DVRule::NotBetween(v1, v2))
            }
        }
        other => Err(dv_type_err("rule type", other, DV_RULE_KINDS)),
    }
}

fn parse_dv_rule_f64(rule_type: &str, v1: f64, v2: Option<f64>) -> PyResult<DVRule<f64>> {
    match rule_type.to_lowercase().as_str() {
        "equal_to" => Ok(DVRule::EqualTo(v1)),
        "not_equal_to" => Ok(DVRule::NotEqualTo(v1)),
        "greater_than" => Ok(DVRule::GreaterThan(v1)),
        "greater_than_or_equal_to" => Ok(DVRule::GreaterThanOrEqualTo(v1)),
        "less_than" => Ok(DVRule::LessThan(v1)),
        "less_than_or_equal_to" => Ok(DVRule::LessThanOrEqualTo(v1)),
        "between" | "not_between" => {
            let v2 = v2.ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "'{rule_type}' requires a second value"
                ))
            })?;
            if rule_type == "between" {
                Ok(DVRule::Between(v1, v2))
            } else {
                Ok(DVRule::NotBetween(v1, v2))
            }
        }
        other => Err(dv_type_err("rule type", other, DV_RULE_KINDS)),
    }
}

fn parse_dv_rule_u32(rule_type: &str, v1: u32, v2: Option<u32>) -> PyResult<DVRule<u32>> {
    match rule_type.to_lowercase().as_str() {
        "equal_to" => Ok(DVRule::EqualTo(v1)),
        "not_equal_to" => Ok(DVRule::NotEqualTo(v1)),
        "greater_than" => Ok(DVRule::GreaterThan(v1)),
        "greater_than_or_equal_to" => Ok(DVRule::GreaterThanOrEqualTo(v1)),
        "less_than" => Ok(DVRule::LessThan(v1)),
        "less_than_or_equal_to" => Ok(DVRule::LessThanOrEqualTo(v1)),
        "between" | "not_between" => {
            let v2 = v2.ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "'{rule_type}' requires a second value"
                ))
            })?;
            if rule_type == "between" {
                Ok(DVRule::Between(v1, v2))
            } else {
                Ok(DVRule::NotBetween(v1, v2))
            }
        }
        other => Err(dv_type_err("rule type", other, DV_RULE_KINDS)),
    }
}

fn parse_dv_rule_edt(
    rule_type: &str,
    v1: ExcelDateTime,
    v2: Option<ExcelDateTime>,
) -> PyResult<DVRule<ExcelDateTime>> {
    match rule_type.to_lowercase().as_str() {
        "equal_to" => Ok(DVRule::EqualTo(v1)),
        "not_equal_to" => Ok(DVRule::NotEqualTo(v1)),
        "greater_than" => Ok(DVRule::GreaterThan(v1)),
        "greater_than_or_equal_to" => Ok(DVRule::GreaterThanOrEqualTo(v1)),
        "less_than" => Ok(DVRule::LessThan(v1)),
        "less_than_or_equal_to" => Ok(DVRule::LessThanOrEqualTo(v1)),
        "between" | "not_between" => {
            let v2 = v2.ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "'{rule_type}' requires a second value"
                ))
            })?;
            if rule_type == "between" {
                Ok(DVRule::Between(v1, v2))
            } else {
                Ok(DVRule::NotBetween(v1, v2))
            }
        }
        other => Err(dv_type_err("rule type", other, DV_RULE_KINDS)),
    }
}

fn parse_dv_rule_formula(
    rule_type: &str,
    v1: rust_xlsxwriter::Formula,
    v2: Option<rust_xlsxwriter::Formula>,
) -> PyResult<DVRule<rust_xlsxwriter::Formula>> {
    match rule_type.to_lowercase().as_str() {
        "equal_to" => Ok(DVRule::EqualTo(v1)),
        "not_equal_to" => Ok(DVRule::NotEqualTo(v1)),
        "greater_than" => Ok(DVRule::GreaterThan(v1)),
        "greater_than_or_equal_to" => Ok(DVRule::GreaterThanOrEqualTo(v1)),
        "less_than" => Ok(DVRule::LessThan(v1)),
        "less_than_or_equal_to" => Ok(DVRule::LessThanOrEqualTo(v1)),
        "between" | "not_between" => {
            let v2 = v2.ok_or_else(|| {
                PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "'{rule_type}' requires a second value"
                ))
            })?;
            if rule_type == "between" {
                Ok(DVRule::Between(v1, v2))
            } else {
                Ok(DVRule::NotBetween(v1, v2))
            }
        }
        other => Err(dv_type_err("rule type", other, DV_RULE_KINDS)),
    }
}

// Reads only year/month/day -- matches write_date_py()'s own approach of
// pulling attributes off a Python date/datetime object rather than using
// a chrono-based extractor.
fn extract_excel_date(value: &Bound<'_, PyAny>) -> PyResult<ExcelDateTime> {
    let year: u16 = value.getattr("year")?.extract()?;
    let month: u8 = value.getattr("month")?.extract()?;
    let day: u8 = value.getattr("day")?.extract()?;
    ExcelDateTime::from_ymd(year, month, day).map_err(xlsx_err_to_pyerr)
}

// Reads only hour/minute/second/microsecond -- works with either a
// Python time or datetime object.
fn extract_excel_time(value: &Bound<'_, PyAny>) -> PyResult<ExcelDateTime> {
    let hour: u16 = value.getattr("hour")?.extract()?;
    let minute: u8 = value.getattr("minute")?.extract()?;
    let second: u8 = value.getattr("second")?.extract()?;
    let microsecond: u32 = value.getattr("microsecond")?.extract()?;
    let sec_frac = second as f64 + microsecond as f64 / 1_000_000.0;
    ExcelDateTime::from_hms(hour, minute, sec_frac).map_err(xlsx_err_to_pyerr)
}

// Full date + time in one ExcelDateTime -- for classify()'s datetime
// branch, matching write_datetime_py()'s own year/month/day +
// hour/minute/second/microsecond construction exactly.
fn extract_excel_datetime_full(value: &Bound<'_, PyAny>) -> PyResult<ExcelDateTime> {
    let year: u16 = value.getattr("year")?.extract()?;
    let month: u8 = value.getattr("month")?.extract()?;
    let day: u8 = value.getattr("day")?.extract()?;
    let hour: u16 = value.getattr("hour")?.extract()?;
    let minute: u8 = value.getattr("minute")?.extract()?;
    let second: u8 = value.getattr("second")?.extract()?;
    let microsecond: u32 = value.getattr("microsecond")?.extract()?;
    let sec_frac = second as f64 + microsecond as f64 / 1_000_000.0;
    ExcelDateTime::from_ymd(year, month, day)
        .map_err(xlsx_err_to_pyerr)?
        .and_hms(hour, minute, sec_frac)
        .map_err(xlsx_err_to_pyerr)
}

fn parse_dv_error_style(style: &str) -> PyResult<DataValidationErrorStyle> {
    match style.to_lowercase().as_str() {
        "stop" => Ok(DataValidationErrorStyle::Stop),
        "warning" => Ok(DataValidationErrorStyle::Warning),
        "information" => Ok(DataValidationErrorStyle::Information),
        other => Err(dv_type_err(
            "error style",
            other,
            "stop, warning, information",
        )),
    }
}

#[pyclass]
struct DataValidation {
    inner: RustDataValidation,
}

#[pymethods]
impl DataValidation {
    #[new]
    fn new() -> Self {
        DataValidation {
            inner: RustDataValidation::new(),
        }
    }

    /// rule_type: one of equal_to, not_equal_to, greater_than,
    /// greater_than_or_equal_to, less_than, less_than_or_equal_to,
    /// between, not_between. value2 is required for between/not_between,
    /// ignored otherwise.
    #[pyo3(signature = (rule_type, value, value2=None))]
    fn allow_whole_number(
        &mut self,
        rule_type: &str,
        value: i32,
        value2: Option<i32>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_i32(rule_type, value, value2)?;
        self.inner = self.inner.clone().allow_whole_number(rule);
        Ok(())
    }

    #[pyo3(signature = (rule_type, value, value2=None))]
    fn allow_decimal_number(
        &mut self,
        rule_type: &str,
        value: f64,
        value2: Option<f64>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_f64(rule_type, value, value2)?;
        self.inner = self.inner.clone().allow_decimal_number(rule);
        Ok(())
    }

    #[pyo3(signature = (rule_type, value, value2=None))]
    fn allow_text_length(
        &mut self,
        rule_type: &str,
        value: u32,
        value2: Option<u32>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_u32(rule_type, value, value2)?;
        self.inner = self.inner.clone().allow_text_length(rule);
        Ok(())
    }

    /// A dropdown restricted to the given strings, written directly into
    /// the validation rule (not into worksheet cells). Excel's limit:
    /// the strings joined with commas must be <= 255 characters total,
    /// checked by rust_xlsxwriter itself and raised as a clean
    /// ValueError here, not by this binding.
    fn allow_list_strings(&mut self, list: Vec<String>) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .allow_list_strings(&list)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// A dropdown sourced from a cell range already written elsewhere in
    /// the workbook, e.g. "F2:F4" or "Sheet2!$A$1:$A$10". Unlike
    /// allow_list_strings(), there's no 255-character limit here since
    /// the list itself isn't embedded in the rule.
    fn allow_list_formula(&mut self, formula: &str) -> PyResult<()> {
        self.inner = self.inner.clone().allow_list_formula(formula.into());
        Ok(())
    }

    /// Same 8 comparison types, but formula/formula2 are cell references
    /// or formulas (e.g. "=$B$1") instead of literal numbers.
    #[pyo3(signature = (rule_type, formula, formula2=None))]
    fn allow_whole_number_formula(
        &mut self,
        rule_type: &str,
        formula: &str,
        formula2: Option<&str>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_formula(rule_type, formula.into(), formula2.map(Into::into))?;
        self.inner = self.inner.clone().allow_whole_number_formula(rule);
        Ok(())
    }

    #[pyo3(signature = (rule_type, formula, formula2=None))]
    fn allow_decimal_number_formula(
        &mut self,
        rule_type: &str,
        formula: &str,
        formula2: Option<&str>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_formula(rule_type, formula.into(), formula2.map(Into::into))?;
        self.inner = self.inner.clone().allow_decimal_number_formula(rule);
        Ok(())
    }

    #[pyo3(signature = (rule_type, formula, formula2=None))]
    fn allow_text_length_formula(
        &mut self,
        rule_type: &str,
        formula: &str,
        formula2: Option<&str>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_formula(rule_type, formula.into(), formula2.map(Into::into))?;
        self.inner = self.inner.clone().allow_text_length_formula(rule);
        Ok(())
    }

    /// An arbitrary formula rule, e.g. "=A1>B1". No validation of the
    /// formula's syntax happens here or upstream -- an invalid formula
    /// will show as a broken validation in Excel, not raise on write.
    fn allow_custom(&mut self, formula: &str) -> PyResult<()> {
        self.inner = self.inner.clone().allow_custom(formula.into());
        Ok(())
    }

    /// value/value2 are Python date/datetime objects (only
    /// year/month/day are read). rule_type: same 8 comparison types as
    /// allow_whole_number.
    #[pyo3(signature = (rule_type, value, value2=None))]
    fn allow_date(
        &mut self,
        rule_type: &str,
        value: &Bound<'_, PyAny>,
        value2: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let v1 = extract_excel_date(value)?;
        let v2 = value2.map(extract_excel_date).transpose()?;
        let rule = parse_dv_rule_edt(rule_type, v1, v2)?;
        self.inner = self.inner.clone().allow_date(rule);
        Ok(())
    }

    /// value/value2 are Python time/datetime objects (only
    /// hour/minute/second/microsecond are read).
    #[pyo3(signature = (rule_type, value, value2=None))]
    fn allow_time(
        &mut self,
        rule_type: &str,
        value: &Bound<'_, PyAny>,
        value2: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let v1 = extract_excel_time(value)?;
        let v2 = value2.map(extract_excel_time).transpose()?;
        let rule = parse_dv_rule_edt(rule_type, v1, v2)?;
        self.inner = self.inner.clone().allow_time(rule);
        Ok(())
    }

    /// Same 8 comparison types, but formula/formula2 are cell references
    /// (e.g. "A1") instead of literal dates.
    #[pyo3(signature = (rule_type, formula, formula2=None))]
    fn allow_date_formula(
        &mut self,
        rule_type: &str,
        formula: &str,
        formula2: Option<&str>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_formula(rule_type, formula.into(), formula2.map(Into::into))?;
        self.inner = self.inner.clone().allow_date_formula(rule);
        Ok(())
    }

    /// Same 8 comparison types, but formula/formula2 are cell references
    /// instead of literal times.
    #[pyo3(signature = (rule_type, formula, formula2=None))]
    fn allow_time_formula(
        &mut self,
        rule_type: &str,
        formula: &str,
        formula2: Option<&str>,
    ) -> PyResult<()> {
        let rule = parse_dv_rule_formula(rule_type, formula.into(), formula2.map(Into::into))?;
        self.inner = self.inner.clone().allow_time_formula(rule);
        Ok(())
    }

    /// Clears any rule set by a previous allow_*() call. Useful for
    /// keeping the input/error messages and behaviour flags on a
    /// validation while removing the restriction itself.
    fn allow_any_value(&mut self) {
        self.inner = self.inner.clone().allow_any_value();
    }

    fn ignore_blank(&mut self, enable: bool) {
        self.inner = self.inner.clone().ignore_blank(enable);
    }

    /// Only meaningful for list-type validations (allow_list_strings/
    /// allow_list_formula) -- shows or hides the dropdown arrow. The
    /// restriction itself still applies either way; this only affects
    /// whether Excel shows a convenient picker for it.
    fn show_dropdown(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_dropdown(enable);
    }

    fn show_input_message(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_input_message(enable);
    }

    /// Max 32 characters -- checked by rust_xlsxwriter, raised as a
    /// clean ValueError here.
    fn set_input_title(&mut self, text: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_input_title(text)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// Max 255 characters, newlines allowed to split across lines --
    /// checked by rust_xlsxwriter, raised as a clean ValueError here.
    fn set_input_message(&mut self, text: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_input_message(text)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    fn show_error_message(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_error_message(enable);
    }

    /// Max 32 characters -- checked by rust_xlsxwriter, raised as a
    /// clean ValueError here.
    fn set_error_title(&mut self, text: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_error_title(text)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// Max 255 characters -- checked by rust_xlsxwriter, raised as a
    /// clean ValueError here.
    fn set_error_message(&mut self, text: &str) -> PyResult<()> {
        self.inner = self
            .inner
            .clone()
            .set_error_message(text)
            .map_err(xlsx_err_to_pyerr)?;
        Ok(())
    }

    /// "stop" (default), "warning", or "information" -- which Excel
    /// dialog icon/behaviour shows on invalid input.
    fn set_error_style(&mut self, style: &str) -> PyResult<()> {
        let parsed = parse_dv_error_style(style)?;
        self.inner = self.inner.clone().set_error_style(parsed);
        Ok(())
    }

    /// Sets the validated range to a set of non-contiguous cells, e.g.
    /// "A1:A10,C1:C10" -- this REPLACES the range given to
    /// Worksheet.add_data_validation() entirely, confirmed against
    /// worksheet.rs's write_data_validation() (cell_range.clone_from(),
    /// not an append). Include every range you want validated in this
    /// one string; the range passed to add_data_validation() still
    /// matters for the dimension/order checks, but not for what
    /// actually ends up in the file's sqref once this is set.
    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }
}

// ============================================
// CONDITIONAL FORMATTING
// ============================================
// The 12 rule types rust_xlsxwriter exposes, minus IconSet, which the
// parity audit tracks separately. Every upstream type here is a consuming
// builder (mut self -> Self) that derives Clone in 0.96, so each setter
// has the same shape: clone the inner value, run the builder method on
// the clone, store the result back.
//
// The whole upstream module is reached through one alias rather than ~20
// individual imports. That also sidesteps the pyclass name-shadowing
// problem: our pyclass is plain `ConditionalFormatCell`, upstream's is
// always written `rcf::ConditionalFormatCell`, so the two never collide
// inside the pymethods-generated submodule.
//
// Note these setters return None rather than self, so unlike Format they
// don't chain. Adding a return value later is backwards compatible, so
// this can be revisited without breaking callers.
use rust_xlsxwriter::conditional_format as rcf;

fn cf_type_err(kind: &str, got: &str, expected: &str) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "Unknown {kind} '{got}'. Expected one of: {expected}"
    ))
}

// Accepts a number or a string. Strings are what the Formula rule type
// needs; numbers cover every other rule type.
fn cf_value(value: &Bound<'_, PyAny>) -> PyResult<rcf::ConditionalFormatValue> {
    if let Ok(f) = value.extract::<f64>() {
        return Ok(f.into());
    }
    if let Ok(s) = value.extract::<String>() {
        return Ok(s.into());
    }
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
        "conditional format value must be a number or a string",
    ))
}

fn parse_cf_type(name: &str) -> PyResult<rcf::ConditionalFormatType> {
    use rcf::ConditionalFormatType as T;
    match name.to_ascii_lowercase().as_str() {
        "automatic" => Ok(T::Automatic),
        "lowest" | "min" => Ok(T::Lowest),
        "highest" | "max" => Ok(T::Highest),
        "number" => Ok(T::Number),
        "percent" => Ok(T::Percent),
        "percentile" => Ok(T::Percentile),
        "formula" => Ok(T::Formula),
        other => Err(cf_type_err(
            "conditional format type",
            other,
            "automatic, lowest/min, highest/max, number, percent, percentile, formula",
        )),
    }
}

// The 20 icon sets rust_xlsxwriter exposes (3/4/5-icon families). String
// keys are snake_case of the Rust variant name, e.g. ThreeTrafficLights
// -> "three_traffic_lights", matching this project's convention
// elsewhere (parse_border, parse_cf_type, etc all lowercase/snake_case
// the upstream name rather than using Rust's CamelCase in the Python
// API).
const ICON_SET_TYPES: &str = "three_arrows, three_arrows_gray, three_flags, \
    three_traffic_lights, three_traffic_lights_with_rim, three_signs, \
    three_symbols_circled, three_symbols, three_stars, three_triangles, \
    four_arrows, four_arrows_gray, four_red_to_black, four_histograms, \
    four_traffic_lights, five_arrows, five_arrows_gray, five_histograms, \
    five_quadrants, five_boxes";

fn parse_icon_type(name: &str) -> PyResult<rcf::ConditionalFormatIconType> {
    use rcf::ConditionalFormatIconType as T;
    match name.to_ascii_lowercase().as_str() {
        "three_arrows" => Ok(T::ThreeArrows),
        "three_arrows_gray" => Ok(T::ThreeArrowsGray),
        "three_flags" => Ok(T::ThreeFlags),
        "three_traffic_lights" => Ok(T::ThreeTrafficLights),
        "three_traffic_lights_with_rim" => Ok(T::ThreeTrafficLightsWithRim),
        "three_signs" => Ok(T::ThreeSigns),
        "three_symbols_circled" => Ok(T::ThreeSymbolsCircled),
        "three_symbols" => Ok(T::ThreeSymbols),
        "three_stars" => Ok(T::ThreeStars),
        "three_triangles" => Ok(T::ThreeTriangles),
        "four_arrows" => Ok(T::FourArrows),
        "four_arrows_gray" => Ok(T::FourArrowsGray),
        "four_red_to_black" => Ok(T::FourRedToBlack),
        "four_histograms" => Ok(T::FourHistograms),
        "four_traffic_lights" => Ok(T::FourTrafficLights),
        "five_arrows" => Ok(T::FiveArrows),
        "five_arrows_gray" => Ok(T::FiveArrowsGray),
        "five_histograms" => Ok(T::FiveHistograms),
        "five_quadrants" => Ok(T::FiveQuadrants),
        "five_boxes" => Ok(T::FiveBoxes),
        other => Err(cf_type_err("icon set type", other, ICON_SET_TYPES)),
    }
}

fn parse_average_rule(name: &str) -> PyResult<rcf::ConditionalFormatAverageRule> {
    use rcf::ConditionalFormatAverageRule as R;
    match name.to_ascii_lowercase().as_str() {
        "above" => Ok(R::AboveAverage),
        "below" => Ok(R::BelowAverage),
        "equal_or_above" => Ok(R::EqualOrAboveAverage),
        "equal_or_below" => Ok(R::EqualOrBelowAverage),
        "1_std_dev_above" => Ok(R::OneStandardDeviationAbove),
        "1_std_dev_below" => Ok(R::OneStandardDeviationBelow),
        "2_std_dev_above" => Ok(R::TwoStandardDeviationsAbove),
        "2_std_dev_below" => Ok(R::TwoStandardDeviationsBelow),
        "3_std_dev_above" => Ok(R::ThreeStandardDeviationsAbove),
        "3_std_dev_below" => Ok(R::ThreeStandardDeviationsBelow),
        other => Err(cf_type_err(
            "average rule",
            other,
            "above, below, equal_or_above, equal_or_below, \
             {1,2,3}_std_dev_above, {1,2,3}_std_dev_below",
        )),
    }
}

fn parse_date_rule(name: &str) -> PyResult<rcf::ConditionalFormatDateRule> {
    use rcf::ConditionalFormatDateRule as R;
    match name.to_ascii_lowercase().as_str() {
        "yesterday" => Ok(R::Yesterday),
        "today" => Ok(R::Today),
        "tomorrow" => Ok(R::Tomorrow),
        "last_7_days" => Ok(R::Last7Days),
        "last_week" => Ok(R::LastWeek),
        "this_week" => Ok(R::ThisWeek),
        "next_week" => Ok(R::NextWeek),
        "last_month" => Ok(R::LastMonth),
        "this_month" => Ok(R::ThisMonth),
        "next_month" => Ok(R::NextMonth),
        other => Err(cf_type_err(
            "date rule",
            other,
            "yesterday, today, tomorrow, last_7_days, last_week, this_week, \
             next_week, last_month, this_month, next_month",
        )),
    }
}

fn parse_text_rule(kind: &str, text: &str) -> PyResult<rcf::ConditionalFormatTextRule> {
    use rcf::ConditionalFormatTextRule as R;
    let owned = text.to_string();
    match kind.to_ascii_lowercase().as_str() {
        "contains" => Ok(R::Contains(owned)),
        "does_not_contain" => Ok(R::DoesNotContain(owned)),
        "begins_with" => Ok(R::BeginsWith(owned)),
        "ends_with" => Ok(R::EndsWith(owned)),
        other => Err(cf_type_err(
            "text rule",
            other,
            "contains, does_not_contain, begins_with, ends_with",
        )),
    }
}

fn parse_top_rule(kind: &str, value: u16) -> PyResult<rcf::ConditionalFormatTopRule> {
    use rcf::ConditionalFormatTopRule as R;
    match kind.to_ascii_lowercase().as_str() {
        "top" => Ok(R::Top(value)),
        "bottom" => Ok(R::Bottom(value)),
        "top_percent" => Ok(R::TopPercent(value)),
        "bottom_percent" => Ok(R::BottomPercent(value)),
        other => Err(cf_type_err(
            "top rule",
            other,
            "top, bottom, top_percent, bottom_percent",
        )),
    }
}

fn parse_bar_direction(name: &str) -> PyResult<rcf::ConditionalFormatDataBarDirection> {
    use rcf::ConditionalFormatDataBarDirection as D;
    match name.to_ascii_lowercase().as_str() {
        "context" => Ok(D::Context),
        "left_to_right" => Ok(D::LeftToRight),
        "right_to_left" => Ok(D::RightToLeft),
        other => Err(cf_type_err(
            "data bar direction",
            other,
            "context, left_to_right, right_to_left",
        )),
    }
}

fn parse_bar_axis(name: &str) -> PyResult<rcf::ConditionalFormatDataBarAxisPosition> {
    use rcf::ConditionalFormatDataBarAxisPosition as A;
    match name.to_ascii_lowercase().as_str() {
        "automatic" => Ok(A::Automatic),
        "midpoint" => Ok(A::Midpoint),
        "none" => Ok(A::None),
        other => Err(cf_type_err(
            "data bar axis position",
            other,
            "automatic, midpoint, none",
        )),
    }
}

// -------------------- Cell --------------------

#[pyclass]
struct ConditionalFormatCell {
    inner: rcf::ConditionalFormatCell,
}

#[pymethods]
impl ConditionalFormatCell {
    #[new]
    fn new() -> Self {
        ConditionalFormatCell {
            inner: rcf::ConditionalFormatCell::new(),
        }
    }

    fn set_rule_equal_to(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::EqualTo(value));
    }

    fn set_rule_not_equal_to(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::NotEqualTo(value));
    }

    fn set_rule_greater_than(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::GreaterThan(value));
    }

    fn set_rule_greater_than_or_equal_to(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::GreaterThanOrEqualTo(value));
    }

    fn set_rule_less_than(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::LessThan(value));
    }

    fn set_rule_less_than_or_equal_to(&mut self, value: f64) {
        use rcf::ConditionalFormatCellRule as R;
        self.inner = self.inner.clone().set_rule(R::LessThanOrEqualTo(value));
    }

    fn set_rule_between(&mut self, minimum: f64, maximum: f64) {
        use rcf::ConditionalFormatCellRule as R;
        let rule = R::Between(minimum, maximum);
        self.inner = self.inner.clone().set_rule(rule);
    }

    fn set_rule_not_between(&mut self, minimum: f64, maximum: f64) {
        use rcf::ConditionalFormatCellRule as R;
        let rule = R::NotBetween(minimum, maximum);
        self.inner = self.inner.clone().set_rule(rule);
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Blank --------------------

#[pyclass]
struct ConditionalFormatBlank {
    inner: rcf::ConditionalFormatBlank,
}

#[pymethods]
impl ConditionalFormatBlank {
    #[new]
    fn new() -> Self {
        ConditionalFormatBlank {
            inner: rcf::ConditionalFormatBlank::new(),
        }
    }

    fn invert(&mut self) {
        self.inner = self.inner.clone().invert();
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Duplicate --------------------

#[pyclass]
struct ConditionalFormatDuplicate {
    inner: rcf::ConditionalFormatDuplicate,
}

#[pymethods]
impl ConditionalFormatDuplicate {
    #[new]
    fn new() -> Self {
        ConditionalFormatDuplicate {
            inner: rcf::ConditionalFormatDuplicate::new(),
        }
    }

    // invert() turns "highlight duplicates" into "highlight uniques".
    fn invert(&mut self) {
        self.inner = self.inner.clone().invert();
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Error --------------------

#[pyclass]
struct ConditionalFormatError {
    inner: rcf::ConditionalFormatError,
}

#[pymethods]
impl ConditionalFormatError {
    #[new]
    fn new() -> Self {
        ConditionalFormatError {
            inner: rcf::ConditionalFormatError::new(),
        }
    }

    // invert() turns "highlight errors" into "highlight non-errors".
    fn invert(&mut self) {
        self.inner = self.inner.clone().invert();
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Formula --------------------

#[pyclass]
struct ConditionalFormatFormula {
    inner: rcf::ConditionalFormatFormula,
}

#[pymethods]
impl ConditionalFormatFormula {
    #[new]
    fn new() -> Self {
        ConditionalFormatFormula {
            inner: rcf::ConditionalFormatFormula::new(),
        }
    }

    // Takes an Excel formula string such as "=$A1>50", relative to the
    // top-left cell of the range the format is applied to.
    fn set_rule(&mut self, formula: &str) {
        self.inner = self.inner.clone().set_rule(formula);
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Average --------------------

#[pyclass]
struct ConditionalFormatAverage {
    inner: rcf::ConditionalFormatAverage,
}

#[pymethods]
impl ConditionalFormatAverage {
    #[new]
    fn new() -> Self {
        ConditionalFormatAverage {
            inner: rcf::ConditionalFormatAverage::new(),
        }
    }

    fn set_rule(&mut self, rule: &str) -> PyResult<()> {
        let parsed = parse_average_rule(rule)?;
        self.inner = self.inner.clone().set_rule(parsed);
        Ok(())
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Top --------------------

#[pyclass]
struct ConditionalFormatTop {
    inner: rcf::ConditionalFormatTop,
}

#[pymethods]
impl ConditionalFormatTop {
    #[new]
    fn new() -> Self {
        ConditionalFormatTop {
            inner: rcf::ConditionalFormatTop::new(),
        }
    }

    // kind is one of top, bottom, top_percent, bottom_percent; value is
    // the N in "top N" or "top N percent".
    fn set_rule(&mut self, kind: &str, value: u16) -> PyResult<()> {
        let parsed = parse_top_rule(kind, value)?;
        self.inner = self.inner.clone().set_rule(parsed);
        Ok(())
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Text --------------------

#[pyclass]
struct ConditionalFormatText {
    inner: rcf::ConditionalFormatText,
}

#[pymethods]
impl ConditionalFormatText {
    #[new]
    fn new() -> Self {
        ConditionalFormatText {
            inner: rcf::ConditionalFormatText::new(),
        }
    }

    // kind is one of contains, does_not_contain, begins_with, ends_with.
    fn set_rule(&mut self, kind: &str, text: &str) -> PyResult<()> {
        let parsed = parse_text_rule(kind, text)?;
        self.inner = self.inner.clone().set_rule(parsed);
        Ok(())
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- Date --------------------

#[pyclass]
struct ConditionalFormatDate {
    inner: rcf::ConditionalFormatDate,
}

#[pymethods]
impl ConditionalFormatDate {
    #[new]
    fn new() -> Self {
        ConditionalFormatDate {
            inner: rcf::ConditionalFormatDate::new(),
        }
    }

    fn set_rule(&mut self, rule: &str) -> PyResult<()> {
        let parsed = parse_date_rule(rule)?;
        self.inner = self.inner.clone().set_rule(parsed);
        Ok(())
    }

    fn set_format(&mut self, format: &Format) {
        self.inner = self.inner.clone().set_format(format.inner.clone());
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    fn set_stop_if_true(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_stop_if_true(enable);
    }
}

// -------------------- 2 Color Scale --------------------
// Color scales and data bars have no set_format(): Excel renders them
// from the scale/bar definition itself rather than from a dxf record.

#[pyclass]
struct ConditionalFormat2ColorScale {
    inner: rcf::ConditionalFormat2ColorScale,
}

#[pymethods]
impl ConditionalFormat2ColorScale {
    #[new]
    fn new() -> Self {
        ConditionalFormat2ColorScale {
            inner: rcf::ConditionalFormat2ColorScale::new(),
        }
    }

    fn set_minimum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_minimum(parsed, val);
        Ok(())
    }

    fn set_maximum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_maximum(parsed, val);
        Ok(())
    }

    fn set_minimum_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_minimum_color(parsed);
        Ok(())
    }

    fn set_maximum_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_maximum_color(parsed);
        Ok(())
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    /// Accepted for symmetry but has no effect: Excel has no "Stop If True"
    /// for a color scale. Emits a UserWarning when enabled.
    fn set_stop_if_true(&mut self, py: Python<'_>, enable: bool) -> PyResult<()> {
        if enable {
            warn_stop_if_true_ignored(py, "a color scale")?;
        }
        self.inner = self.inner.clone().set_stop_if_true(enable);
        Ok(())
    }
}

// -------------------- 3 Color Scale --------------------

#[pyclass]
struct ConditionalFormat3ColorScale {
    inner: rcf::ConditionalFormat3ColorScale,
}

#[pymethods]
impl ConditionalFormat3ColorScale {
    #[new]
    fn new() -> Self {
        ConditionalFormat3ColorScale {
            inner: rcf::ConditionalFormat3ColorScale::new(),
        }
    }

    fn set_minimum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_minimum(parsed, val);
        Ok(())
    }

    fn set_midpoint(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_midpoint(parsed, val);
        Ok(())
    }

    fn set_maximum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_maximum(parsed, val);
        Ok(())
    }

    fn set_minimum_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_minimum_color(parsed);
        Ok(())
    }

    fn set_midpoint_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_midpoint_color(parsed);
        Ok(())
    }

    fn set_maximum_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_maximum_color(parsed);
        Ok(())
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    /// Accepted for symmetry but has no effect: Excel has no "Stop If True"
    /// for a color scale. Emits a UserWarning when enabled.
    fn set_stop_if_true(&mut self, py: Python<'_>, enable: bool) -> PyResult<()> {
        if enable {
            warn_stop_if_true_ignored(py, "a color scale")?;
        }
        self.inner = self.inner.clone().set_stop_if_true(enable);
        Ok(())
    }
}

// -------------------- Data Bar --------------------

#[pyclass]
struct ConditionalFormatDataBar {
    inner: rcf::ConditionalFormatDataBar,
}

#[pymethods]
impl ConditionalFormatDataBar {
    #[new]
    fn new() -> Self {
        ConditionalFormatDataBar {
            inner: rcf::ConditionalFormatDataBar::new(),
        }
    }

    fn set_minimum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_minimum(parsed, val);
        Ok(())
    }

    fn set_maximum(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_maximum(parsed, val);
        Ok(())
    }

    fn set_fill_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_fill_color(parsed);
        Ok(())
    }

    fn set_border_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_border_color(parsed);
        Ok(())
    }

    fn set_negative_fill_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_negative_fill_color(parsed);
        Ok(())
    }

    fn set_negative_border_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_negative_border_color(parsed);
        Ok(())
    }

    fn set_axis_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_axis_color(parsed);
        Ok(())
    }

    fn set_solid_fill(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_solid_fill(enable);
    }

    fn set_border_off(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_border_off(enable);
    }

    fn set_bar_only(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_bar_only(enable);
    }

    // One of context, left_to_right, right_to_left.
    fn set_direction(&mut self, direction: &str) -> PyResult<()> {
        let parsed = parse_bar_direction(direction)?;
        self.inner = self.inner.clone().set_direction(parsed);
        Ok(())
    }

    // One of automatic, midpoint, none.
    fn set_axis_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_bar_axis(position)?;
        self.inner = self.inner.clone().set_axis_position(parsed);
        Ok(())
    }

    fn use_classic_style(&mut self) {
        self.inner = self.inner.clone().use_classic_style();
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    /// Accepted for symmetry but has no effect: Excel has no "Stop If True"
    /// for a data bar. Emits a UserWarning when enabled.
    fn set_stop_if_true(&mut self, py: Python<'_>, enable: bool) -> PyResult<()> {
        if enable {
            warn_stop_if_true_ignored(py, "a data bar")?;
        }
        self.inner = self.inner.clone().set_stop_if_true(enable);
        Ok(())
    }
}

// -------------------- Icon Set --------------------
//
// Two classes, matching upstream's shape: ConditionalFormatCustomIcon
// overrides a single icon's threshold/type/direction within a set,
// ConditionalFormatIconSet.set_icons() takes a list of them to override
// the defaults set_icon_type() assigns. Neither has set_format() --
// same as color scales and data bars, Excel renders these from the
// icon/threshold definitions themselves, not from a format record.

#[pyclass]
struct ConditionalFormatCustomIcon {
    inner: rcf::ConditionalFormatCustomIcon,
}

#[pymethods]
impl ConditionalFormatCustomIcon {
    #[new]
    fn new() -> Self {
        ConditionalFormatCustomIcon {
            inner: rcf::ConditionalFormatCustomIcon::new(),
        }
    }

    /// Sets the threshold at which this icon starts applying. Same
    /// rule_type strings as set_minimum()/set_maximum() elsewhere:
    /// automatic, lowest/min, highest/max, number, percent, percentile,
    /// formula -- though upstream silently ignores rule_type="highest"
    /// here specifically (not settable per-icon) and clamps
    /// percent/percentile values outside 0-100 with an eprintln rather
    /// than an error, so out-of-range values won't raise, they'll just
    /// not take effect. Not re-validated here since it isn't a hard
    /// error upstream either -- see set_icon_type() below for a case
    /// where this binding does add its own validation.
    fn set_rule(&mut self, rule_type: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_cf_type(rule_type)?;
        let val = cf_value(value)?;
        self.inner = self.inner.clone().set_rule(parsed, val);
        Ok(())
    }

    /// Overrides this icon's image with one from a different icon set.
    /// index must be within the icon_type's own icon count (0-2 for a
    /// 3-icon set, 0-3 for 4-icon, 0-4 for 5-icon) -- upstream checks
    /// this itself and prints a warning to stderr rather than raising
    /// on an out-of-range index (invisible from Python), so this
    /// binding validates first and raises a clean ValueError instead.
    fn set_icon_type(&mut self, icon_type: &str, index: u8) -> PyResult<()> {
        let parsed = parse_icon_type(icon_type)?;
        let max_index: u8 = match parsed {
            rcf::ConditionalFormatIconType::ThreeArrows
            | rcf::ConditionalFormatIconType::ThreeArrowsGray
            | rcf::ConditionalFormatIconType::ThreeFlags
            | rcf::ConditionalFormatIconType::ThreeTrafficLights
            | rcf::ConditionalFormatIconType::ThreeTrafficLightsWithRim
            | rcf::ConditionalFormatIconType::ThreeSigns
            | rcf::ConditionalFormatIconType::ThreeSymbolsCircled
            | rcf::ConditionalFormatIconType::ThreeSymbols
            | rcf::ConditionalFormatIconType::ThreeStars
            | rcf::ConditionalFormatIconType::ThreeTriangles => 2,
            rcf::ConditionalFormatIconType::FourArrows
            | rcf::ConditionalFormatIconType::FourArrowsGray
            | rcf::ConditionalFormatIconType::FourRedToBlack
            | rcf::ConditionalFormatIconType::FourHistograms
            | rcf::ConditionalFormatIconType::FourTrafficLights => 3,
            rcf::ConditionalFormatIconType::FiveArrows
            | rcf::ConditionalFormatIconType::FiveArrowsGray
            | rcf::ConditionalFormatIconType::FiveHistograms
            | rcf::ConditionalFormatIconType::FiveQuadrants
            | rcf::ConditionalFormatIconType::FiveBoxes => 4,
        };
        if index > max_index {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "set_icon_type(): index {index} is out of range for '{icon_type}', \
                 which has icons indexed 0-{max_index}"
            )));
        }
        self.inner = self.inner.clone().set_icon_type(parsed, index);
        Ok(())
    }

    /// Hides this icon entirely (the cell still gets the conditional
    /// format's other effects, just no icon for this threshold).
    fn set_no_icon(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_no_icon(enable);
    }

    /// Changes this threshold's comparison from ">=" (Excel's default)
    /// to ">".
    fn set_greater_than(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_greater_than(enable);
    }
}

#[pyclass]
struct ConditionalFormatIconSet {
    inner: rcf::ConditionalFormatIconSet,
}

#[pymethods]
impl ConditionalFormatIconSet {
    /// rust_xlsxwriter's own ConditionalFormatIconSet::new() leaves its
    /// internal icons list empty, and add_conditional_format()'s
    /// validate() requires that list to have exactly 3/4/5 entries
    /// matching the icon type (confirmed against conditional_format.rs)
    /// -- so a freshly-constructed icon set fails validation even with
    /// every setting left at its default, unless set_icon_type() is
    /// called at least once first (which is what actually populates
    /// the default icons). That's a real, easy-to-hit gotcha upstream,
    /// not a deliberate opt-in step -- worked around here by calling
    /// set_icon_type() with upstream's own default (ThreeTrafficLights)
    /// immediately, so this binding's default constructor is valid on
    /// its own, the way a caller would reasonably expect. Doesn't
    /// change the resulting XML: the icon_type value is identical to
    /// what an uncalled default would be, so the writer's
    /// omit-iconSet-attribute-for-the-default-type behaviour is
    /// unaffected -- only self.icons gets populated.
    #[new]
    fn new() -> Self {
        ConditionalFormatIconSet {
            inner: rcf::ConditionalFormatIconSet::new()
                .set_icon_type(rcf::ConditionalFormatIconType::ThreeTrafficLights),
        }
    }

    /// One of: three_arrows, three_arrows_gray, three_flags,
    /// three_traffic_lights, three_traffic_lights_with_rim, three_signs,
    /// three_symbols_circled, three_symbols, three_stars,
    /// three_triangles, four_arrows, four_arrows_gray,
    /// four_red_to_black, four_histograms, four_traffic_lights,
    /// five_arrows, five_arrows_gray, five_histograms, five_quadrants,
    /// five_boxes. Defaults to three_traffic_lights if never called.
    /// Also sets default 0/33/67 (3-icon), 0/25/50/75 (4-icon), or
    /// 0/20/40/60/80 (5-icon) percent thresholds -- override individual
    /// thresholds afterward with set_icons().
    fn set_icon_type(&mut self, icon_type: &str) -> PyResult<()> {
        let parsed = parse_icon_type(icon_type)?;
        self.inner = self.inner.clone().set_icon_type(parsed);
        Ok(())
    }

    /// Reverses icon order (lowest value gets the icon normally used
    /// for the highest, and vice versa). Off by default.
    fn reverse_icons(&mut self, enable: bool) {
        self.inner = self.inner.clone().reverse_icons(enable);
    }

    /// Shows only the icons, hiding the cell's own value. Off by
    /// default.
    fn show_icons_only(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_icons_only(enable);
    }

    /// Overrides individual icons/thresholds from what set_icon_type()
    /// assigned by default. The list length should match the icon
    /// count for the current icon_type (3, 4, or 5) -- upstream doesn't
    /// enforce this itself, so passing the wrong count isn't rejected
    /// here either, but a mismatched list produces an inconsistent
    /// icon set in Excel.
    fn set_icons(&mut self, icons: Vec<PyRef<'_, ConditionalFormatCustomIcon>>) {
        let inner_icons: Vec<rcf::ConditionalFormatCustomIcon> =
            icons.iter().map(|i| i.inner.clone()).collect();
        self.inner = self.inner.clone().set_icons(&inner_icons);
    }

    fn set_multi_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_multi_range(range);
    }

    /// Accepted for symmetry but has no effect: Excel has no "Stop If True"
    /// for an icon set. Emits a UserWarning when enabled.
    fn set_stop_if_true(&mut self, py: Python<'_>, enable: bool) -> PyResult<()> {
        if enable {
            warn_stop_if_true_ignored(py, "an icon set")?;
        }
        self.inner = self.inner.clone().set_stop_if_true(enable);
        Ok(())
    }
}

// -------------------- dispatch --------------------
// Worksheet::add_conditional_format is generic over the ConditionalFormat
// trait, and a #[pyclass] can't be generic, so the concrete type has to be
// recovered by trying each downcast in turn. Pulling the matched value out
// into this enum first keeps the downcast chain in a plain function (no
// `self`, so a local macro_rules is safe) and leaves the call site as one
// short match.
enum AnyCf {
    Cell(rcf::ConditionalFormatCell),
    Blank(rcf::ConditionalFormatBlank),
    Duplicate(rcf::ConditionalFormatDuplicate),
    ErrorCf(rcf::ConditionalFormatError),
    Formula(rcf::ConditionalFormatFormula),
    Average(rcf::ConditionalFormatAverage),
    Top(rcf::ConditionalFormatTop),
    Text(rcf::ConditionalFormatText),
    Date(rcf::ConditionalFormatDate),
    Scale2(rcf::ConditionalFormat2ColorScale),
    Scale3(rcf::ConditionalFormat3ColorScale),
    DataBar(rcf::ConditionalFormatDataBar),
    IconSet(rcf::ConditionalFormatIconSet),
}

macro_rules! try_downcast_cf {
    ($obj:expr, $py_ty:ty, $variant:ident) => {
        if let Ok(found) = $obj.downcast::<$py_ty>() {
            return Ok(AnyCf::$variant(found.borrow().inner.clone()));
        }
    };
}

fn extract_cf(cf: &Bound<'_, PyAny>) -> PyResult<AnyCf> {
    try_downcast_cf!(cf, ConditionalFormatCell, Cell);
    try_downcast_cf!(cf, ConditionalFormatBlank, Blank);
    try_downcast_cf!(cf, ConditionalFormatDuplicate, Duplicate);
    try_downcast_cf!(cf, ConditionalFormatError, ErrorCf);
    try_downcast_cf!(cf, ConditionalFormatFormula, Formula);
    try_downcast_cf!(cf, ConditionalFormatAverage, Average);
    try_downcast_cf!(cf, ConditionalFormatTop, Top);
    try_downcast_cf!(cf, ConditionalFormatText, Text);
    try_downcast_cf!(cf, ConditionalFormatDate, Date);
    try_downcast_cf!(cf, ConditionalFormat2ColorScale, Scale2);
    try_downcast_cf!(cf, ConditionalFormat3ColorScale, Scale3);
    try_downcast_cf!(cf, ConditionalFormatDataBar, DataBar);
    try_downcast_cf!(cf, ConditionalFormatIconSet, IconSet);
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
        "add_conditional_format() expects a ConditionalFormat* object",
    ))
}

// ============================================
// SPARKLINES
// ============================================
// One pyclass, unlike conditional formatting: upstream's add_sparkline and
// add_sparkline_group both take a concrete &Sparkline rather than being
// generic over a trait, so no downcast chain is needed.
//
// Same aliasing approach as the conditional formats above -- our pyclass is
// plain `Sparkline`, upstream's is always `rsl::Sparkline`, so the two
// cannot collide inside the pymethods-generated submodule. ChartEmptyCells
// lives in the chart module rather than the sparkline one.
use rust_xlsxwriter::chart as rch;
use rust_xlsxwriter::sparkline as rsl;

fn parse_sparkline_type(name: &str) -> PyResult<rsl::SparklineType> {
    use rsl::SparklineType as T;
    match name.to_ascii_lowercase().as_str() {
        "line" => Ok(T::Line),
        "column" => Ok(T::Column),
        // Upstream spells this WinLose, not WinLoss.
        "win_lose" | "win_loss" => Ok(T::WinLose),
        other => Err(cf_type_err(
            "sparkline type",
            other,
            "line, column, win_lose",
        )),
    }
}

fn parse_empty_cells(name: &str) -> PyResult<rch::ChartEmptyCells> {
    use rch::ChartEmptyCells as E;
    match name.to_ascii_lowercase().as_str() {
        // The variant is Gaps, not Gap.
        "gaps" => Ok(E::Gaps),
        "zero" => Ok(E::Zero),
        "connected" => Ok(E::Connected),
        other => Err(cf_type_err(
            "empty cells option",
            other,
            "gaps, zero, connected",
        )),
    }
}

#[pyclass]
struct Sparkline {
    inner: rsl::Sparkline,
}

#[pymethods]
impl Sparkline {
    #[new]
    fn new() -> Self {
        Sparkline {
            inner: rsl::Sparkline::new(),
        }
    }

    // Range of the data the sparkline plots, e.g. "Sheet1!A1:E1".
    fn set_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_range(range);
    }

    // Optional range of dates giving the sparkline a date axis.
    fn set_date_range(&mut self, range: &str) {
        self.inner = self.inner.clone().set_date_range(range);
    }

    // One of line, column, win_lose.
    fn set_type(&mut self, sparkline_type: &str) -> PyResult<()> {
        let parsed = parse_sparkline_type(sparkline_type)?;
        self.inner = self.inner.clone().set_type(parsed);
        Ok(())
    }

    fn show_high_point(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_high_point(enable);
    }

    fn show_low_point(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_low_point(enable);
    }

    fn show_first_point(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_first_point(enable);
    }

    fn show_last_point(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_last_point(enable);
    }

    fn show_negative_points(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_negative_points(enable);
    }

    fn show_markers(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_markers(enable);
    }

    fn show_axis(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_axis(enable);
    }

    fn show_hidden_data(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_hidden_data(enable);
    }

    // One of gaps, zero, connected.
    fn show_empty_cells_as(&mut self, option: &str) -> PyResult<()> {
        let parsed = parse_empty_cells(option)?;
        self.inner = self.inner.clone().show_empty_cells_as(parsed);
        Ok(())
    }

    fn set_right_to_left(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_right_to_left(enable);
    }

    fn set_column_order(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_column_order(enable);
    }

    fn set_sparkline_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_sparkline_color(parsed);
        Ok(())
    }

    fn set_high_point_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_high_point_color(parsed);
        Ok(())
    }

    fn set_low_point_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_low_point_color(parsed);
        Ok(())
    }

    fn set_first_point_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_first_point_color(parsed);
        Ok(())
    }

    fn set_last_point_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_last_point_color(parsed);
        Ok(())
    }

    fn set_negative_points_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_negative_points_color(parsed);
        Ok(())
    }

    fn set_markers_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner = self.inner.clone().set_markers_color(parsed);
        Ok(())
    }

    fn set_line_weight(&mut self, weight: f64) {
        self.inner = self.inner.clone().set_line_weight(weight);
    }

    fn set_custom_max(&mut self, max: f64) {
        self.inner = self.inner.clone().set_custom_max(max);
    }

    fn set_custom_min(&mut self, min: f64) {
        self.inner = self.inner.clone().set_custom_min(min);
    }

    // Scale the group's maximum to the largest value across the whole
    // group rather than per sparkline.
    fn set_group_max(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_group_max(enable);
    }

    fn set_group_min(&mut self, enable: bool) {
        self.inner = self.inner.clone().set_group_min(enable);
    }

    fn set_style(&mut self, style: u8) {
        self.inner = self.inner.clone().set_style(style);
    }
}

// ============================================
// CHARTS (part 1: Chart, ChartSeries, insert_chart)
// ============================================
// Reuses the `rch` alias introduced by the sparkline section above.
//
// Two upstream facts shape this API.
//
// First, ChartAxis, ChartTitle and ChartLegend have pub(crate)
// constructors, so they cannot exist as separate Python objects. They are
// reached through Chart::x_axis(), title() and legend(), which hand back
// &mut references, so the options are flattened onto Chart itself as
// set_x_axis_*, set_title_* and set_legend_* methods.
//
// Second, Chart does NOT derive Clone (ChartSeries does). That rules out
// the alternative of collecting series and pushing them at insert time:
// pushing would mutate the only copy of the chart, so inserting the same
// Chart twice would silently duplicate its series, and there is no
// remove_series to undo it. Series are therefore attached explicitly with
// chart.push_series(series), which maps 1:1 onto upstream and makes any
// duplication the caller's visible choice.
//
// Unlike the conditional formats and sparklines, these upstream setters
// take &mut self and return &mut Self rather than consuming self, so no
// clone-and-reassign dance is needed.

fn parse_chart_type(name: &str) -> PyResult<rch::ChartType> {
    use rch::ChartType as T;
    match name.to_ascii_lowercase().as_str() {
        "area" => Ok(T::Area),
        "area_stacked" => Ok(T::AreaStacked),
        "area_percent_stacked" => Ok(T::AreaPercentStacked),
        "bar" => Ok(T::Bar),
        "bar_stacked" => Ok(T::BarStacked),
        "bar_percent_stacked" => Ok(T::BarPercentStacked),
        "column" => Ok(T::Column),
        "column_stacked" => Ok(T::ColumnStacked),
        "column_percent_stacked" => Ok(T::ColumnPercentStacked),
        "doughnut" => Ok(T::Doughnut),
        "line" => Ok(T::Line),
        "line_stacked" => Ok(T::LineStacked),
        "line_percent_stacked" => Ok(T::LinePercentStacked),
        "pie" => Ok(T::Pie),
        "radar" => Ok(T::Radar),
        "radar_with_markers" => Ok(T::RadarWithMarkers),
        "radar_filled" => Ok(T::RadarFilled),
        "scatter" => Ok(T::Scatter),
        "scatter_straight" => Ok(T::ScatterStraight),
        "scatter_straight_with_markers" => Ok(T::ScatterStraightWithMarkers),
        "scatter_smooth" => Ok(T::ScatterSmooth),
        "scatter_smooth_with_markers" => Ok(T::ScatterSmoothWithMarkers),
        "stock" => Ok(T::Stock),
        other => Err(cf_type_err(
            "chart type",
            other,
            "area, area_stacked, area_percent_stacked, bar, bar_stacked, \
             bar_percent_stacked, column, column_stacked, \
             column_percent_stacked, doughnut, line, line_stacked, \
             line_percent_stacked, pie, radar, radar_with_markers, \
             radar_filled, scatter, scatter_straight, \
             scatter_straight_with_markers, scatter_smooth, \
             scatter_smooth_with_markers, stock",
        )),
    }
}

// Only five positions exist upstream. There is no OverlayRight or
// OverlayLeft: overlaying is a separate set_legend_overlay() toggle.
fn parse_legend_position(name: &str) -> PyResult<rch::ChartLegendPosition> {
    use rch::ChartLegendPosition as P;
    match name.to_ascii_lowercase().as_str() {
        "right" => Ok(P::Right),
        "left" => Ok(P::Left),
        "top" => Ok(P::Top),
        "bottom" => Ok(P::Bottom),
        "top_right" => Ok(P::TopRight),
        other => Err(cf_type_err(
            "legend position",
            other,
            "right, left, top, bottom, top_right",
        )),
    }
}

// -------------------- ChartSeries --------------------

#[pyclass]
struct ChartSeries {
    inner: rch::ChartSeries,
    // Whether the caller set these explicitly. Chart.push_series() needs to
    // know, so it can re-apply a chart-type default only where the caller
    // did not make a choice of their own.
    marker_set: bool,
    format_set: bool,
}

#[pymethods]
impl ChartSeries {
    #[new]
    fn new() -> Self {
        ChartSeries {
            inner: rch::ChartSeries::new(),
            marker_set: false,
            format_set: false,
        }
    }

    // Range holding the series values, e.g. "Sheet1!$B$1:$B$5".
    fn set_values(&mut self, range: &str) {
        self.inner.set_values(range);
    }

    // Range holding the category (x axis) labels.
    fn set_categories(&mut self, range: &str) {
        self.inner.set_categories(range);
    }

    // Either a literal name or a range reference holding one.
    fn set_name(&mut self, name: &str) {
        self.inner.set_name(name);
    }

    fn set_secondary_axis(&mut self, enable: bool) {
        self.inner.set_secondary_axis(enable);
    }

    fn set_overlap(&mut self, overlap: i8) {
        self.inner.set_overlap(overlap);
    }

    fn set_gap(&mut self, gap: u16) {
        self.inner.set_gap(gap);
    }

    fn set_smooth(&mut self, enable: bool) {
        self.inner.set_smooth(enable);
    }

    fn set_invert_if_negative(&mut self) {
        self.inner.set_invert_if_negative();
    }

    fn set_invert_if_negative_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner.set_invert_if_negative_color(parsed);
        Ok(())
    }

    fn delete_from_legend(&mut self, enable: bool) {
        self.inner.delete_from_legend(enable);
    }

    // One color per point, mainly useful for pie and doughnut charts.
    // Vec<String> rather than Vec<&str>: PyO3 0.22 cannot extract the
    // latter.
    fn set_point_colors(&mut self, colors: Vec<String>) -> PyResult<()> {
        let mut parsed = Vec::with_capacity(colors.len());
        for color in &colors {
            parsed.push(parse_color(color)?);
        }
        self.inner.set_point_colors(&parsed);
        Ok(())
    }

    // Generic over IntoChartFormat upstream, which is implemented for
    // &mut ChartFormat, so this needs an owned mutable clone.
    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_format(&mut fmt);
        self.format_set = true;
    }

    fn set_marker(&mut self, marker: &ChartMarker) {
        self.inner.set_marker(&marker.inner);
        self.marker_set = true;
    }

    fn set_trendline(&mut self, trendline: &ChartTrendline) {
        self.inner.set_trendline(&trendline.inner);
    }

    fn set_data_label(&mut self, data_label: &ChartDataLabel) {
        self.inner.set_data_label(&data_label.inner);
    }

    // One label per point. Labels meant to differ from the series default
    // should have had to_custom() called on them.
    fn set_custom_data_labels(&mut self, py: Python<'_>, labels: Vec<Py<ChartDataLabel>>) {
        let mut owned = Vec::with_capacity(labels.len());
        for label in &labels {
            let borrowed = label.borrow(py);
            owned.push(borrowed.inner.clone());
        }
        self.inner.set_custom_data_labels(&owned);
    }

    // Length must match the series' number of data points; an
    // unformatted ChartPoint() for any point you want left alone.
    fn set_points(&mut self, py: Python<'_>, points: Vec<Py<ChartPoint>>) {
        let mut owned = Vec::with_capacity(points.len());
        for point in &points {
            let borrowed = point.borrow(py);
            owned.push(borrowed.inner.clone());
        }
        self.inner.set_points(&owned);
    }

    // Vertical error bars. Real upstream behavior, confirmed against
    // source: only Scatter charts serialize both x and y error bars with
    // a real <c:errDir> telling Excel which axis they're on. Every other
    // chart type goes through a generic path that honors y_error_bars
    // alone (with errDir="y") -- except Bar, which honors x_error_bars
    // alone instead (with no errDir at all, since a Bar chart only has
    // one value axis), and Column, the mirror image of Bar (y_error_bars
    // alone, no errDir). In each of those cases the "wrong" axis's error
    // bars set here are silently dropped, not a binding bug.
    fn set_y_error_bars(&mut self, error_bars: &ChartErrorBars) {
        self.inner.set_y_error_bars(&error_bars.inner);
    }

    // Horizontal error bars -- see set_y_error_bars() above for the full
    // per-chart-type behavior. Only Scatter and Bar charts honor these.
    fn set_x_error_bars(&mut self, error_bars: &ChartErrorBars) {
        self.inner.set_x_error_bars(&error_bars.inner);
    }
}

// -----------------------------------------------------------------------
// -----------------------------------------------------------------------
// ChartLayout
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartLayout {
    inner: rch::ChartLayout,
}

#[pymethods]
impl ChartLayout {
    #[new]
    fn new() -> Self {
        ChartLayout {
            inner: rch::ChartLayout::new(),
        }
    }

    // x_offset/y_offset: 0.0 < value <= 1.0. Upstream silently ignores
    // (with an eprintln!) an out-of-range value rather than raising --
    // not second-guessed here either.
    fn set_offset(&mut self, x_offset: f64, y_offset: f64) {
        self.inner = self.inner.clone().set_offset(x_offset, y_offset);
    }

    // width/height: 0.0 < value <= 1.0. Only meaningful for plot-area
    // and legend layouts -- for title/other text objects the size comes
    // from the font instead. Same silent-ignore behavior on an
    // out-of-range value as set_offset() above.
    fn set_dimensions(&mut self, width: f64, height: f64) {
        self.inner = self.inner.clone().set_dimensions(width, height);
    }
}

// -----------------------------------------------------------------------
// ChartPoint
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartPoint {
    inner: rch::ChartPoint,
}

#[pymethods]
impl ChartPoint {
    #[new]
    fn new() -> Self {
        ChartPoint {
            inner: rch::ChartPoint::new(),
        }
    }

    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner = self.inner.clone().set_format(&mut fmt);
    }
}

// -----------------------------------------------------------------------
// ChartDataTable
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartDataTable {
    inner: rch::ChartDataTable,
}

#[pymethods]
impl ChartDataTable {
    #[new]
    fn new() -> Self {
        ChartDataTable {
            inner: rch::ChartDataTable::new(),
        }
    }

    // All four border/key toggles below default to upstream's own
    // defaults: horizontal/vertical/outline borders on, legend keys off.

    fn show_horizontal_borders(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_horizontal_borders(enable);
    }

    fn show_vertical_borders(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_vertical_borders(enable);
    }

    fn show_outline_borders(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_outline_borders(enable);
    }

    fn show_legend_keys(&mut self, enable: bool) {
        self.inner = self.inner.clone().show_legend_keys(enable);
    }

    fn set_font(&mut self, font: &ChartFont) {
        self.inner = self.inner.clone().set_font(&font.inner);
    }

    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner = self.inner.clone().set_format(&mut fmt);
    }
}

// -----------------------------------------------------------------------
// ChartErrorBars
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartErrorBars {
    inner: rch::ChartErrorBars,
}

#[pymethods]
impl ChartErrorBars {
    #[new]
    fn new() -> Self {
        ChartErrorBars {
            inner: rch::ChartErrorBars::new(),
        }
    }

    // StandardError is upstream's own default -- exposed anyway so a
    // caller can switch back to it after trying another type on the same
    // instance, rather than needing to construct a fresh one.
    fn set_type_standard_error(&mut self) {
        self.inner.set_type(rch::ChartErrorBarsType::StandardError);
    }

    // Upstream requires value > 0.0 and just eprintln!()s + no-ops on a
    // bad value rather than returning an error -- we don't second-guess
    // that here, a bad value just silently has no effect, matching
    // upstream exactly.
    fn set_type_fixed_value(&mut self, value: f64) {
        self.inner
            .set_type(rch::ChartErrorBarsType::FixedValue(value));
    }

    // Upstream requires value >= 0.0, same silent-no-op behavior on a bad
    // value as set_type_fixed_value above.
    fn set_type_percentage(&mut self, value: f64) {
        self.inner
            .set_type(rch::ChartErrorBarsType::Percentage(value));
    }

    // Upstream requires value >= 0.0, same silent-no-op behavior as above.
    fn set_type_standard_deviation(&mut self, value: f64) {
        self.inner
            .set_type(rch::ChartErrorBarsType::StandardDeviation(value));
    }

    // plus_range/minus_range are worksheet range strings, e.g.
    // "Sheet1!$B$1:$B$5" -- a single-cell range is repeated for every
    // point, matching FixedValue's behavior.
    fn set_type_custom(&mut self, plus_range: &str, minus_range: &str) {
        self.inner.set_type(rch::ChartErrorBarsType::Custom(
            rch::ChartRange::new_from_string(plus_range),
            rch::ChartRange::new_from_string(minus_range),
        ));
    }

    // One of both, minus, plus.
    fn set_direction(&mut self, direction: &str) -> PyResult<()> {
        let parsed = parse_error_bars_direction(direction)?;
        self.inner.set_direction(parsed);
        Ok(())
    }

    fn set_end_cap(&mut self, enable: bool) {
        self.inner.set_end_cap(enable);
    }

    // Excel only supports ChartFormat::set_line() on error bars -- any
    // other formatting set here is silently ignored by Excel, matching
    // upstream's own doc comment.
    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_format(&mut fmt);
    }
}

fn parse_error_bars_direction(name: &str) -> PyResult<rch::ChartErrorBarsDirection> {
    use rch::ChartErrorBarsDirection as D;
    match name.to_ascii_lowercase().as_str() {
        "both" => Ok(D::Both),
        "minus" => Ok(D::Minus),
        "plus" => Ok(D::Plus),
        other => Err(cf_type_err(
            "error bars direction",
            other,
            "both, minus, plus",
        )),
    }
}

fn parse_axis_label_position(name: &str) -> PyResult<rch::ChartAxisLabelPosition> {
    use rch::ChartAxisLabelPosition as P;
    match name.to_ascii_lowercase().as_str() {
        "next_to" => Ok(P::NextTo),
        "high" => Ok(P::High),
        "low" => Ok(P::Low),
        "none" => Ok(P::None),
        other => Err(cf_type_err(
            "axis label position",
            other,
            "next_to, high, low, none",
        )),
    }
}

fn parse_axis_label_alignment(name: &str) -> PyResult<rch::ChartAxisLabelAlignment> {
    use rch::ChartAxisLabelAlignment as A;
    match name.to_ascii_lowercase().as_str() {
        "center" => Ok(A::Center),
        "left" => Ok(A::Left),
        "right" => Ok(A::Right),
        other => Err(cf_type_err(
            "axis label alignment",
            other,
            "center, left, right",
        )),
    }
}

fn parse_axis_tick_type(name: &str) -> PyResult<rch::ChartAxisTickType> {
    use rch::ChartAxisTickType as T;
    match name.to_ascii_lowercase().as_str() {
        "none" => Ok(T::None),
        "inside" => Ok(T::Inside),
        "outside" => Ok(T::Outside),
        "cross" => Ok(T::Cross),
        other => Err(cf_type_err(
            "axis tick type",
            other,
            "none, inside, outside, cross",
        )),
    }
}

fn parse_axis_date_unit_type(name: &str) -> PyResult<rch::ChartAxisDateUnitType> {
    use rch::ChartAxisDateUnitType as U;
    match name.to_ascii_lowercase().as_str() {
        "days" => Ok(U::Days),
        "months" => Ok(U::Months),
        "years" => Ok(U::Years),
        other => Err(cf_type_err(
            "axis date unit type",
            other,
            "days, months, years",
        )),
    }
}

fn parse_axis_display_unit_type(name: &str) -> PyResult<rch::ChartAxisDisplayUnitType> {
    use rch::ChartAxisDisplayUnitType as U;
    match name.to_ascii_lowercase().as_str() {
        "none" => Ok(U::None),
        "hundreds" => Ok(U::Hundreds),
        "thousands" => Ok(U::Thousands),
        "ten_thousands" => Ok(U::TenThousands),
        "hundred_thousands" => Ok(U::HundredThousands),
        "millions" => Ok(U::Millions),
        "ten_millions" => Ok(U::TenMillions),
        "hundred_millions" => Ok(U::HundredMillions),
        "billions" => Ok(U::Billions),
        "trillions" => Ok(U::Trillions),
        other => Err(cf_type_err(
            "axis display unit type",
            other,
            "none, hundreds, thousands, ten_thousands, hundred_thousands, \
             millions, ten_millions, hundred_millions, billions, trillions",
        )),
    }
}

// value is "automatic"/"min"/"max" (string), a category-index int, or an
// axis-value float -- upstream's ChartAxisCrossing has two payload
// variants alongside the three plain ones, disambiguated here by
// Python type (int vs float) rather than a keyword.
fn parse_object_movement(name: &str) -> PyResult<rust_xlsxwriter::ObjectMovement> {
    use rust_xlsxwriter::ObjectMovement as M;
    match name {
        "move_and_size_with_cells" => Ok(M::MoveAndSizeWithCells),
        "move_but_dont_size_with_cells" => Ok(M::MoveButDontSizeWithCells),
        "dont_move_or_size_with_cells" => Ok(M::DontMoveOrSizeWithCells),
        "move_and_size_with_cells_after" => Ok(M::MoveAndSizeWithCellsAfter),
        other => Err(cf_type_err(
            "object movement",
            other,
            "move_and_size_with_cells, move_but_dont_size_with_cells, \
             dont_move_or_size_with_cells, move_and_size_with_cells_after",
        )),
    }
}

fn parse_chart_gradient_fill_type(name: &str) -> PyResult<rch::ChartGradientFillType> {
    use rch::ChartGradientFillType as T;
    match name.to_ascii_lowercase().as_str() {
        "linear" => Ok(T::Linear),
        "radial" => Ok(T::Radial),
        "rectangular" => Ok(T::Rectangular),
        "path" => Ok(T::Path),
        other => Err(cf_type_err(
            "chart gradient fill type",
            other,
            "linear, radial, rectangular, path",
        )),
    }
}

fn parse_chart_pattern_fill_type(name: &str) -> PyResult<rch::ChartPatternFillType> {
    use rch::ChartPatternFillType as T;
    let parsed = match name.to_ascii_lowercase().as_str() {
        "dotted_5_percent" => T::Dotted5Percent,
        "dotted_10_percent" => T::Dotted10Percent,
        "dotted_20_percent" => T::Dotted20Percent,
        "dotted_25_percent" => T::Dotted25Percent,
        "dotted_30_percent" => T::Dotted30Percent,
        "dotted_40_percent" => T::Dotted40Percent,
        "dotted_50_percent" => T::Dotted50Percent,
        "dotted_60_percent" => T::Dotted60Percent,
        "dotted_70_percent" => T::Dotted70Percent,
        "dotted_75_percent" => T::Dotted75Percent,
        "dotted_80_percent" => T::Dotted80Percent,
        "dotted_90_percent" => T::Dotted90Percent,
        "diagonal_stripes_light_downwards" => T::DiagonalStripesLightDownwards,
        "diagonal_stripes_light_upwards" => T::DiagonalStripesLightUpwards,
        "diagonal_stripes_dark_downwards" => T::DiagonalStripesDarkDownwards,
        "diagonal_stripes_dark_upwards" => T::DiagonalStripesDarkUpwards,
        "diagonal_stripes_wide_downwards" => T::DiagonalStripesWideDownwards,
        "diagonal_stripes_wide_upwards" => T::DiagonalStripesWideUpwards,
        "vertical_stripes_light" => T::VerticalStripesLight,
        "horizontal_stripes_light" => T::HorizontalStripesLight,
        "vertical_stripes_narrow" => T::VerticalStripesNarrow,
        "horizontal_stripes_narrow" => T::HorizontalStripesNarrow,
        "vertical_stripes_dark" => T::VerticalStripesDark,
        "horizontal_stripes_dark" => T::HorizontalStripesDark,
        "stripes_backslashes" => T::StripesBackslashes,
        "stripes_forward_slashes" => T::StripesForwardSlashes,
        "horizontal_stripes_alternating" => T::HorizontalStripesAlternating,
        "vertical_stripes_alternating" => T::VerticalStripesAlternating,
        "small_confetti" => T::SmallConfetti,
        "large_confetti" => T::LargeConfetti,
        "zigzag" => T::Zigzag,
        "wave" => T::Wave,
        "diagonal_brick" => T::DiagonalBrick,
        "horizontal_brick" => T::HorizontalBrick,
        "weave" => T::Weave,
        "plaid" => T::Plaid,
        "divot" => T::Divot,
        "dotted_grid" => T::DottedGrid,
        "dotted_diamond" => T::DottedDiamond,
        "shingle" => T::Shingle,
        "trellis" => T::Trellis,
        "sphere" => T::Sphere,
        "small_grid" => T::SmallGrid,
        "large_grid" => T::LargeGrid,
        "small_checkerboard" => T::SmallCheckerboard,
        "large_checkerboard" => T::LargeCheckerboard,
        "outlined_diamond_grid" => T::OutlinedDiamondGrid,
        "solid_diamond_grid" => T::SolidDiamondGrid,
        other => {
            return Err(cf_type_err(
                "chart pattern fill type",
                other,
                "one of the 48 upstream ChartPatternFillType variants, e.g. \
                 dotted_5_percent, diagonal_stripes_light_downwards, \
                 small_checkerboard, trellis, weave, wave, zigzag -- see \
                 rust_xlsxwriter's ChartPatternFillType docs for the full list",
            ))
        }
    };
    Ok(parsed)
}

fn parse_axis_crossing(value: &Bound<'_, PyAny>) -> PyResult<rch::ChartAxisCrossing> {
    use rch::ChartAxisCrossing as C;
    if let Ok(s) = value.extract::<String>() {
        match s.to_ascii_lowercase().as_str() {
            "automatic" => Ok(C::Automatic),
            "min" => Ok(C::Min),
            "max" => Ok(C::Max),
            other => Err(cf_type_err(
                "axis crossing",
                other,
                "automatic, min, max (or pass an int/float directly)",
            )),
        }
    } else if let Ok(n) = value.extract::<u32>() {
        Ok(C::CategoryNumber(n))
    } else if let Ok(f) = value.extract::<f64>() {
        Ok(C::AxisValue(f))
    } else {
        Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "axis crossing must be a string ('automatic'/'min'/'max'), \
             an int (category index), or a float (axis value)",
        ))
    }
}

// Chart types that can show point markers but default to none. This
// mirrors upstream's condition exactly: ScatterStraight, ScatterSmooth,
// Radar, and the three types whose chart_group_type is Line. Stock has its
// own group and is deliberately not included.
fn markers_off_by_default(chart_type: rch::ChartType) -> bool {
    use rch::ChartType as T;
    chart_type == T::ScatterStraight
        || chart_type == T::ScatterSmooth
        || chart_type == T::Line
        || chart_type == T::LineStacked
        || chart_type == T::LinePercentStacked
        || chart_type == T::Radar
}

// -------------------- Chart --------------------

#[pyclass]
struct Chart {
    inner: rch::Chart,
    // Needed by push_series to decide which chart-type defaults apply.
    // ChartType is Copy, so this is a cheap duplicate of what the inner
    // chart already knows but keeps private.
    chart_type: rch::ChartType,
}

#[pymethods]
impl Chart {
    #[new]
    fn new(chart_type: &str) -> PyResult<Self> {
        let parsed = parse_chart_type(chart_type)?;
        Ok(Chart {
            inner: rch::Chart::new(parsed),
            chart_type: parsed,
        })
    }

    // Appends a configured ChartSeries. Called once per series; calling it
    // twice with the same series adds it twice.
    //
    // Deliberately NOT upstream's push_series(). That applies the
    // chart-type defaults after copying the caller's series, so on a line,
    // radar or scatter-straight/smooth chart it overwrites any marker set
    // beforehand with a "none" marker -- silently discarding it. Upstream's
    // intended flow is add_series() then configure, where the defaults land
    // first and the caller's setters win.
    //
    // add_series() hands back a mutable slot with those defaults already
    // applied. Overwriting it with the caller's series restores the right
    // precedence; the two defaults are then re-applied only where the
    // caller made no choice, which is what push_series should have done.
    fn push_series(&mut self, series: &ChartSeries) {
        let chart_type = self.chart_type;
        let slot = self.inner.add_series();
        *slot = series.inner.clone();

        if !series.format_set && chart_type == rch::ChartType::Scatter {
            let mut line = rch::ChartLine::new();
            line.set_width(2.25);
            line.set_hidden(true);
            let mut fmt = rch::ChartFormat::new();
            fmt.set_line(&line);
            slot.set_format(&mut fmt);
        }

        if !series.marker_set && markers_off_by_default(chart_type) {
            let mut marker = rch::ChartMarker::new();
            marker.set_none();
            slot.set_marker(&marker);
        }
    }

    fn set_style(&mut self, style: u8) {
        self.inner.set_style(style);
    }

    fn set_width(&mut self, width: u32) {
        self.inner.set_width(width);
    }

    fn set_height(&mut self, height: u32) {
        self.inner.set_height(height);
    }

    fn set_name(&mut self, name: &str) {
        self.inner.set_name(name);
    }

    fn set_alt_text(&mut self, alt_text: &str) {
        self.inner.set_alt_text(alt_text);
    }

    // Doughnut hole size as a percentage, and pie/doughnut start angle.
    fn set_hole_size(&mut self, hole_size: u8) {
        self.inner.set_hole_size(hole_size);
    }

    fn set_rotation(&mut self, rotation: u16) {
        self.inner.set_rotation(rotation);
    }

    fn show_hidden_data(&mut self) {
        self.inner.show_hidden_data();
    }

    fn show_na_as_empty_cell(&mut self) {
        self.inner.show_na_as_empty_cell();
    }

    // One of gaps, zero, connected.
    fn show_empty_cells_as(&mut self, option: &str) -> PyResult<()> {
        let parsed = parse_empty_cells(option)?;
        self.inner.show_empty_cells_as(parsed);
        Ok(())
    }

    // ---- title ----
    // ChartTitle::new() is pub(crate), so these route through title().

    fn set_title_name(&mut self, name: &str) {
        self.inner.title().set_name(name);
    }

    // Upstream's set_hidden() takes no argument.
    fn set_title_hidden(&mut self) {
        self.inner.title().set_hidden();
    }

    // To position the title over the plot area, also call
    // set_title_overlay(True).
    fn set_title_layout(&mut self, layout: &ChartLayout) {
        self.inner.title().set_layout(&layout.inner);
    }

    fn set_title_overlay(&mut self, enable: bool) {
        self.inner.title().set_overlay(enable);
    }

    // ---- x axis ----

    fn set_x_axis_name(&mut self, name: &str) {
        self.inner.x_axis().set_name(name);
    }

    fn set_x_axis_min(&mut self, min: f64) {
        self.inner.x_axis().set_min(min);
    }

    fn set_x_axis_max(&mut self, max: f64) {
        self.inner.x_axis().set_max(max);
    }

    fn set_x_axis_major_unit(&mut self, value: f64) {
        self.inner.x_axis().set_major_unit(value);
    }

    fn set_x_axis_minor_unit(&mut self, value: f64) {
        self.inner.x_axis().set_minor_unit(value);
    }

    fn set_x_axis_log_base(&mut self, base: u16) {
        self.inner.x_axis().set_log_base(base);
    }

    fn set_x_axis_num_format(&mut self, num_format: &str) {
        self.inner.x_axis().set_num_format(num_format);
    }

    fn set_x_axis_hidden(&mut self, enable: bool) {
        self.inner.x_axis().set_hidden(enable);
    }

    // Upstream's set_reverse() takes no argument.
    fn set_x_axis_reverse(&mut self) {
        self.inner.x_axis().set_reverse();
    }

    fn set_x_axis_major_gridlines(&mut self, enable: bool) {
        self.inner.x_axis().set_major_gridlines(enable);
    }

    fn set_x_axis_minor_gridlines(&mut self, enable: bool) {
        self.inner.x_axis().set_minor_gridlines(enable);
    }

    fn set_x_axis_date_axis(&mut self, enable: bool) {
        self.inner.x_axis().set_date_axis(enable);
    }

    fn set_x_axis_text_axis(&mut self, enable: bool) {
        self.inner.x_axis().set_text_axis(enable);
    }

    // ---- y axis ----

    fn set_y_axis_name(&mut self, name: &str) {
        self.inner.y_axis().set_name(name);
    }

    fn set_y_axis_min(&mut self, min: f64) {
        self.inner.y_axis().set_min(min);
    }

    fn set_y_axis_max(&mut self, max: f64) {
        self.inner.y_axis().set_max(max);
    }

    fn set_y_axis_major_unit(&mut self, value: f64) {
        self.inner.y_axis().set_major_unit(value);
    }

    fn set_y_axis_minor_unit(&mut self, value: f64) {
        self.inner.y_axis().set_minor_unit(value);
    }

    fn set_y_axis_log_base(&mut self, base: u16) {
        self.inner.y_axis().set_log_base(base);
    }

    fn set_y_axis_num_format(&mut self, num_format: &str) {
        self.inner.y_axis().set_num_format(num_format);
    }

    fn set_y_axis_hidden(&mut self, enable: bool) {
        self.inner.y_axis().set_hidden(enable);
    }

    fn set_y_axis_reverse(&mut self) {
        self.inner.y_axis().set_reverse();
    }

    fn set_y_axis_major_gridlines(&mut self, enable: bool) {
        self.inner.y_axis().set_major_gridlines(enable);
    }

    fn set_y_axis_minor_gridlines(&mut self, enable: bool) {
        self.inner.y_axis().set_minor_gridlines(enable);
    }

    // ---- x2 axis (secondary) ----
    // Only written when at least one series has secondary_axis=True
    // (ChartSeries.set_secondary_axis) — mirrors upstream's
    // check_for_secondary_axis(), which is called unconditionally in
    // Chart::write_chart_type() regardless of these setters being used.

    fn set_x2_axis_name(&mut self, name: &str) {
        self.inner.x2_axis().set_name(name);
    }

    fn set_x2_axis_min(&mut self, min: f64) {
        self.inner.x2_axis().set_min(min);
    }

    fn set_x2_axis_max(&mut self, max: f64) {
        self.inner.x2_axis().set_max(max);
    }

    fn set_x2_axis_major_unit(&mut self, value: f64) {
        self.inner.x2_axis().set_major_unit(value);
    }

    fn set_x2_axis_minor_unit(&mut self, value: f64) {
        self.inner.x2_axis().set_minor_unit(value);
    }

    fn set_x2_axis_log_base(&mut self, base: u16) {
        self.inner.x2_axis().set_log_base(base);
    }

    fn set_x2_axis_num_format(&mut self, num_format: &str) {
        self.inner.x2_axis().set_num_format(num_format);
    }

    fn set_x2_axis_hidden(&mut self, enable: bool) {
        self.inner.x2_axis().set_hidden(enable);
    }

    // Upstream's set_reverse() takes no argument.
    fn set_x2_axis_reverse(&mut self) {
        self.inner.x2_axis().set_reverse();
    }

    fn set_x2_axis_major_gridlines(&mut self, enable: bool) {
        self.inner.x2_axis().set_major_gridlines(enable);
    }

    fn set_x2_axis_minor_gridlines(&mut self, enable: bool) {
        self.inner.x2_axis().set_minor_gridlines(enable);
    }

    fn set_x2_axis_date_axis(&mut self, enable: bool) {
        self.inner.x2_axis().set_date_axis(enable);
    }

    fn set_x2_axis_text_axis(&mut self, enable: bool) {
        self.inner.x2_axis().set_text_axis(enable);
    }

    fn set_x2_axis_font(&mut self, font: &ChartFont) {
        self.inner.x2_axis().set_font(&font.inner);
    }

    fn set_x2_axis_name_font(&mut self, font: &ChartFont) {
        self.inner.x2_axis().set_name_font(&font.inner);
    }

    fn set_x2_axis_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.x2_axis().set_format(&mut fmt);
    }

    fn set_x2_axis_name_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.x2_axis().set_name_format(&mut fmt);
    }

    // ---- y2 axis (secondary) ----

    fn set_y2_axis_name(&mut self, name: &str) {
        self.inner.y2_axis().set_name(name);
    }

    fn set_y2_axis_min(&mut self, min: f64) {
        self.inner.y2_axis().set_min(min);
    }

    fn set_y2_axis_max(&mut self, max: f64) {
        self.inner.y2_axis().set_max(max);
    }

    fn set_y2_axis_major_unit(&mut self, value: f64) {
        self.inner.y2_axis().set_major_unit(value);
    }

    fn set_y2_axis_minor_unit(&mut self, value: f64) {
        self.inner.y2_axis().set_minor_unit(value);
    }

    fn set_y2_axis_log_base(&mut self, base: u16) {
        self.inner.y2_axis().set_log_base(base);
    }

    fn set_y2_axis_num_format(&mut self, num_format: &str) {
        self.inner.y2_axis().set_num_format(num_format);
    }

    fn set_y2_axis_hidden(&mut self, enable: bool) {
        self.inner.y2_axis().set_hidden(enable);
    }

    fn set_y2_axis_reverse(&mut self) {
        self.inner.y2_axis().set_reverse();
    }

    fn set_y2_axis_major_gridlines(&mut self, enable: bool) {
        self.inner.y2_axis().set_major_gridlines(enable);
    }

    fn set_y2_axis_minor_gridlines(&mut self, enable: bool) {
        self.inner.y2_axis().set_minor_gridlines(enable);
    }

    fn set_y2_axis_font(&mut self, font: &ChartFont) {
        self.inner.y2_axis().set_font(&font.inner);
    }

    fn set_y2_axis_name_font(&mut self, font: &ChartFont) {
        self.inner.y2_axis().set_name_font(&font.inner);
    }

    fn set_y2_axis_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.y2_axis().set_format(&mut fmt);
    }

    fn set_y2_axis_name_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.y2_axis().set_name_format(&mut fmt);
    }

    // ---- up-down bars, drop lines, high-low lines ----
    // Line-chart-only decorations: Excel silently ignores these on other
    // chart types, matching upstream's own lack of validation here.

    fn set_up_down_bars(&mut self, enable: bool) {
        self.inner.set_up_down_bars(enable);
    }

    fn set_up_bar_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_up_bar_format(&mut fmt);
    }

    fn set_down_bar_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_down_bar_format(&mut fmt);
    }

    fn set_high_low_lines(&mut self, enable: bool) {
        self.inner.set_high_low_lines(enable);
    }

    fn set_high_low_lines_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_high_low_lines_format(&mut fmt);
    }

    fn set_drop_lines(&mut self, enable: bool) {
        self.inner.set_drop_lines(enable);
    }

    fn set_drop_lines_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_drop_lines_format(&mut fmt);
    }

    fn set_data_table(&mut self, table: &ChartDataTable) {
        self.inner.set_data_table(&table.inner);
    }

    // ---- chart area / plot area formatting ----
    // Background behind the whole chart (chart_area) vs. the area
    // between the axes where series are plotted (plot_area).

    fn set_chart_area_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.chart_area().set_format(&mut fmt);
    }

    fn set_plot_area_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.plot_area().set_format(&mut fmt);
    }

    // ---- axis methods added to reach parity across all four axes ----

    fn set_y_axis_date_axis(&mut self, enable: bool) {
        self.inner.y_axis().set_date_axis(enable);
    }

    fn set_y2_axis_date_axis(&mut self, enable: bool) {
        self.inner.y2_axis().set_date_axis(enable);
    }

    fn set_y_axis_text_axis(&mut self, enable: bool) {
        self.inner.y_axis().set_text_axis(enable);
    }

    fn set_y2_axis_text_axis(&mut self, enable: bool) {
        self.inner.y2_axis().set_text_axis(enable);
    }

    /// Same flag as set_x_axis_text_axis(), passed straight to upstream:
    /// on a category axis `<c:auto>` is written when this is OFF; on a date
    /// axis it is written when this is ON.
    fn set_x_axis_automatic_axis(&mut self, enable: bool) {
        self.inner.x_axis().set_automatic_axis(enable);
    }

    fn set_x_axis_label_layout(&mut self, layout: &ChartLayout) {
        self.inner.x_axis().set_label_layout(&layout.inner);
    }

    /// Gridline styling. Build the line with ChartFormat.set_line_color(),
    /// set_line_width(), set_line_dash_type(); only its line part is used.
    fn set_x_axis_major_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.x_axis().set_major_gridlines_line(&format.line);
    }

    fn set_x_axis_minor_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.x_axis().set_minor_gridlines_line(&format.line);
    }

    fn set_x_axis_minor_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.x_axis().set_minor_unit_date_type(parsed);
        Ok(())
    }

    /// Same flag as set_y_axis_text_axis(), passed straight to upstream:
    /// on a category axis `<c:auto>` is written when this is OFF; on a date
    /// axis it is written when this is ON.
    fn set_y_axis_automatic_axis(&mut self, enable: bool) {
        self.inner.y_axis().set_automatic_axis(enable);
    }

    fn set_y_axis_label_layout(&mut self, layout: &ChartLayout) {
        self.inner.y_axis().set_label_layout(&layout.inner);
    }

    /// Gridline styling. Build the line with ChartFormat.set_line_color(),
    /// set_line_width(), set_line_dash_type(); only its line part is used.
    fn set_y_axis_major_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.y_axis().set_major_gridlines_line(&format.line);
    }

    fn set_y_axis_minor_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.y_axis().set_minor_gridlines_line(&format.line);
    }

    fn set_y_axis_minor_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.y_axis().set_minor_unit_date_type(parsed);
        Ok(())
    }

    /// Same flag as set_x2_axis_text_axis(), passed straight to upstream:
    /// on a category axis `<c:auto>` is written when this is OFF; on a date
    /// axis it is written when this is ON.
    fn set_x2_axis_automatic_axis(&mut self, enable: bool) {
        self.inner.x2_axis().set_automatic_axis(enable);
    }

    fn set_x2_axis_label_layout(&mut self, layout: &ChartLayout) {
        self.inner.x2_axis().set_label_layout(&layout.inner);
    }

    /// Gridline styling. Build the line with ChartFormat.set_line_color(),
    /// set_line_width(), set_line_dash_type(); only its line part is used.
    fn set_x2_axis_major_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.x2_axis().set_major_gridlines_line(&format.line);
    }

    fn set_x2_axis_minor_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.x2_axis().set_minor_gridlines_line(&format.line);
    }

    fn set_x2_axis_minor_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.x2_axis().set_minor_unit_date_type(parsed);
        Ok(())
    }

    /// Same flag as set_y2_axis_text_axis(), passed straight to upstream:
    /// on a category axis `<c:auto>` is written when this is OFF; on a date
    /// axis it is written when this is ON.
    fn set_y2_axis_automatic_axis(&mut self, enable: bool) {
        self.inner.y2_axis().set_automatic_axis(enable);
    }

    fn set_y2_axis_label_layout(&mut self, layout: &ChartLayout) {
        self.inner.y2_axis().set_label_layout(&layout.inner);
    }

    /// Gridline styling. Build the line with ChartFormat.set_line_color(),
    /// set_line_width(), set_line_dash_type(); only its line part is used.
    fn set_y2_axis_major_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.y2_axis().set_major_gridlines_line(&format.line);
    }

    fn set_y2_axis_minor_gridlines_line(&mut self, format: &ChartFormat) {
        self.inner.y2_axis().set_minor_gridlines_line(&format.line);
    }

    fn set_y2_axis_minor_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.y2_axis().set_minor_unit_date_type(parsed);
        Ok(())
    }

    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point).
    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point). Note:
    // upstream's own OOXML serialization renders "where does the OTHER
    // axis cross this one" -- e.g. set_x2_axis_crossing() ends up
    // controlling the value axis's <c:crosses> element, not the category
    // axis's. Purely an upstream/OOXML quirk in which axis's struct
    // holds the field; this binding just passes the call through.
    fn set_x2_axis_crossing(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_axis_crossing(value)?;
        self.inner.x2_axis().set_crossing(parsed);
        Ok(())
    }

    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point).
    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point). Note:
    // upstream's own OOXML serialization renders "where does the OTHER
    // axis cross this one" -- e.g. set_y2_axis_crossing() ends up
    // controlling the value axis's <c:crosses> element, not the category
    // axis's. Purely an upstream/OOXML quirk in which axis's struct
    // holds the field; this binding just passes the call through.
    fn set_y2_axis_crossing(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_axis_crossing(value)?;
        self.inner.y2_axis().set_crossing(parsed);
        Ok(())
    }

    fn set_x2_axis_display_unit_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_display_unit_type(unit_type)?;
        self.inner.x2_axis().set_display_unit_type(parsed);
        Ok(())
    }

    fn set_y2_axis_display_unit_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_display_unit_type(unit_type)?;
        self.inner.y2_axis().set_display_unit_type(parsed);
        Ok(())
    }

    fn set_x2_axis_display_units_visible(&mut self, enable: bool) {
        self.inner.x2_axis().set_display_units_visible(enable);
    }

    fn set_y2_axis_display_units_visible(&mut self, enable: bool) {
        self.inner.y2_axis().set_display_units_visible(enable);
    }

    fn set_x2_axis_label_alignment(&mut self, alignment: &str) -> PyResult<()> {
        let parsed = parse_axis_label_alignment(alignment)?;
        self.inner.x2_axis().set_label_alignment(parsed);
        Ok(())
    }

    fn set_y2_axis_label_alignment(&mut self, alignment: &str) -> PyResult<()> {
        let parsed = parse_axis_label_alignment(alignment)?;
        self.inner.y2_axis().set_label_alignment(parsed);
        Ok(())
    }

    fn set_x2_axis_label_interval(&mut self, interval: u16) {
        self.inner.x2_axis().set_label_interval(interval);
    }

    fn set_y2_axis_label_interval(&mut self, interval: u16) {
        self.inner.y2_axis().set_label_interval(interval);
    }

    fn set_x2_axis_label_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_axis_label_position(position)?;
        self.inner.x2_axis().set_label_position(parsed);
        Ok(())
    }

    fn set_y2_axis_label_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_axis_label_position(position)?;
        self.inner.y2_axis().set_label_position(parsed);
        Ok(())
    }

    fn set_x2_axis_major_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.x2_axis().set_major_tick_type(parsed);
        Ok(())
    }

    fn set_y2_axis_major_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.y2_axis().set_major_tick_type(parsed);
        Ok(())
    }

    fn set_x2_axis_major_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.x2_axis().set_major_unit_date_type(parsed);
        Ok(())
    }

    fn set_y2_axis_major_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.y2_axis().set_major_unit_date_type(parsed);
        Ok(())
    }

    fn set_x2_axis_max_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.x2_axis().set_max_date(dt);
        Ok(())
    }

    fn set_y2_axis_max_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.y2_axis().set_max_date(dt);
        Ok(())
    }

    // value is a Python date/datetime object (only year/month/day read),
    // reusing the same extraction as DataValidation.allow_date().
    fn set_x2_axis_min_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.x2_axis().set_min_date(dt);
        Ok(())
    }

    // value is a Python date/datetime object (only year/month/day read),
    // reusing the same extraction as DataValidation.allow_date().
    fn set_y2_axis_min_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.y2_axis().set_min_date(dt);
        Ok(())
    }

    fn set_x2_axis_minor_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.x2_axis().set_minor_tick_type(parsed);
        Ok(())
    }

    fn set_y2_axis_minor_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.y2_axis().set_minor_tick_type(parsed);
        Ok(())
    }

    // Same "OOXML puts it on the other axis" quirk as crossing above:
    // this renders inside the value axis's <c:crossBetween>, not the
    // category axis's, even though the field lives on x_axis here.
    fn set_x2_axis_position_between_ticks(&mut self, enable: bool) {
        self.inner.x2_axis().set_position_between_ticks(enable);
    }

    // Same "OOXML puts it on the other axis" quirk as crossing above:
    // this renders inside the value axis's <c:crossBetween>, not the
    // category axis's, even though the field lives on x_axis here.
    fn set_y2_axis_position_between_ticks(&mut self, enable: bool) {
        self.inner.y2_axis().set_position_between_ticks(enable);
    }

    fn set_x2_axis_tick_interval(&mut self, interval: u16) {
        self.inner.x2_axis().set_tick_interval(interval);
    }

    fn set_y2_axis_tick_interval(&mut self, interval: u16) {
        self.inner.y2_axis().set_tick_interval(interval);
    }

    /// Axis ids for the primary / secondary axes; only needed to reproduce a
    /// specific Excel file byte for byte.
    fn set_axis_ids(&mut self, axis_id1: u32, axis_id2: u32) {
        self.inner.set_axis_ids(axis_id1, axis_id2);
    }

    fn set_axis2_ids(&mut self, axis_id1: u32, axis_id2: u32) {
        self.inner.set_axis2_ids(axis_id1, axis_id2);
    }

    fn set_plot_area_layout(&mut self, layout: &ChartLayout) {
        self.inner.plot_area().set_layout(&layout.inner);
    }

    // Combines this chart's primary chart type with a secondary chart
    // type (e.g. a Column chart with a combined Line chart), typically
    // used together with set_secondary_axis() on the combined chart's
    // series. Upstream clones the passed chart internally, so later
    // mutations to `other` after this call have no effect here.
    fn combine(&mut self, other: &Chart) {
        self.inner.combine(&other.inner);
    }

    // ---- axis label placement, tick marks, date units, crossing, display units ----
    // All flatten onto the primary x_axis()/y_axis(), mirroring the
    // set_x_axis_*/set_y_axis_* convention used elsewhere in this file.

    fn set_x_axis_label_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_axis_label_position(position)?;
        self.inner.x_axis().set_label_position(parsed);
        Ok(())
    }

    fn set_y_axis_label_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_axis_label_position(position)?;
        self.inner.y_axis().set_label_position(parsed);
        Ok(())
    }

    fn set_x_axis_label_interval(&mut self, interval: u16) {
        self.inner.x_axis().set_label_interval(interval);
    }

    fn set_y_axis_label_interval(&mut self, interval: u16) {
        self.inner.y_axis().set_label_interval(interval);
    }

    fn set_x_axis_label_alignment(&mut self, alignment: &str) -> PyResult<()> {
        let parsed = parse_axis_label_alignment(alignment)?;
        self.inner.x_axis().set_label_alignment(parsed);
        Ok(())
    }

    fn set_y_axis_label_alignment(&mut self, alignment: &str) -> PyResult<()> {
        let parsed = parse_axis_label_alignment(alignment)?;
        self.inner.y_axis().set_label_alignment(parsed);
        Ok(())
    }

    fn set_x_axis_major_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.x_axis().set_major_tick_type(parsed);
        Ok(())
    }

    fn set_y_axis_major_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.y_axis().set_major_tick_type(parsed);
        Ok(())
    }

    fn set_x_axis_minor_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.x_axis().set_minor_tick_type(parsed);
        Ok(())
    }

    fn set_y_axis_minor_tick_type(&mut self, tick_type: &str) -> PyResult<()> {
        let parsed = parse_axis_tick_type(tick_type)?;
        self.inner.y_axis().set_minor_tick_type(parsed);
        Ok(())
    }

    fn set_x_axis_tick_interval(&mut self, interval: u16) {
        self.inner.x_axis().set_tick_interval(interval);
    }

    fn set_y_axis_tick_interval(&mut self, interval: u16) {
        self.inner.y_axis().set_tick_interval(interval);
    }

    // value is a Python date/datetime object (only year/month/day read),
    // reusing the same extraction as DataValidation.allow_date().
    fn set_x_axis_min_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.x_axis().set_min_date(dt);
        Ok(())
    }

    fn set_y_axis_min_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.y_axis().set_min_date(dt);
        Ok(())
    }

    fn set_x_axis_max_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.x_axis().set_max_date(dt);
        Ok(())
    }

    fn set_y_axis_max_date(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let dt = extract_excel_date(value)?;
        self.inner.y_axis().set_max_date(dt);
        Ok(())
    }

    fn set_x_axis_major_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.x_axis().set_major_unit_date_type(parsed);
        Ok(())
    }

    fn set_y_axis_major_unit_date_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_date_unit_type(unit_type)?;
        self.inner.y_axis().set_major_unit_date_type(parsed);
        Ok(())
    }

    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point).
    // value is "automatic", "min", "max", an int (category-index
    // crossing point), or a float (axis-value crossing point). Note:
    // upstream's own OOXML serialization renders "where does the OTHER
    // axis cross this one" -- e.g. set_x_axis_crossing() ends up
    // controlling the value axis's <c:crosses> element, not the category
    // axis's. Purely an upstream/OOXML quirk in which axis's struct
    // holds the field; this binding just passes the call through.
    fn set_x_axis_crossing(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_axis_crossing(value)?;
        self.inner.x_axis().set_crossing(parsed);
        Ok(())
    }

    fn set_y_axis_crossing(&mut self, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let parsed = parse_axis_crossing(value)?;
        self.inner.y_axis().set_crossing(parsed);
        Ok(())
    }

    // Same "OOXML puts it on the other axis" quirk as crossing above:
    // this renders inside the value axis's <c:crossBetween>, not the
    // category axis's, even though the field lives on x_axis here.
    fn set_x_axis_position_between_ticks(&mut self, enable: bool) {
        self.inner.x_axis().set_position_between_ticks(enable);
    }

    fn set_y_axis_position_between_ticks(&mut self, enable: bool) {
        self.inner.y_axis().set_position_between_ticks(enable);
    }

    fn set_x_axis_display_unit_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_display_unit_type(unit_type)?;
        self.inner.x_axis().set_display_unit_type(parsed);
        Ok(())
    }

    fn set_y_axis_display_unit_type(&mut self, unit_type: &str) -> PyResult<()> {
        let parsed = parse_axis_display_unit_type(unit_type)?;
        self.inner.y_axis().set_display_unit_type(parsed);
        Ok(())
    }

    fn set_x_axis_display_units_visible(&mut self, enable: bool) {
        self.inner.x_axis().set_display_units_visible(enable);
    }

    fn set_y_axis_display_units_visible(&mut self, enable: bool) {
        self.inner.y_axis().set_display_units_visible(enable);
    }

    // ---- legend ----

    // One of right, left, top, bottom, top_right.
    fn set_legend_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_legend_position(position)?;
        self.inner.legend().set_position(parsed);
        Ok(())
    }

    // Upstream's set_hidden() takes no argument.
    fn set_legend_hidden(&mut self) {
        self.inner.legend().set_hidden();
    }

    fn set_legend_overlay(&mut self, enable: bool) {
        self.inner.legend().set_overlay(enable);
    }

    fn set_legend_layout(&mut self, layout: &ChartLayout) {
        self.inner.legend().set_layout(&layout.inner);
    }

    // Hides one or more series names from the legend, by index (0-based,
    // matching push_series() call order).
    fn set_legend_delete_entries(&mut self, entries: Vec<usize>) {
        self.inner.legend().delete_entries(&entries);
    }

    // ---- object movement, decorative, scaling ----

    // One of move_and_size_with_cells (default), move_but_dont_size_with_cells,
    // dont_move_or_size_with_cells, move_and_size_with_cells_after.
    fn set_object_movement(&mut self, option: &str) -> PyResult<()> {
        let parsed = parse_object_movement(option)?;
        self.inner.set_object_movement(parsed);
        Ok(())
    }

    // Marks the chart as decorative (no alt text needed) for
    // accessibility tools.
    fn set_decorative(&mut self, enable: bool) {
        self.inner.set_decorative(enable);
    }

    // Syntactic alternative to set_width()/set_height() -- scale is
    // relative to 1.0 (100%). Upstream silently ignores scale <= 0.0
    // rather than erroring; this binding doesn't second-guess that.
    fn set_scale_width(&mut self, scale: f64) {
        self.inner.set_scale_width(scale);
    }

    fn set_scale_height(&mut self, scale: f64) {
        self.inner.set_scale_height(scale);
    }

    // ---- fonts and formats ----
    // set_font takes a plain &ChartFont, but set_format is generic over
    // IntoChartFormat, which upstream implements for &mut ChartFormat.
    // Hence the owned mutable clone rather than passing &format.inner.

    fn set_title_font(&mut self, font: &ChartFont) {
        self.inner.title().set_font(&font.inner);
    }

    fn set_title_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.title().set_format(&mut fmt);
    }

    fn set_x_axis_font(&mut self, font: &ChartFont) {
        self.inner.x_axis().set_font(&font.inner);
    }

    fn set_x_axis_name_font(&mut self, font: &ChartFont) {
        self.inner.x_axis().set_name_font(&font.inner);
    }

    fn set_x_axis_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.x_axis().set_format(&mut fmt);
    }

    fn set_x_axis_name_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.x_axis().set_name_format(&mut fmt);
    }

    fn set_y_axis_font(&mut self, font: &ChartFont) {
        self.inner.y_axis().set_font(&font.inner);
    }

    fn set_y_axis_name_font(&mut self, font: &ChartFont) {
        self.inner.y_axis().set_name_font(&font.inner);
    }

    fn set_y_axis_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.y_axis().set_format(&mut fmt);
    }

    fn set_y_axis_name_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.y_axis().set_name_format(&mut fmt);
    }

    fn set_legend_font(&mut self, font: &ChartFont) {
        self.inner.legend().set_font(&font.inner);
    }

    fn set_legend_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.legend().set_format(&mut fmt);
    }
}

// ============================================
// CHARTS (part 2: ChartFormat, ChartFont)
// ============================================
// ChartLine and ChartSolidFill are deliberately NOT exposed as separate
// pyclasses. Upstream they exist only to be handed to
// ChartFormat::set_line/set_border/set_solid_fill, so they are flattened
// into ChartFormat as set_line_*, set_border_* and set_fill_* methods,
// the same way axes were flattened onto Chart. Their state is kept in the
// pyclass and re-applied on every setter, so calls compose.
//
// Pattern and gradient fills are ChartFormat.set_pattern_fill() /
// set_gradient_fill() (ChartPatternFill, ChartGradientFill below).
//
// Note IntoChartFormat never needs importing here even though it isn't
// re-exported from the crate root: it appears only as a bound on a
// generic parameter, and Rust requires a trait in scope only to call its
// methods. What matters is that upstream implements it for
// `&mut ChartFormat`, hence the owned mutable clone at each call site.

fn parse_dash_type(name: &str) -> PyResult<rch::ChartLineDashType> {
    use rch::ChartLineDashType as D;
    match name.to_ascii_lowercase().as_str() {
        "solid" => Ok(D::Solid),
        "round_dot" => Ok(D::RoundDot),
        "square_dot" => Ok(D::SquareDot),
        "dash" => Ok(D::Dash),
        "dash_dot" => Ok(D::DashDot),
        "long_dash" => Ok(D::LongDash),
        "long_dash_dot" => Ok(D::LongDashDot),
        "long_dash_dot_dot" => Ok(D::LongDashDotDot),
        other => Err(cf_type_err(
            "line dash type",
            other,
            "solid, round_dot, square_dot, dash, dash_dot, long_dash, \
             long_dash_dot, long_dash_dot_dot",
        )),
    }
}

// -------------------- ChartFont --------------------

#[pyclass]
struct ChartFont {
    inner: rch::ChartFont,
}

#[pymethods]
impl ChartFont {
    #[new]
    fn new() -> Self {
        ChartFont {
            inner: rch::ChartFont::new(),
        }
    }

    // set_bold/italic/underline/strikethrough take no argument upstream.
    // unset_bold() is the way back, and set_default_bold(false) suppresses
    // the bold that some chart elements apply by default.
    fn set_bold(&mut self) {
        self.inner.set_bold();
    }

    fn unset_bold(&mut self) {
        self.inner.unset_bold();
    }

    fn set_default_bold(&mut self, enable: bool) {
        self.inner.set_default_bold(enable);
    }

    fn set_italic(&mut self) {
        self.inner.set_italic();
    }

    fn set_underline(&mut self) {
        self.inner.set_underline();
    }

    fn set_strikethrough(&mut self) {
        self.inner.set_strikethrough();
    }

    fn set_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner.set_color(parsed);
        Ok(())
    }

    fn set_name(&mut self, font_name: &str) {
        self.inner.set_name(font_name);
    }

    fn set_size(&mut self, font_size: f64) {
        self.inner.set_size(font_size);
    }

    // Degrees, -90 to 90, or 270 to 360 for stacked text.
    fn set_rotation(&mut self, rotation: i16) {
        self.inner.set_rotation(rotation);
    }

    fn set_right_to_left(&mut self, enable: bool) {
        self.inner.set_right_to_left(enable);
    }

    fn set_pitch_family(&mut self, family: u8) {
        self.inner.set_pitch_family(family);
    }

    fn set_character_set(&mut self, character_set: u8) {
        self.inner.set_character_set(character_set);
    }
}

// -------------------- ChartFormat --------------------

#[pyclass]
struct ChartFormat {
    inner: rch::ChartFormat,
    line: rch::ChartLine,
    border: rch::ChartLine,
    fill: rch::ChartSolidFill,
}

#[pymethods]
impl ChartFormat {
    // ChartLine and ChartSolidFill must be built with ::new(), not
    // ::default().
    #[new]
    fn new() -> Self {
        ChartFormat {
            inner: rch::ChartFormat::new(),
            line: rch::ChartLine::new(),
            border: rch::ChartLine::new(),
            fill: rch::ChartSolidFill::new(),
        }
    }

    // ---- line ----

    fn set_line_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.line.set_color(parsed);
        let line = self.line.clone();
        self.inner.set_line(&line);
        Ok(())
    }

    fn set_line_width(&mut self, width: f64) {
        self.line.set_width(width);
        let line = self.line.clone();
        self.inner.set_line(&line);
    }

    fn set_line_dash_type(&mut self, dash_type: &str) -> PyResult<()> {
        let parsed = parse_dash_type(dash_type)?;
        self.line.set_dash_type(parsed);
        let line = self.line.clone();
        self.inner.set_line(&line);
        Ok(())
    }

    fn set_line_transparency(&mut self, transparency: u8) {
        self.line.set_transparency(transparency);
        let line = self.line.clone();
        self.inner.set_line(&line);
    }

    fn set_line_hidden(&mut self, enable: bool) {
        self.line.set_hidden(enable);
        let line = self.line.clone();
        self.inner.set_line(&line);
    }

    fn set_no_line(&mut self) {
        self.inner.set_no_line();
    }

    // ---- border ----
    // Same underlying ChartLine type as set_line_*, but border is the name
    // Excel uses for the outline of a filled shape.

    fn set_border_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.border.set_color(parsed);
        let border = self.border.clone();
        self.inner.set_border(&border);
        Ok(())
    }

    fn set_border_width(&mut self, width: f64) {
        self.border.set_width(width);
        let border = self.border.clone();
        self.inner.set_border(&border);
    }

    fn set_border_dash_type(&mut self, dash_type: &str) -> PyResult<()> {
        let parsed = parse_dash_type(dash_type)?;
        self.border.set_dash_type(parsed);
        let border = self.border.clone();
        self.inner.set_border(&border);
        Ok(())
    }

    fn set_border_transparency(&mut self, transparency: u8) {
        self.border.set_transparency(transparency);
        let border = self.border.clone();
        self.inner.set_border(&border);
    }

    fn set_border_hidden(&mut self, enable: bool) {
        self.border.set_hidden(enable);
        let border = self.border.clone();
        self.inner.set_border(&border);
    }

    fn set_no_border(&mut self) {
        self.inner.set_no_border();
    }

    // ---- fill ----

    fn set_fill_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.fill.set_color(parsed);
        let fill = self.fill.clone();
        self.inner.set_solid_fill(&fill);
        Ok(())
    }

    fn set_fill_transparency(&mut self, transparency: u8) {
        self.fill.set_transparency(transparency);
        let fill = self.fill.clone();
        self.inner.set_solid_fill(&fill);
    }

    fn set_no_fill(&mut self) {
        self.inner.set_no_fill();
    }

    fn set_pattern_fill(&mut self, fill: &ChartPatternFill) {
        self.inner.set_pattern_fill(&fill.inner);
    }

    fn set_gradient_fill(&mut self, fill: &ChartGradientFill) {
        self.inner.set_gradient_fill(&fill.inner);
    }
}

// -----------------------------------------------------------------------
// ChartPatternFill
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartPatternFill {
    inner: rch::ChartPatternFill,
}

#[pymethods]
impl ChartPatternFill {
    #[new]
    fn new() -> Self {
        ChartPatternFill {
            inner: rch::ChartPatternFill::new(),
        }
    }

    fn set_pattern(&mut self, pattern: &str) -> PyResult<()> {
        let parsed = parse_chart_pattern_fill_type(pattern)?;
        self.inner.set_pattern(parsed);
        Ok(())
    }

    fn set_background_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner.set_background_color(parsed);
        Ok(())
    }

    fn set_foreground_color(&mut self, color: &str) -> PyResult<()> {
        let parsed = parse_color(color)?;
        self.inner.set_foreground_color(parsed);
        Ok(())
    }
}

// -----------------------------------------------------------------------
// ChartGradientStop / ChartGradientFill
// -----------------------------------------------------------------------

#[pyclass]
#[derive(Clone)]
struct ChartGradientStop {
    inner: rch::ChartGradientStop,
}

#[pymethods]
impl ChartGradientStop {
    // position is 0-100 (percent along the gradient).
    #[new]
    fn new(color: &str, position: u8) -> PyResult<Self> {
        let parsed = parse_color(color)?;
        Ok(ChartGradientStop {
            inner: rch::ChartGradientStop::new(parsed, position),
        })
    }
}

#[pyclass]
#[derive(Clone)]
struct ChartGradientFill {
    inner: rch::ChartGradientFill,
}

#[pymethods]
impl ChartGradientFill {
    #[new]
    fn new() -> Self {
        ChartGradientFill {
            inner: rch::ChartGradientFill::new(),
        }
    }

    // Silently no-ops (with an eprintln! upstream) if fewer than 2 or
    // more than 10 stops are given -- not raised as an error here either.
    fn set_gradient_stops(&mut self, py: Python<'_>, stops: Vec<Py<ChartGradientStop>>) {
        let mut owned = Vec::with_capacity(stops.len());
        for stop in &stops {
            let borrowed = stop.borrow(py);
            owned.push(borrowed.inner.clone());
        }
        self.inner.set_gradient_stops(&owned);
    }

    // One of linear (default), radial, rectangular, path.
    fn set_type(&mut self, gradient_type: &str) -> PyResult<()> {
        let parsed = parse_chart_gradient_fill_type(gradient_type)?;
        self.inner.set_type(parsed);
        Ok(())
    }

    // Angle in degrees (0-359), only meaningful for the linear type.
    fn set_angle(&mut self, angle: u16) {
        self.inner.set_angle(angle);
    }
}

// ============================================
// CHARTS (part 3: ChartMarker, ChartTrendline, ChartDataLabel)
// ============================================
// These three consume part 2: each takes a ChartFormat and/or ChartFont,
// and all three attach to a ChartSeries.
//
// Upstream naming is irregular here and the differences are load-bearing:
//   - ChartMarkerType has no Automatic or None variant. Those are the
//     separate set_automatic() and set_none() methods.
//   - ChartTrendlineType::Logarithmic, not Logarithm. Polynomial and
//     MovingAverage carry a u8 period, so set_type takes one.
//   - ChartTrendline spells its toggles display_equation() and
//     display_r_squared(), with no set_ prefix. They are exposed here as
//     set_display_equation / set_display_r_squared so the Python surface
//     stays internally consistent, but they call the unprefixed names.

fn parse_marker_type(name: &str) -> PyResult<rch::ChartMarkerType> {
    use rch::ChartMarkerType as M;
    match name.to_ascii_lowercase().as_str() {
        "square" => Ok(M::Square),
        "diamond" => Ok(M::Diamond),
        "triangle" => Ok(M::Triangle),
        "x" => Ok(M::X),
        "star" => Ok(M::Star),
        "short_dash" => Ok(M::ShortDash),
        "long_dash" => Ok(M::LongDash),
        "circle" => Ok(M::Circle),
        "plus_sign" => Ok(M::PlusSign),
        other => Err(cf_type_err(
            "marker type",
            other,
            "square, diamond, triangle, x, star, short_dash, long_dash, \
             circle, plus_sign (for automatic or no marker use \
             set_automatic() or set_none())",
        )),
    }
}

// period applies only to polynomial and moving_average; the other kinds
// ignore it.
fn parse_trendline_type(kind: &str, period: u8) -> PyResult<rch::ChartTrendlineType> {
    use rch::ChartTrendlineType as T;
    match kind.to_ascii_lowercase().as_str() {
        "none" => Ok(T::None),
        "linear" => Ok(T::Linear),
        "exponential" => Ok(T::Exponential),
        // Logarithmic, not Logarithm.
        "logarithmic" => Ok(T::Logarithmic),
        "power" => Ok(T::Power),
        "polynomial" => Ok(T::Polynomial(period)),
        "moving_average" => Ok(T::MovingAverage(period)),
        other => Err(cf_type_err(
            "trendline type",
            other,
            "none, linear, exponential, logarithmic, power, polynomial, \
             moving_average",
        )),
    }
}

fn parse_label_position(name: &str) -> PyResult<rch::ChartDataLabelPosition> {
    use rch::ChartDataLabelPosition as P;
    match name.to_ascii_lowercase().as_str() {
        "default" => Ok(P::Default),
        "center" => Ok(P::Center),
        "right" => Ok(P::Right),
        "left" => Ok(P::Left),
        "above" => Ok(P::Above),
        "below" => Ok(P::Below),
        "inside_base" => Ok(P::InsideBase),
        "inside_end" => Ok(P::InsideEnd),
        "outside_end" => Ok(P::OutsideEnd),
        "best_fit" => Ok(P::BestFit),
        other => Err(cf_type_err(
            "data label position",
            other,
            "default, center, right, left, above, below, inside_base, \
             inside_end, outside_end, best_fit",
        )),
    }
}

// -------------------- ChartMarker --------------------

#[pyclass]
struct ChartMarker {
    inner: rch::ChartMarker,
}

#[pymethods]
impl ChartMarker {
    #[new]
    fn new() -> Self {
        ChartMarker {
            inner: rch::ChartMarker::new(),
        }
    }

    // Let Excel pick the marker shape.
    fn set_automatic(&mut self) {
        self.inner.set_automatic();
    }

    // Suppress the marker entirely.
    fn set_none(&mut self) {
        self.inner.set_none();
    }

    fn set_type(&mut self, marker_type: &str) -> PyResult<()> {
        let parsed = parse_marker_type(marker_type)?;
        self.inner.set_type(parsed);
        Ok(())
    }

    fn set_size(&mut self, size: u8) {
        self.inner.set_size(size);
    }

    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_format(&mut fmt);
    }
}

// -------------------- ChartTrendline --------------------

#[pyclass]
struct ChartTrendline {
    inner: rch::ChartTrendline,
}

#[pymethods]
impl ChartTrendline {
    #[new]
    fn new() -> Self {
        ChartTrendline {
            inner: rch::ChartTrendline::new(),
        }
    }

    // period is the order for polynomial and the window for
    // moving_average; other kinds ignore it.
    #[pyo3(signature = (trend_type, period=2))]
    fn set_type(&mut self, trend_type: &str, period: u8) -> PyResult<()> {
        let parsed = parse_trendline_type(trend_type, period)?;
        self.inner.set_type(parsed);
        Ok(())
    }

    fn set_name(&mut self, name: &str) {
        self.inner.set_name(name);
    }

    fn set_forward_period(&mut self, period: f64) {
        self.inner.set_forward_period(period);
    }

    fn set_backward_period(&mut self, period: f64) {
        self.inner.set_backward_period(period);
    }

    // Upstream spells these without a set_ prefix.
    fn set_display_equation(&mut self, enable: bool) {
        self.inner.display_equation(enable);
    }

    fn set_display_r_squared(&mut self, enable: bool) {
        self.inner.display_r_squared(enable);
    }

    fn set_intercept(&mut self, intercept: f64) {
        self.inner.set_intercept(intercept);
    }

    fn delete_from_legend(&mut self, enable: bool) {
        self.inner.delete_from_legend(enable);
    }

    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_format(&mut fmt);
    }

    fn set_label_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_label_format(&mut fmt);
    }

    fn set_label_font(&mut self, font: &ChartFont) {
        self.inner.set_label_font(&font.inner);
    }
}

// -------------------- ChartDataLabel --------------------

#[pyclass]
struct ChartDataLabel {
    inner: rch::ChartDataLabel,
}

#[pymethods]
impl ChartDataLabel {
    #[new]
    fn new() -> Self {
        ChartDataLabel {
            inner: rch::ChartDataLabel::new(),
        }
    }

    // The show_* toggles take no argument upstream.
    fn show_value(&mut self) {
        self.inner.show_value();
    }

    fn show_category_name(&mut self) {
        self.inner.show_category_name();
    }

    fn show_series_name(&mut self) {
        self.inner.show_series_name();
    }

    fn show_leader_lines(&mut self) {
        self.inner.show_leader_lines();
    }

    fn show_legend_key(&mut self) {
        self.inner.show_legend_key();
    }

    fn show_percentage(&mut self) {
        self.inner.show_percentage();
    }

    fn show_x_value(&mut self) {
        self.inner.show_x_value();
    }

    fn show_y_value(&mut self) {
        self.inner.show_y_value();
    }

    fn set_hidden(&mut self) {
        self.inner.set_hidden();
    }

    fn set_position(&mut self, position: &str) -> PyResult<()> {
        let parsed = parse_label_position(position)?;
        self.inner.set_position(parsed);
        Ok(())
    }

    fn set_num_format(&mut self, num_format: &str) {
        self.inner.set_num_format(num_format);
    }

    // Upstream takes a char, so anything that isn't exactly one character
    // is rejected. Matching on both nexts at once rather than checking
    // is_none() and then unwrapping, which clippy::unnecessary_unwrap
    // rejects and CI promotes to an error.
    fn set_separator(&mut self, separator: &str) -> PyResult<()> {
        let mut chars = separator.chars();
        match (chars.next(), chars.next()) {
            (Some(first), None) => {
                self.inner.set_separator(first);
                Ok(())
            }
            _ => {
                // Message kept short deliberately: at 16 spaces of indent a
                // longer one pushes the statement past max_width, and which
                // way rustfmt then breaks it is not something this container
                // can verify without cargo fmt.
                let message = format!("separator must be one character, got {separator:?}");
                Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(message))
            }
        }
    }

    // A literal string, or a range reference holding the label text.
    fn set_value(&mut self, value: &str) {
        self.inner.set_value(value);
    }

    // Marks this label as a custom one, for set_custom_data_labels().
    // Named set_custom rather than to_custom, which is upstream's name:
    // clippy::wrong_self_convention requires a to_* method to take &self
    // or self, never &mut self, and it is a default-on style lint that CI
    // promotes to an error. set_custom also matches the rest of this
    // binding's naming.
    fn set_custom(&mut self) {
        self.inner = self.inner.to_custom();
    }

    fn set_format(&mut self, format: &ChartFormat) {
        let mut fmt = format.inner.clone();
        self.inner.set_format(&mut fmt);
    }

    fn set_font(&mut self, font: &ChartFont) {
        self.inner.set_font(&font.inner);
    }
}

// ============================================
// PIVOT TABLES (rust_xlsxwriter 0.103+)
// ============================================
// Excel builds the pivot table from the source data when the file is
// opened; the data itself isn't stored (upstream limitation, see its docs).
// Applications that don't refresh pivots on load show an empty one.

fn parse_pivot_style(s: &str) -> PyResult<rust_xlsxwriter::PivotTableStyle> {
    use rust_xlsxwriter::PivotTableStyle as P;
    match s.to_lowercase().as_str() {
        "none" => Ok(P::None),
        "light1" => Ok(P::Light1),
        "light2" => Ok(P::Light2),
        "light3" => Ok(P::Light3),
        "light4" => Ok(P::Light4),
        "light5" => Ok(P::Light5),
        "light6" => Ok(P::Light6),
        "light7" => Ok(P::Light7),
        "light8" => Ok(P::Light8),
        "light9" => Ok(P::Light9),
        "light10" => Ok(P::Light10),
        "light11" => Ok(P::Light11),
        "light12" => Ok(P::Light12),
        "light13" => Ok(P::Light13),
        "light14" => Ok(P::Light14),
        "light15" => Ok(P::Light15),
        "light16" => Ok(P::Light16),
        "light17" => Ok(P::Light17),
        "light18" => Ok(P::Light18),
        "light19" => Ok(P::Light19),
        "light20" => Ok(P::Light20),
        "light21" => Ok(P::Light21),
        "light22" => Ok(P::Light22),
        "light23" => Ok(P::Light23),
        "light24" => Ok(P::Light24),
        "light25" => Ok(P::Light25),
        "light26" => Ok(P::Light26),
        "light27" => Ok(P::Light27),
        "light28" => Ok(P::Light28),
        "medium1" => Ok(P::Medium1),
        "medium2" => Ok(P::Medium2),
        "medium3" => Ok(P::Medium3),
        "medium4" => Ok(P::Medium4),
        "medium5" => Ok(P::Medium5),
        "medium6" => Ok(P::Medium6),
        "medium7" => Ok(P::Medium7),
        "medium8" => Ok(P::Medium8),
        "medium9" => Ok(P::Medium9),
        "medium10" => Ok(P::Medium10),
        "medium11" => Ok(P::Medium11),
        "medium12" => Ok(P::Medium12),
        "medium13" => Ok(P::Medium13),
        "medium14" => Ok(P::Medium14),
        "medium15" => Ok(P::Medium15),
        "medium16" => Ok(P::Medium16),
        "medium17" => Ok(P::Medium17),
        "medium18" => Ok(P::Medium18),
        "medium19" => Ok(P::Medium19),
        "medium20" => Ok(P::Medium20),
        "medium21" => Ok(P::Medium21),
        "medium22" => Ok(P::Medium22),
        "medium23" => Ok(P::Medium23),
        "medium24" => Ok(P::Medium24),
        "medium25" => Ok(P::Medium25),
        "medium26" => Ok(P::Medium26),
        "medium27" => Ok(P::Medium27),
        "medium28" => Ok(P::Medium28),
        "dark1" => Ok(P::Dark1),
        "dark2" => Ok(P::Dark2),
        "dark3" => Ok(P::Dark3),
        "dark4" => Ok(P::Dark4),
        "dark5" => Ok(P::Dark5),
        "dark6" => Ok(P::Dark6),
        "dark7" => Ok(P::Dark7),
        "dark8" => Ok(P::Dark8),
        "dark9" => Ok(P::Dark9),
        "dark10" => Ok(P::Dark10),
        "dark11" => Ok(P::Dark11),
        "dark12" => Ok(P::Dark12),
        "dark13" => Ok(P::Dark13),
        "dark14" => Ok(P::Dark14),
        "dark15" => Ok(P::Dark15),
        "dark16" => Ok(P::Dark16),
        "dark17" => Ok(P::Dark17),
        "dark18" => Ok(P::Dark18),
        "dark19" => Ok(P::Dark19),
        "dark20" => Ok(P::Dark20),
        "dark21" => Ok(P::Dark21),
        "dark22" => Ok(P::Dark22),
        "dark23" => Ok(P::Dark23),
        "dark24" => Ok(P::Dark24),
        "dark25" => Ok(P::Dark25),
        "dark26" => Ok(P::Dark26),
        "dark27" => Ok(P::Dark27),
        "dark28" => Ok(P::Dark28),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "unknown pivot table style '{s}': expected 'none', 'light1'..'light28', 'medium1'..'medium28' or 'dark1'..'dark28'"
        ))),
    }
}

fn parse_pivot_function(s: &str) -> PyResult<rust_xlsxwriter::PivotTableFunction> {
    use rust_xlsxwriter::PivotTableFunction as F;
    match s.to_lowercase().replace(['_', ' '], "").as_str() {
        "sum" => Ok(F::Sum),
        "count" => Ok(F::Count),
        "average" | "avg" | "mean" => Ok(F::Average),
        "max" => Ok(F::Max),
        "min" => Ok(F::Min),
        "product" => Ok(F::Product),
        "countnumbers" | "countnums" => Ok(F::CountNumbers),
        "stddev" => Ok(F::StdDev),
        "stddevp" => Ok(F::StdDevP),
        "var" => Ok(F::Var),
        "varp" => Ok(F::VarP),
        _ => Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "unknown pivot table function '{s}': expected one of sum, count, average, max, min, product, count_numbers, stddev, stddevp, var, varp"
        ))),
    }
}

#[pyclass]
struct PivotTableValueField {
    inner: rust_xlsxwriter::PivotTableValueField,
}

#[pymethods]
impl PivotTableValueField {
    #[new]
    fn py_new(field: &str) -> Self {
        PivotTableValueField {
            inner: rust_xlsxwriter::PivotTableValueField::new(field),
        }
    }

    /// One of: sum (default), count, average, max, min, product,
    /// count_numbers, stddev, stddevp, var, varp.
    fn set_function<'a>(
        mut slf: PyRefMut<'a, Self>,
        function: &str,
    ) -> PyResult<PyRefMut<'a, Self>> {
        let f = parse_pivot_function(function)?;
        slf.inner = slf.inner.clone().set_function(f);
        Ok(slf)
    }

    fn set_custom_name<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.inner = slf.inner.clone().set_custom_name(name);
        slf
    }

    fn set_num_format<'a>(mut slf: PyRefMut<'a, Self>, num_format: &str) -> PyRefMut<'a, Self> {
        slf.inner = slf.inner.clone().set_num_format(num_format);
        slf
    }
}

#[pyclass]
struct PivotTable {
    inner: rust_xlsxwriter::PivotTable,
}

impl PivotTable {
    fn update(
        &mut self,
        op: impl FnOnce(rust_xlsxwriter::PivotTable) -> rust_xlsxwriter::PivotTable,
    ) {
        let current = std::mem::replace(&mut self.inner, rust_xlsxwriter::PivotTable::new());
        self.inner = op(current);
    }
}

#[pymethods]
impl PivotTable {
    #[new]
    fn py_new() -> Self {
        PivotTable {
            inner: rust_xlsxwriter::PivotTable::new(),
        }
    }

    /// Source range as a string, e.g. "Sheet1!A1:D10" (first row = headers).
    fn set_data_source<'a>(mut slf: PyRefMut<'a, Self>, source: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_data_source(source));
        slf
    }

    fn add_row_field<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.add_row_field(name));
        slf
    }

    fn add_column_field<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.add_column_field(name));
        slf
    }

    fn add_filter_field<'a>(mut slf: PyRefMut<'a, Self>, name: &str) -> PyRefMut<'a, Self> {
        slf.update(|t| t.add_filter_field(name));
        slf
    }

    fn add_value_field<'a>(
        mut slf: PyRefMut<'a, Self>,
        value_field: &PivotTableValueField,
    ) -> PyRefMut<'a, Self> {
        slf.update(|t| t.add_value_field(&value_field.inner));
        slf
    }

    /// "none", "light1".."light28", "medium1".."medium28", "dark1".."dark28".
    fn set_style<'a>(mut slf: PyRefMut<'a, Self>, style: &str) -> PyResult<PyRefMut<'a, Self>> {
        let s = parse_pivot_style(style)?;
        slf.update(|t| t.set_style(s));
        Ok(slf)
    }

    /// "compact" (default), "outline" or "tabular".
    fn set_layout<'a>(mut slf: PyRefMut<'a, Self>, layout: &str) -> PyResult<PyRefMut<'a, Self>> {
        use rust_xlsxwriter::PivotTableLayout as L;
        let l = match layout.to_lowercase().as_str() {
            "compact" => L::Compact,
            "outline" => L::Outline,
            "tabular" => L::Tabular,
            _ => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "unknown pivot table layout '{layout}': expected 'compact', 'outline' or 'tabular'"
            )))
            }
        };
        slf.update(|t| t.set_layout(l));
        Ok(slf)
    }

    fn set_row_grand_totals<'a>(mut slf: PyRefMut<'a, Self>, enable: bool) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_row_grand_totals(enable));
        slf
    }

    fn set_column_grand_totals<'a>(
        mut slf: PyRefMut<'a, Self>,
        enable: bool,
    ) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_column_grand_totals(enable));
        slf
    }

    /// Field names for the source range, for sources whose header cells
    /// aren't in the workbook (rarely needed).
    fn set_field_names<'a>(mut slf: PyRefMut<'a, Self>, names: Vec<String>) -> PyRefMut<'a, Self> {
        slf.update(|t| t.set_field_names(&names));
        slf
    }
}

/// Test hook (private; not part of the public API): panics inside the same
/// guard every worksheet call goes through, so the panic-to-exception
/// mapping can be tested without needing a real upstream bug.
#[pyfunction]
fn _trigger_panic(message: &str) -> PyResult<()> {
    let message = message.to_string();
    guard(move || -> PyResult<()> { panic!("{}", message) })
}

#[pymodule]
fn _core(m: &Bound<'_, PyModule>) -> PyResult<()> {
    // Route rust_xlsxwriter's own warnings (and anything else using the Rust
    // `log` crate) to Python's logging, logger names like
    // "rust_xlsxwriter.worksheet". Previously they went to stderr, where
    // services and notebooks can't capture or test them.
    let _ = pyo3_log::try_init();
    m.add_function(wrap_pyfunction!(_trigger_panic, m)?)?;
    m.add_class::<Workbook>()?;
    m.add_class::<Worksheet>()?;
    m.add_class::<Format>()?;
    m.add_class::<Table>()?;
    m.add_class::<Image>()?;
    m.add_class::<ShapeFont>()?;
    m.add_class::<ShapeText>()?;
    m.add_class::<ShapeFormat>()?;
    m.add_class::<ShapeGradientFill>()?;
    m.add_class::<ShapeGradientStop>()?;
    m.add_class::<PivotTable>()?;
    m.add_class::<PivotTableValueField>()?;
    m.add_class::<TableColumn>()?;
    m.add_class::<DataValidation>()?;
    m.add_class::<ProtectionOptions>()?;
    m.add_class::<Button>()?;
    m.add_class::<Shape>()?;
    m.add_class::<Note>()?;
    m.add_class::<FilterCondition>()?;
    m.add_class::<ConditionalFormatCell>()?;
    m.add_class::<ConditionalFormatBlank>()?;
    m.add_class::<ConditionalFormatDuplicate>()?;
    m.add_class::<ConditionalFormatError>()?;
    m.add_class::<ConditionalFormatFormula>()?;
    m.add_class::<ConditionalFormatAverage>()?;
    m.add_class::<ConditionalFormatTop>()?;
    m.add_class::<ConditionalFormatText>()?;
    m.add_class::<ConditionalFormatDate>()?;
    m.add_class::<ConditionalFormat2ColorScale>()?;
    m.add_class::<ConditionalFormat3ColorScale>()?;
    m.add_class::<ConditionalFormatDataBar>()?;
    m.add_class::<ConditionalFormatIconSet>()?;
    m.add_class::<ConditionalFormatCustomIcon>()?;
    m.add_class::<Sparkline>()?;
    m.add_class::<Chart>()?;
    m.add_class::<ChartSeries>()?;
    m.add_class::<ChartFont>()?;
    m.add_class::<ChartFormat>()?;
    m.add_class::<ChartMarker>()?;
    m.add_class::<ChartTrendline>()?;
    m.add_class::<ChartDataLabel>()?;
    m.add_class::<ChartLayout>()?;
    m.add_class::<ChartPoint>()?;
    m.add_class::<ChartPatternFill>()?;
    m.add_class::<ChartGradientStop>()?;
    m.add_class::<ChartGradientFill>()?;
    m.add_class::<ChartDataTable>()?;
    m.add_class::<ChartErrorBars>()?;
    Ok(())
}
