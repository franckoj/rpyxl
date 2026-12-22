//! Minimal, zero-dependency Apache Arrow C Data Interface reader for `__arrow_c_stream__`.
//!
//! Reads columnar buffers directly from Polars, PyArrow, or Pandas without boxing
//! every cell into a Python object. Unsupported column formats return `TypeError`
//! so callers can fall back to generic row iteration.

use std::ffi::{CStr, CString};
use std::os::raw::{c_char, c_int, c_void};

use pyo3::exceptions::{PyTypeError, PyValueError};
use pyo3::ffi;
use pyo3::prelude::*;

use rpyxl_core::cell::CellValue;
use rpyxl_core::coordinate::MAX_COLUMN;

#[repr(C)]
pub struct ArrowSchema {
    pub format: *const c_char,
    pub name: *const c_char,
    pub metadata: *const c_char,
    pub flags: i64,
    pub n_children: i64,
    pub children: *mut *mut ArrowSchema,
    pub dictionary: *mut ArrowSchema,
    pub release: Option<unsafe extern "C" fn(*mut ArrowSchema)>,
    pub private_data: *mut c_void,
}

#[repr(C)]
pub struct ArrowArray {
    pub length: i64,
    pub null_count: i64,
    pub offset: i64,
    pub n_buffers: i64,
    pub n_children: i64,
    pub buffers: *mut *const c_void,
    pub children: *mut *mut ArrowArray,
    pub dictionary: *mut ArrowArray,
    pub release: Option<unsafe extern "C" fn(*mut ArrowArray)>,
    pub private_data: *mut c_void,
}

#[repr(C)]
pub struct ArrowArrayStream {
    pub get_schema: Option<unsafe extern "C" fn(*mut ArrowArrayStream, *mut ArrowSchema) -> c_int>,
    pub get_next: Option<unsafe extern "C" fn(*mut ArrowArrayStream, *mut ArrowArray) -> c_int>,
    pub get_last_error: Option<unsafe extern "C" fn(*mut ArrowArrayStream) -> *const c_char>,
    pub release: Option<unsafe extern "C" fn(*mut ArrowArrayStream)>,
    pub private_data: *mut c_void,
}

struct OwnedSchema(ArrowSchema);

impl OwnedSchema {
    fn empty() -> Self {
        Self(ArrowSchema {
            format: std::ptr::null(),
            name: std::ptr::null(),
            metadata: std::ptr::null(),
            flags: 0,
            n_children: 0,
            children: std::ptr::null_mut(),
            dictionary: std::ptr::null_mut(),
            release: None,
            private_data: std::ptr::null_mut(),
        })
    }
}

impl Drop for OwnedSchema {
    fn drop(&mut self) {
        if let Some(rel) = self.0.release {
            unsafe { rel(&mut self.0) };
        }
    }
}

struct OwnedArray(ArrowArray);

impl OwnedArray {
    fn empty() -> Self {
        Self(ArrowArray {
            length: 0,
            null_count: 0,
            offset: 0,
            n_buffers: 0,
            n_children: 0,
            buffers: std::ptr::null_mut(),
            children: std::ptr::null_mut(),
            dictionary: std::ptr::null_mut(),
            release: None,
            private_data: std::ptr::null_mut(),
        })
    }
}

impl Drop for OwnedArray {
    fn drop(&mut self) {
        if let Some(rel) = self.0.release {
            unsafe { rel(&mut self.0) };
        }
    }
}

struct OwnedStream(ArrowArrayStream);

impl Drop for OwnedStream {
    fn drop(&mut self) {
        if let Some(rel) = self.0.release {
            unsafe { rel(&mut self.0) };
        }
    }
}

#[derive(Clone, Copy)]
enum ColKind {
    Null,
    Bool,
    Int8,
    Int16,
    Int32,
    Int64,
    UInt8,
    UInt16,
    UInt32,
    UInt64,
    Float32,
    Float64,
    Utf8,
    LargeUtf8,
    Date32,
}

impl ColKind {
    fn from_format(fmt: &str) -> PyResult<Self> {
        match fmt {
            "n" => Ok(Self::Null),
            "b" => Ok(Self::Bool),
            "c" => Ok(Self::Int8),
            "s" => Ok(Self::Int16),
            "i" => Ok(Self::Int32),
            "l" => Ok(Self::Int64),
            "C" => Ok(Self::UInt8),
            "S" => Ok(Self::UInt16),
            "I" => Ok(Self::UInt32),
            "L" => Ok(Self::UInt64),
            "f" => Ok(Self::Float32),
            "g" => Ok(Self::Float64),
            "u" => Ok(Self::Utf8),
            "U" => Ok(Self::LargeUtf8),
            "tdD" => Ok(Self::Date32),
            other => Err(PyTypeError::new_err(format!(
                "Unsupported Arrow column format '{other}' for append_arrow"
            ))),
        }
    }
}

#[inline]
unsafe fn is_valid(validity: *const u8, index: usize) -> bool {
    if validity.is_null() {
        return true;
    }
    let byte = *validity.add(index >> 3);
    ((byte >> (index & 7)) & 1) != 0
}

#[inline]
unsafe fn read_cell(kind: ColKind, arr: &ArrowArray, row: usize) -> CellValue {
    let idx = (arr.offset as usize) + row;
    let validity = if arr.n_buffers >= 1 && !arr.buffers.is_null() {
        (*arr.buffers) as *const u8
    } else {
        std::ptr::null()
    };
    if arr.null_count != 0 && !is_valid(validity, idx) {
        return CellValue::Empty;
    }
    match kind {
        ColKind::Null => CellValue::Empty,
        ColKind::Bool => {
            let data = (*arr.buffers.add(1)) as *const u8;
            CellValue::Bool(is_valid(data, idx))
        }
        ColKind::Int8 => {
            let data = (*arr.buffers.add(1)) as *const i8;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::Int16 => {
            let data = (*arr.buffers.add(1)) as *const i16;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::Int32 => {
            let data = (*arr.buffers.add(1)) as *const i32;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::Int64 => {
            let data = (*arr.buffers.add(1)) as *const i64;
            CellValue::Int(*data.add(idx))
        }
        ColKind::UInt8 => {
            let data = (*arr.buffers.add(1)) as *const u8;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::UInt16 => {
            let data = (*arr.buffers.add(1)) as *const u16;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::UInt32 => {
            let data = (*arr.buffers.add(1)) as *const u32;
            CellValue::Int(*data.add(idx) as i64)
        }
        ColKind::UInt64 => {
            let data = (*arr.buffers.add(1)) as *const u64;
            let v = *data.add(idx);
            if v <= i64::MAX as u64 {
                CellValue::Int(v as i64)
            } else {
                CellValue::Float(v as f64)
            }
        }
        ColKind::Float32 => {
            let data = (*arr.buffers.add(1)) as *const f32;
            CellValue::Float(*data.add(idx) as f64)
        }
        ColKind::Float64 => {
            let data = (*arr.buffers.add(1)) as *const f64;
            CellValue::Float(*data.add(idx))
        }
        ColKind::Utf8 => {
            let offsets = (*arr.buffers.add(1)) as *const i32;
            let data = (*arr.buffers.add(2)) as *const u8;
            let start = *offsets.add(idx) as usize;
            let end = *offsets.add(idx + 1) as usize;
            let slice = std::slice::from_raw_parts(data.add(start), end - start);
            let s = String::from_utf8_lossy(slice).into_owned();
            if s.starts_with('=') {
                CellValue::Formula {
                    formula: s,
                    cached_value: None,
                }
            } else {
                CellValue::String(s)
            }
        }
        ColKind::LargeUtf8 => {
            let offsets = (*arr.buffers.add(1)) as *const i64;
            let data = (*arr.buffers.add(2)) as *const u8;
            let start = *offsets.add(idx) as usize;
            let end = *offsets.add(idx + 1) as usize;
            let slice = std::slice::from_raw_parts(data.add(start), end - start);
            let s = String::from_utf8_lossy(slice).into_owned();
            if s.starts_with('=') {
                CellValue::Formula {
                    formula: s,
                    cached_value: None,
                }
            } else {
                CellValue::String(s)
            }
        }
        ColKind::Date32 => {
            let data = (*arr.buffers.add(1)) as *const i32;
            let days = *data.add(idx);
            let (y, m, d) = days_to_ymd(days as i64);
            CellValue::Date(format!("{y:04}-{m:02}-{d:02}"))
        }
    }
}

/// Howard Hinnant's civil_from_days: converts days since 1970-01-01 to (Y, M, D).
#[inline]
fn days_to_ymd(days: i64) -> (i64, u32, u32) {
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    let y = if m <= 2 { y + 1 } else { y };
    (y, m, d)
}

fn stream_error(stream: *mut ArrowArrayStream, fallback: &str) -> PyErr {
    unsafe {
        if let Some(get_err) = (*stream).get_last_error {
            let ptr = get_err(stream);
            if !ptr.is_null() {
                return PyValueError::new_err(CStr::from_ptr(ptr).to_string_lossy().into_owned());
            }
        }
    }
    PyValueError::new_err(fallback.to_string())
}

/// Consume an object implementing `__arrow_c_stream__` and invoke `on_batch`
/// for chunks of converted rows without creating per-cell Python objects.
pub fn consume_arrow_stream<F>(obj: &Bound<'_, PyAny>, mut on_batch: F) -> PyResult<u64>
where
    F: FnMut(Vec<Vec<CellValue>>) -> PyResult<()>,
{
    let capsule = obj.call_method0("__arrow_c_stream__")?;
    let name = CString::new("arrow_array_stream").unwrap();
    let mut stream = unsafe {
        if ffi::PyCapsule_IsValid(capsule.as_ptr(), name.as_ptr()) == 0 {
            return Err(PyTypeError::new_err(
                "__arrow_c_stream__ did not return a valid 'arrow_array_stream' PyCapsule",
            ));
        }
        let p = ffi::PyCapsule_GetPointer(capsule.as_ptr(), name.as_ptr()) as *mut ArrowArrayStream;
        if p.is_null() {
            return Err(PyValueError::new_err("Arrow array stream pointer is null"));
        }
        let owned = std::ptr::read(p);
        // Clear release on the capsule's struct shell so its destructor frees only the shell.
        (*p).release = None;
        OwnedStream(owned)
    };

    let mut schema = OwnedSchema::empty();
    let get_schema = stream
        .0
        .get_schema
        .ok_or_else(|| PyValueError::new_err("Arrow stream missing get_schema"))?;
    let rc = unsafe { get_schema(&mut stream.0, &mut schema.0) };
    if rc != 0 {
        return Err(stream_error(&mut stream.0, "Arrow get_schema failed"));
    }
    if schema.0.format.is_null() {
        return Err(PyValueError::new_err("Arrow schema format is null"));
    }
    let top_fmt = unsafe { CStr::from_ptr(schema.0.format).to_string_lossy() };
    if top_fmt != "+s" {
        return Err(PyTypeError::new_err(format!(
            "Expected Arrow struct stream ('+s'), got '{top_fmt}'"
        )));
    }
    let n_cols = schema.0.n_children as usize;
    if n_cols > MAX_COLUMN as usize {
        return Err(PyValueError::new_err(
            "Arrow table exceeds Excel max columns",
        ));
    }

    let mut col_kinds = Vec::with_capacity(n_cols);
    for c in 0..n_cols {
        let child = unsafe { *schema.0.children.add(c) };
        if child.is_null() || unsafe { (*child).format.is_null() } {
            return Err(PyValueError::new_err("Arrow child schema is null"));
        }
        let fmt = unsafe { CStr::from_ptr((*child).format).to_string_lossy() };
        col_kinds.push(ColKind::from_format(&fmt)?);
    }

    let get_next = stream
        .0
        .get_next
        .ok_or_else(|| PyValueError::new_err("Arrow stream missing get_next"))?;

    const CHUNK_ROWS: usize = 1024;
    let mut total_rows: u64 = 0;

    loop {
        let mut batch = OwnedArray::empty();
        let rc = unsafe { get_next(&mut stream.0, &mut batch.0) };
        if rc != 0 {
            return Err(stream_error(&mut stream.0, "Arrow get_next failed"));
        }
        if batch.0.release.is_none() || batch.0.length == 0 {
            break;
        }
        if batch.0.n_children as usize != n_cols {
            return Err(PyValueError::new_err(
                "Arrow batch column count does not match schema",
            ));
        }

        let n_rows = batch.0.length as usize;
        let children: Vec<&ArrowArray> = (0..n_cols)
            .map(|c| unsafe { &*(*batch.0.children.add(c)) })
            .collect();

        let mut row_start = 0;
        while row_start < n_rows {
            let row_end = (row_start + CHUNK_ROWS).min(n_rows);
            let mut rows = Vec::with_capacity(row_end - row_start);
            for r in row_start..row_end {
                let mut vals = Vec::with_capacity(n_cols);
                for (c, &kind) in col_kinds.iter().enumerate() {
                    vals.push(unsafe { read_cell(kind, children[c], r) });
                }
                rows.push(vals);
            }
            on_batch(rows)?;
            row_start = row_end;
        }
        total_rows += n_rows as u64;
    }

    Ok(total_rows)
}
