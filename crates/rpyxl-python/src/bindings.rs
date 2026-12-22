use std::collections::VecDeque;
use std::io::{Cursor, Read};
use std::path::PathBuf;
use std::sync::Arc;

use parking_lot::RwLock;
use pyo3::exceptions::{PyAttributeError, PyIndexError, PyKeyError, PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::sync::GILOnceCell;
use pyo3::types::{PyBool, PyBytes, PyDict, PyFloat, PyInt, PyList, PySlice, PyString, PyTuple};

use rpyxl_core::cell::{CellValue, RichStyle};
use rpyxl_core::coordinate::{
    coordinate_to_tuple, get_column_letter, range_boundaries, tuple_to_coordinate, MAX_COLUMN,
    MAX_ROW,
};
use rpyxl_core::error::{RpyxlError, RpyxlResult};
use rpyxl_core::package::PackageTemplate;
use rpyxl_core::workbook::Workbook;
use rpyxl_ooxml::reader::{MAX_TOTAL_UNCOMPRESSED_SIZE, MAX_UNCOMPRESSED_FILE_SIZE};
use rpyxl_ooxml::writer::{save_workbook_generated, write_workbook_generated};
use rpyxl_ooxml::{
    read_single_cell, save_workbook, write_workbook, SharedStringsTable, SheetInfo,
    StreamingRowReader, Styles, WriteOnlySheet, XlsxPackage,
};

type RichStyleInput = (
    Option<String>,
    Option<String>,
    Option<String>,
    Option<String>,
    Option<String>,
);

type SheetStyleAssignments = (String, Vec<(u32, u32, usize)>);

pub fn map_rpyxl_err(err: RpyxlError) -> PyErr {
    match err {
        RpyxlError::SheetNotFound(name) => {
            PyKeyError::new_err(format!("Worksheet {} does not exist.", name))
        }
        RpyxlError::DuplicateSheetTitle(name) => {
            PyValueError::new_err(format!("Worksheet {} already exists.", name))
        }
        RpyxlError::InvalidSheetTitle(msg) => PyValueError::new_err(msg),
        RpyxlError::SheetIndexOutOfBounds(idx, count) => PyIndexError::new_err(format!(
            "Worksheet index {} out of range (sheet count {})",
            idx, count
        )),
        RpyxlError::CannotRemoveLastSheet => {
            PyValueError::new_err("Cannot remove the only worksheet from workbook")
        }
        RpyxlError::InvalidCoordinate(coord) => {
            PyValueError::new_err(format!("Invalid coordinate '{}'", coord))
        }
        RpyxlError::InvalidRange(rng) => PyValueError::new_err(format!("Invalid range '{}'", rng)),
        RpyxlError::RowOutOfBounds(row) => PyValueError::new_err(format!(
            "Row {} is out of bounds (allowed: 1-1,048,576)",
            row
        )),
        RpyxlError::ColumnOutOfBounds(col) => PyValueError::new_err(format!(
            "Column {} is out of bounds (allowed: 1-16,384)",
            col
        )),
        RpyxlError::ValueError(msg) => PyValueError::new_err(msg),
        RpyxlError::TypeError(msg) => PyTypeError::new_err(msg),
        RpyxlError::IoError(msg) => pyo3::exceptions::PyIOError::new_err(msg),
        RpyxlError::ZipBombDetected(msg) => {
            PyValueError::new_err(format!("ZIP bomb detected: {}", msg))
        }
        RpyxlError::XmlSecurityViolation(msg) => {
            PyValueError::new_err(format!("XML security violation: {}", msg))
        }
        RpyxlError::InvalidFileFormat(msg) => {
            PyValueError::new_err(format!("Invalid XLSX file format: {}", msg))
        }
    }
}

trait ReadSeek: std::io::Read + std::io::Seek + Send {}
impl<T: std::io::Read + std::io::Seek + Send> ReadSeek for T {}

#[derive(Clone)]
enum WorkbookSource {
    Path(PathBuf),
    Bytes(Arc<[u8]>),
}

impl WorkbookSource {
    fn open(&self) -> RpyxlResult<Box<dyn ReadSeek>> {
        match self {
            Self::Path(path) => std::fs::File::open(path)
                .map(|file| {
                    Box::new(std::io::BufReader::with_capacity(64 * 1024, file))
                        as Box<dyn ReadSeek>
                })
                .map_err(|e| RpyxlError::IoError(format!("Failed to open file: {}", e))),
            Self::Bytes(bytes) => Ok(Box::new(Cursor::new(Arc::clone(bytes))) as Box<dyn ReadSeek>),
        }
    }
}

fn filesystem_path(value: &Bound<'_, PyAny>) -> PyResult<Option<PathBuf>> {
    if value.is_instance_of::<PyString>()
        || value.is_instance_of::<PyBytes>()
        || value.hasattr("__fspath__")?
    {
        let os = value.py().import_bound("os")?;
        let path = os.call_method1("fspath", (value,))?;
        return os.call_method1("fsdecode", (path,))?.extract().map(Some);
    }
    Ok(None)
}

fn workbook_source(value: &Bound<'_, PyAny>) -> PyResult<WorkbookSource> {
    if let Some(path) = filesystem_path(value)? {
        let path = value
            .py()
            .allow_threads(move || -> std::io::Result<PathBuf> {
                let path = if path.is_absolute() {
                    path
                } else {
                    std::env::current_dir()?.join(path)
                };
                // Preserve Python's errno-specific exceptions for filesystem inputs.
                std::fs::File::open(&path)?;
                Ok(path)
            })?;
        return Ok(WorkbookSource::Path(path));
    }
    for method in ["read", "seek", "tell"] {
        if !value.hasattr(method)? || !value.getattr(method)?.is_callable() {
            return Err(PyTypeError::new_err(
                "Expected a filesystem path or a seekable binary file-like object with read(), seek(), and tell()",
            ));
        }
    }
    let position = value.call_method0("tell")?;
    let result = (|| -> PyResult<WorkbookSource> {
        value.call_method1("seek", (0,))?;
        let data = value.call_method0("read")?;
        let bytes = data.downcast::<PyBytes>().map_err(|_| {
            PyTypeError::new_err(
                "Workbook input must be opened in binary mode (read() must return bytes)",
            )
        })?;
        Ok(WorkbookSource::Bytes(Arc::from(bytes.as_bytes())))
    })();
    // Restore even when seeking, reading, or validating the returned data fails.
    match value.call_method1("seek", (&position,)) {
        Ok(_) => result,
        Err(restore_error) => {
            if let Err(original_error) = result {
                restore_error.set_cause(value.py(), Some(original_error));
            }
            Err(restore_error)
        }
    }
}

fn check_snapshot_size(size: u64) -> PyResult<()> {
    if size > MAX_TOTAL_UNCOMPRESSED_SIZE {
        return Err(PyValueError::new_err(format!(
            "Compressed workbook size exceeds safety threshold of {} bytes",
            MAX_TOTAL_UNCOMPRESSED_SIZE
        )));
    }
    Ok(())
}

fn editable_workbook_snapshot(value: &Bound<'_, PyAny>) -> PyResult<Arc<[u8]>> {
    if let Some(path) = filesystem_path(value)? {
        return value.py().allow_threads(move || {
            let file = std::fs::File::open(path)?;
            check_snapshot_size(file.metadata()?.len())?;
            // Limit every append, including if the file grows after the metadata check.
            let mut reader = file.take(MAX_TOTAL_UNCOMPRESSED_SIZE + 1);
            let mut bytes = Vec::new();
            let mut chunk = [0; 64 * 1024];
            loop {
                let count = reader.read(&mut chunk)?;
                check_snapshot_size(bytes.len() as u64 + count as u64)?;
                if count == 0 {
                    break;
                }
                bytes.extend_from_slice(&chunk[..count]);
            }
            Ok(bytes.into())
        });
    }
    for method in ["read", "seek", "tell"] {
        if !value.hasattr(method)? || !value.getattr(method)?.is_callable() {
            return Err(PyTypeError::new_err(
                "Expected a filesystem path or a seekable binary file-like object with read(), seek(), and tell()",
            ));
        }
    }
    let position = value.call_method0("tell")?;
    let result = (|| -> PyResult<Arc<[u8]>> {
        value.call_method1("seek", (0, 2))?;
        check_snapshot_size(value.call_method0("tell")?.extract::<u64>()?)?;
        value.call_method1("seek", (0,))?;
        let mut snapshot = Vec::new();
        loop {
            let remaining = MAX_TOTAL_UNCOMPRESSED_SIZE - snapshot.len() as u64;
            let data = value.call_method1("read", ((remaining + 1).min(1024 * 1024),))?;
            let bytes = data.downcast::<PyBytes>().map_err(|_| {
                PyTypeError::new_err(
                    "Workbook input must be opened in binary mode (read() must return bytes)",
                )
            })?;
            check_snapshot_size(snapshot.len() as u64 + bytes.as_bytes().len() as u64)?;
            if bytes.as_bytes().is_empty() {
                break;
            }
            snapshot.extend_from_slice(bytes.as_bytes());
        }
        Ok(snapshot.into())
    })();
    match value.call_method1("seek", (&position,)) {
        Ok(_) => result,
        Err(restore_error) => {
            if let Err(original_error) = result {
                restore_error.set_cause(value.py(), Some(original_error));
            }
            Err(restore_error)
        }
    }
}

fn package_may_have_macros<R: Read + std::io::Seek>(package: &mut XlsxPackage<R>) -> bool {
    for index in 0..package.archive.len() {
        let Ok(file) = package.archive.by_index(index) else {
            return true;
        };
        let name = file.name().to_ascii_lowercase();
        if name.contains("vba") || name.contains("macrosheet") {
            return true;
        }
        if name == "[content_types].xml" || name.ends_with(".rels") {
            let mut xml = String::new();
            if file
                .take(MAX_UNCOMPRESSED_FILE_SIZE + 1)
                .read_to_string(&mut xml)
                .is_err()
                || xml.len() as u64 > MAX_UNCOMPRESSED_FILE_SIZE
            {
                return true;
            }
            let xml = xml.to_ascii_lowercase();
            // Be conservative when escaped tokens could conceal a macro content type
            // or relationship. Unsupported packages still retain their snapshot.
            if xml.contains("macroenabled")
                || xml.contains("macrosheet")
                || xml.contains("vba")
                || xml.contains("&#")
                || xml.contains("<!doctype")
                || xml.contains("<!entity")
                || xml.contains('\0')
            {
                return true;
            }
        }
    }
    false
}

fn check_binary_writer(value: &Bound<'_, PyAny>) -> PyResult<()> {
    for method in ["write", "seek", "truncate"] {
        if !value.hasattr(method)? || !value.getattr(method)?.is_callable() {
            return Err(PyTypeError::new_err(
                "Workbook output must be a seekable binary file-like object with write(), seek(), and truncate()",
            ));
        }
    }
    if value.hasattr("seekable")? && !value.call_method0("seekable")?.is_truthy()? {
        return Err(PyValueError::new_err(
            "Workbook output must be seekable to replace its contents",
        ));
    }
    if value.hasattr("mode")? {
        if let Ok(mode) = value.getattr("mode")?.extract::<String>() {
            if mode.contains('a') {
                return Err(PyValueError::new_err(
                    "Workbook output must not be opened in append mode",
                ));
            }
        }
    }
    Ok(())
}

struct DatetimeTypes {
    datetime: PyObject,
    date: PyObject,
    time: PyObject,
}

static DATETIME_TYPES: GILOnceCell<DatetimeTypes> = GILOnceCell::new();

fn datetime_types(py: Python<'_>) -> PyResult<&DatetimeTypes> {
    DATETIME_TYPES.get_or_try_init(py, || {
        let m = py.import_bound(pyo3::intern!(py, "datetime"))?;
        Ok(DatetimeTypes {
            datetime: m.getattr(pyo3::intern!(py, "datetime"))?.unbind(),
            date: m.getattr(pyo3::intern!(py, "date"))?.unbind(),
            time: m.getattr(pyo3::intern!(py, "time"))?.unbind(),
        })
    })
}

fn write_binary_output(value: &Bound<'_, PyAny>, bytes: &[u8]) -> PyResult<()> {
    // Saving replaces the whole archive, regardless of the stream's initial position.
    value.call_method1("seek", (0,))?;
    const CHUNK: usize = 256 * 1024;
    let mut offset = 0;
    while offset < bytes.len() {
        let end = (offset + CHUNK).min(bytes.len());
        let result = value.call_method1(
            "write",
            (PyBytes::new_bound(value.py(), &bytes[offset..end]),),
        )?;
        let written = result.extract::<usize>().map_err(|_| {
            PyTypeError::new_err("Binary write() must return the number of bytes written")
        })?;
        if written == 0 || written > end - offset {
            return Err(pyo3::exceptions::PyIOError::new_err(
                "Binary write() returned an invalid byte count",
            ));
        }
        offset += written;
    }
    value.call_method1("truncate", (bytes.len(),))?;
    Ok(())
}

pub fn python_value_to_cell_value(val: &Bound<'_, PyAny>) -> PyResult<CellValue> {
    if val.is_none() {
        Ok(CellValue::Empty)
    } else if let Ok(b) = val.downcast::<PyBool>() {
        Ok(CellValue::Bool(b.is_true()))
    } else if let Ok(i) = val.downcast::<PyInt>() {
        Ok(CellValue::Int(i.extract::<i64>()?))
    } else if let Ok(f) = val.downcast::<PyFloat>() {
        Ok(CellValue::Float(f.extract::<f64>()?))
    } else if let Ok(py_str) = val.downcast::<PyString>() {
        let s = py_str.extract::<String>()?;
        if s.starts_with('=') {
            Ok(CellValue::Formula {
                formula: s,
                cached_value: None,
            })
        } else {
            Ok(CellValue::String(s))
        }
    } else {
        let py = val.py();
        let type_name = val.get_type().name()?;
        if type_name == "datetime" || type_name == "date" || type_name == "time" {
            let dt = datetime_types(py)?;
            let is_datetime = val.is_instance(dt.datetime.bind(py))?;
            let is_time = val.is_instance(dt.time.bind(py))?;
            let is_date = val.is_instance(dt.date.bind(py))?;
            if is_datetime || is_time || is_date {
                if (is_datetime || is_time)
                    && !val.call_method0(pyo3::intern!(py, "utcoffset"))?.is_none()
                {
                    return Err(PyValueError::new_err(
                        "Excel does not support timezone-aware datetime or time values",
                    ));
                }
                let s = val
                    .call_method0(pyo3::intern!(py, "isoformat"))?
                    .extract::<String>()?;
                return Ok(if is_datetime || is_time {
                    // Keep time-only ISO values in the existing variant. The current
                    // OOXML writer persists those as text, not numeric Excel times.
                    CellValue::DateTime(s)
                } else {
                    CellValue::Date(s)
                });
            }
        }
        // Fallback: convert to string representation
        let s = val.str()?.to_string();
        Ok(CellValue::String(s))
    }
}

pub fn dict_to_cell_row(dict: &Bound<'_, PyDict>) -> PyResult<Vec<CellValue>> {
    let mut col_vals: Vec<(u32, CellValue)> = Vec::new();
    for (k, v) in dict.iter() {
        let col_idx: u32 = if let Ok(col_num) = k.extract::<u32>() {
            if col_num < 1 {
                return Err(PyValueError::new_err("Column values must be at least 1"));
            }
            col_num
        } else if let Ok(col_str) = k.extract::<String>() {
            rpyxl_core::coordinate::column_index_from_string(&col_str).map_err(map_rpyxl_err)?
        } else {
            return Err(PyTypeError::new_err(
                "Dict keys in append must be column letters or integer column numbers",
            ));
        };
        let val = python_value_to_cell_value(&v)?;
        col_vals.push((col_idx, val));
    }
    col_vals.sort_by_key(|(col, _)| *col);
    let max_c = col_vals.iter().map(|(c, _)| *c).max().unwrap_or(0);
    let mut full_row = vec![CellValue::Empty; max_c as usize];
    for (c, val) in col_vals {
        if c >= 1 && (c as usize) <= full_row.len() {
            full_row[(c - 1) as usize] = val;
        }
    }
    Ok(full_row)
}

pub fn cell_value_to_python<'py>(py: Python<'py>, val: &CellValue) -> PyResult<Bound<'py, PyAny>> {
    match val {
        CellValue::Empty => Ok(py.None().into_bound(py)),
        CellValue::String(s) => Ok(pyo3::types::PyString::new_bound(py, s).into_any()),
        CellValue::Int(i) => Ok(i.into_py(py).into_bound(py)),
        CellValue::Float(f) => Ok(pyo3::types::PyFloat::new_bound(py, *f).into_any()),
        CellValue::Bool(b) => Ok(pyo3::types::PyBool::new_bound(py, *b).to_owned().into_any()),
        CellValue::Date(d) => date_str_to_pydate(py, d),
        CellValue::DateTime(dt) => date_str_to_pydatetime(py, dt),
        CellValue::Formula { formula, .. } => {
            Ok(pyo3::types::PyString::new_bound(py, formula).into_any())
        }
    }
}

fn date_str_to_pydate<'py>(py: Python<'py>, s: &str) -> PyResult<Bound<'py, PyAny>> {
    parse_iso_temporal(py, "date", s)
}

fn date_str_to_pydatetime<'py>(py: Python<'py>, s: &str) -> PyResult<Bound<'py, PyAny>> {
    let kind = if s.as_bytes().get(2) == Some(&b':') {
        "time"
    } else {
        "datetime"
    };
    parse_iso_temporal(py, kind, s)
}

fn parse_iso_temporal<'py>(py: Python<'py>, kind: &str, s: &str) -> PyResult<Bound<'py, PyAny>> {
    let dt = datetime_types(py)?;
    let cls = match kind {
        "date" => dt.date.bind(py),
        "time" => dt.time.bind(py),
        _ => dt.datetime.bind(py),
    };
    // Python 3.9/3.10 fromisoformat does not accept the UTC Z suffix.
    let normalized = s.strip_suffix('Z').map(|s| format!("{}+00:00", s));
    match cls.call_method1(
        pyo3::intern!(py, "fromisoformat"),
        (normalized.as_deref().unwrap_or(s),),
    ) {
        Ok(value) => Ok(value),
        Err(err) if err.is_instance_of::<PyValueError>(py) => {
            Ok(pyo3::types::PyString::new_bound(py, s).into_any())
        }
        Err(err) => Err(err),
    }
}

#[pyclass(name = "Cell")]
pub struct PyCell {
    wb: Arc<RwLock<Workbook>>,
    original_package: Option<Arc<[u8]>>,
    sheet_title: Arc<RwLock<String>>,
    row: u32,
    column: u32,
    cached_value: parking_lot::Mutex<Option<(u64, CellValue)>>,
}

impl Clone for PyCell {
    fn clone(&self) -> Self {
        let cached = self.cached_value.lock().clone();
        Self {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::clone(&self.sheet_title),
            row: self.row,
            column: self.column,
            cached_value: parking_lot::Mutex::new(cached),
        }
    }
}

impl PyCell {
    pub fn new(
        wb: Arc<RwLock<Workbook>>,
        original_package: Option<Arc<[u8]>>,
        sheet_title: Arc<RwLock<String>>,
        row: u32,
        column: u32,
        cached_value: Option<(u64, CellValue)>,
    ) -> Self {
        Self {
            wb,
            original_package,
            sheet_title,
            row,
            column,
            cached_value: parking_lot::Mutex::new(cached_value),
        }
    }
}

#[pymethods]
impl PyCell {
    #[getter]
    pub fn row(&self) -> u32 {
        self.row
    }

    #[getter]
    pub fn column(&self) -> u32 {
        self.column
    }

    #[getter]
    pub fn coordinate(&self) -> PyResult<String> {
        tuple_to_coordinate(self.row, self.column).map_err(map_rpyxl_err)
    }

    #[getter]
    pub fn column_letter(&self) -> PyResult<String> {
        get_column_letter(self.column).map_err(map_rpyxl_err)
    }

    #[getter]
    pub fn parent(&self) -> PyWorksheet {
        PyWorksheet {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::clone(&self.sheet_title),
        }
    }

    #[getter]
    pub fn is_date(&self) -> PyResult<bool> {
        let wb = self.wb.read();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        let val = ws.get_cell_value(self.row, self.column);
        Ok(matches!(val, CellValue::Date(_) | CellValue::DateTime(_)))
    }

    #[getter]
    fn _source_style_id(&self) -> PyResult<Option<usize>> {
        let wb = self.wb.read();
        let title = self.sheet_title.read();
        let sheet = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        Ok(sheet
            .get_cell(self.row, self.column)
            .and_then(|cell| cell.source_xf_index()))
    }

    #[getter]
    pub fn number_format(&self) -> PyResult<String> {
        let wb = self.wb.read();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        if let Some(c) = ws.get_cell(self.row, self.column) {
            if let Some(ref nf) = c.number_format {
                return Ok(nf.clone());
            }
            if let CellValue::Date(_) = c.value {
                return Ok("yyyy-mm-dd".to_string());
            }
            if let CellValue::DateTime(_) = c.value {
                return Ok("yyyy-mm-dd h:mm:ss".to_string());
            }
        }
        Ok("General".to_string())
    }

    #[setter]
    pub fn set_number_format(&self, fmt: Option<String>) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_number_format(self.row, self.column, fmt)
            .map_err(map_rpyxl_err)
    }

    #[getter]
    pub fn comment(&self) -> PyResult<Option<String>> {
        let wb = self.wb.read();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws
            .get_cell(self.row, self.column)
            .and_then(|c| c.comment.clone()))
    }

    #[setter]
    pub fn set_comment(&self, c: Option<String>) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_comment(self.row, self.column, c)
            .map_err(map_rpyxl_err)
    }

    #[getter]
    pub fn hyperlink(&self) -> PyResult<Option<String>> {
        let wb = self.wb.read();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws
            .get_cell(self.row, self.column)
            .and_then(|c| c.hyperlink.clone()))
    }

    #[setter]
    pub fn set_hyperlink(&self, h: Option<String>) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_hyperlink(self.row, self.column, h)
            .map_err(map_rpyxl_err)
    }

    #[getter]
    pub fn data_type(&self) -> PyResult<&'static str> {
        let wb = self.wb.read();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        let val = ws.get_cell_value(self.row, self.column);
        Ok(val.data_type())
    }

    #[setter]
    pub fn set_data_type(&self, dt: &str) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        let cell = ws
            .get_or_create_cell(self.row, self.column)
            .map_err(map_rpyxl_err)?;
        if dt == "s" {
            let cur_str = match &cell.value {
                CellValue::String(s) => s.clone(),
                CellValue::Int(i) => i.to_string(),
                CellValue::Float(f) => f.to_string(),
                CellValue::Bool(b) => b.to_string(),
                CellValue::Date(d) => d.clone(),
                CellValue::DateTime(dt) => dt.clone(),
                CellValue::Formula { formula, .. } => formula.clone(),
                CellValue::Empty => String::new(),
            };
            cell.value = CellValue::String(cur_str);
        }
        Ok(())
    }

    #[getter]
    pub fn value<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyAny>> {
        {
            let cache = self.cached_value.lock();
            if let Some((ver, ref val)) = *cache {
                let current_ver = self.wb.read().version();
                if ver == current_ver {
                    return cell_value_to_python(py, val);
                }
            }
        }
        let wb = self.wb.read();
        let data_only = wb.is_data_only();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        let val = ws.get_resolved_cell_value(self.row, self.column, data_only);
        let py_val = cell_value_to_python(py, &val)?;
        let ver = wb.version();
        *self.cached_value.lock() = Some((ver, val));
        Ok(py_val)
    }

    #[setter]
    pub fn set_value(&self, new_val: &Bound<'_, PyAny>) -> PyResult<()> {
        let val = python_value_to_cell_value(new_val)?;
        let mut wb = self.wb.write();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet_mut(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_value(self.row, self.column, val.clone())
            .map_err(map_rpyxl_err)?;
        let ver = wb.version();
        *self.cached_value.lock() = Some((ver, val));
        Ok(())
    }

    pub fn __repr__(&self) -> PyResult<String> {
        let title = self.sheet_title.read().clone();
        let coord = tuple_to_coordinate(self.row, self.column).map_err(map_rpyxl_err)?;
        Ok(format!("<Cell '{}'.{}>", title, coord))
    }
}

fn structural_edit_args(idx: i64, amount: i64) -> PyResult<(u32, u32)> {
    let idx = u32::try_from(idx)
        .ok()
        .filter(|idx| *idx > 0)
        .ok_or_else(|| PyValueError::new_err("Index must be a positive worksheet index"))?;
    let amount = u32::try_from(amount)
        .map_err(|_| PyValueError::new_err("Amount must be between 0 and 4294967295"))?;
    Ok((idx, amount))
}

#[pyclass(name = "Worksheet")]
pub struct PyWorksheet {
    wb: Arc<RwLock<Workbook>>,
    original_package: Option<Arc<[u8]>>,
    sheet_title: Arc<RwLock<String>>,
}

#[pymethods]
impl PyWorksheet {
    fn _set_cell_style_id(&self, row: u32, column: u32, style_id: u32) -> PyResult<()> {
        let mut wb = self.wb.write();
        let style = wb
            .get_native_style(style_id)
            .ok_or_else(|| PyValueError::new_err("Invalid native style id"))?;
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet_mut(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_rich_style(row, column, style)
            .map_err(map_rpyxl_err)
    }

    fn _clear_cell_rich_style(&self, row: u32, column: u32) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title_guard = self.sheet_title.read();
        if let Some(ws) = wb.get_sheet_mut(&title_guard) {
            ws.clear_cell_rich_style(row, column);
        }
        Ok(())
    }

    fn _get_cell_style_id(&self, row: u32, column: u32) -> PyResult<Option<u32>> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let Some(ws) = wb.get_sheet(&title_guard) else {
            return Ok(None);
        };
        let Some(cell) = ws.get_cell(row, column) else {
            return Ok(None);
        };
        let Some(style) = &cell.rich_style else {
            return Ok(None);
        };
        Ok(wb.native_style_id_of(style))
    }

    #[pyo3(signature = (row, column, value=None, style_id=None))]
    fn _cell_with_style_id(
        &self,
        row: u32,
        column: u32,
        value: Option<&Bound<'_, PyAny>>,
        style_id: Option<u32>,
    ) -> PyResult<PyCell> {
        let prepared_val = match value {
            Some(v) => Some(python_value_to_cell_value(v)?),
            None => None,
        };
        let title_guard = self.sheet_title.read();
        let title = &*title_guard;
        {
            let mut wb = self.wb.write();
            let style = match style_id {
                Some(id) => Some(
                    wb.get_native_style(id)
                        .ok_or_else(|| PyValueError::new_err("Invalid native style id"))?,
                ),
                None => None,
            };
            let ws = wb
                .get_sheet_mut(title)
                .ok_or_else(|| RpyxlError::SheetNotFound(title.to_string()))
                .map_err(map_rpyxl_err)?;
            let cell = if let Some(v) = prepared_val {
                ws.set_cell_value(row, column, v).map_err(map_rpyxl_err)?
            } else {
                ws.get_or_create_cell(row, column).map_err(map_rpyxl_err)?
            };
            if let Some(s) = style {
                cell.rich_style = Some(s);
                cell.source_xf_explicit = true;
            }
        }
        Ok(PyCell::new(
            Arc::clone(&self.wb),
            self.original_package.clone(),
            Arc::clone(&self.sheet_title),
            row,
            column,
            None,
        ))
    }

    #[pyo3(signature = (r1, c1, r2, c2, font=None, fill=None, border=None, alignment=None, protection=None))]
    #[allow(clippy::too_many_arguments)]
    fn _apply_style_rect(
        &self,
        py: Python<'_>,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        font: Option<String>,
        fill: Option<String>,
        border: Option<String>,
        alignment: Option<String>,
        protection: Option<String>,
    ) -> PyResult<()> {
        let area = (r2.saturating_sub(r1) as u64 + 1) * (c2.saturating_sub(c1) as u64 + 1);
        let title = self.sheet_title.read().clone();
        if area < 2000 {
            let mut wb = self.wb.write();
            return wb
                .merge_rich_style_rect(
                    &title,
                    r1,
                    c1,
                    r2,
                    c2,
                    font.as_deref(),
                    fill.as_deref(),
                    border.as_deref(),
                    alignment.as_deref(),
                    protection.as_deref(),
                )
                .map_err(map_rpyxl_err);
        }
        let workbook = Arc::clone(&self.wb);
        py.allow_threads(move || {
            let mut wb = workbook.write();
            wb.merge_rich_style_rect(
                &title,
                r1,
                c1,
                r2,
                c2,
                font.as_deref(),
                fill.as_deref(),
                border.as_deref(),
                alignment.as_deref(),
                protection.as_deref(),
            )
        })
        .map_err(map_rpyxl_err)
    }

    fn _is_merged_cell(&self, row: u32, column: u32) -> PyResult<bool> {
        let wb = self.wb.read();
        let title = self.sheet_title.read();
        let sheet = wb
            .get_sheet(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        Ok(sheet.is_merged_cell(row, column))
    }

    #[getter]
    pub fn parent(&self) -> PyWorkbook {
        PyWorkbook {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
        }
    }

    #[getter]
    pub fn title(&self) -> String {
        self.sheet_title.read().clone()
    }

    #[setter]
    pub fn set_title(&self, new_title: &str) -> PyResult<()> {
        let old_title = self.sheet_title.read().clone();
        let mut wb = self.wb.write();
        wb.rename_sheet(&old_title, new_title)
            .map_err(map_rpyxl_err)?;
        *self.sheet_title.write() = new_title.to_string();
        Ok(())
    }

    #[getter]
    pub fn freeze_panes(&self) -> PyResult<Option<String>> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws.freeze_panes().map(String::from))
    }

    #[setter]
    pub fn set_freeze_panes(&self, coord: Option<&str>) -> PyResult<()> {
        let mut wb = self.wb.write();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet_mut(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_freeze_panes(coord.map(String::from));
        Ok(())
    }

    #[getter]
    pub fn min_row(&self) -> PyResult<u32> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws.min_row())
    }

    #[getter]
    pub fn max_row(&self) -> PyResult<u32> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws.max_row())
    }

    #[getter]
    pub fn min_column(&self) -> PyResult<u32> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws.min_column())
    }

    #[getter]
    pub fn max_column(&self) -> PyResult<u32> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        Ok(ws.max_column())
    }

    #[getter]
    pub fn dimensions(&self) -> PyResult<String> {
        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        ws.dimensions().map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (row, column, value=None))]
    pub fn cell(
        &self,
        row: u32,
        column: u32,
        value: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyCell> {
        if row < 1 || column < 1 {
            return Err(PyValueError::new_err(
                "Row or column values must be at least 1",
            ));
        }

        let title_guard = self.sheet_title.read();
        let title = &*title_guard;

        if value.is_none() {
            let wb = self.wb.read();
            if let Some(ws) = wb.get_sheet(title) {
                if let Some(cell) = ws.get_cell(row, column) {
                    let version = wb.version();
                    let val = if wb.is_data_only() {
                        match &cell.value {
                            CellValue::Formula { cached_value, .. } => {
                                cached_value.as_deref().cloned().unwrap_or(CellValue::Empty)
                            }
                            _ => cell.value.clone(),
                        }
                    } else {
                        cell.value.clone()
                    };
                    return Ok(PyCell::new(
                        Arc::clone(&self.wb),
                        self.original_package.clone(),
                        Arc::clone(&self.sheet_title),
                        row,
                        column,
                        Some((version, val)),
                    ));
                }
            }
        }

        let prepared_val = match value {
            Some(v) => Some(python_value_to_cell_value(v)?),
            None => None,
        };

        let cached = {
            let mut wb = self.wb.write();
            let is_data_only = wb.is_data_only();
            let ws = wb
                .get_sheet_mut(title)
                .ok_or_else(|| RpyxlError::SheetNotFound(title.to_string()))
                .map_err(map_rpyxl_err)?;

            if let Some(cell_val) = prepared_val {
                ws.set_cell_value(row, column, cell_val)
                    .map_err(map_rpyxl_err)?;
                None
            } else {
                let cell = ws.get_or_create_cell(row, column).map_err(map_rpyxl_err)?;
                let cell_val = if is_data_only {
                    match &cell.value {
                        CellValue::Formula { cached_value, .. } => {
                            cached_value.as_deref().cloned().unwrap_or(CellValue::Empty)
                        }
                        _ => cell.value.clone(),
                    }
                } else {
                    cell.value.clone()
                };
                Some((wb.version(), cell_val))
            }
        };

        Ok(PyCell::new(
            Arc::clone(&self.wb),
            self.original_package.clone(),
            Arc::clone(&self.sheet_title),
            row,
            column,
            cached,
        ))
    }

    pub fn __getitem__<'py>(
        &self,
        py: Python<'py>,
        key: &Bound<'py, PyAny>,
    ) -> PyResult<Bound<'py, PyAny>> {
        // 1. Integer row: ws[1]
        if let Ok(r) = key.extract::<u32>() {
            if r < 1 {
                return Err(PyValueError::new_err("Row values must be at least 1"));
            }
            let (min_c, max_c) = {
                let wb = self.wb.read();
                let title = self.sheet_title.read().clone();
                let ws = wb
                    .get_sheet(&title)
                    .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                    .map_err(map_rpyxl_err)?;
                (ws.min_column().max(1), ws.max_column().max(1))
            };
            let mut inner_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
            for c in min_c..=max_c {
                let cell = Bound::new(
                    py,
                    PyCell::new(
                        Arc::clone(&self.wb),
                        self.original_package.clone(),
                        Arc::clone(&self.sheet_title),
                        r,
                        c,
                        None,
                    ),
                )?;
                inner_cols.push(cell.into_any());
            }
            return Ok(PyTuple::new_bound(py, inner_cols).into_any());
        }

        // 2. PySlice: ws[1:5], ws["A":"C"], ws["A1":"B2"]
        if let Ok(slice) = key.downcast::<PySlice>() {
            let start = slice.getattr("start")?;
            let stop = slice.getattr("stop")?;

            if let (Ok(r1), Ok(r2)) = (start.extract::<u32>(), stop.extract::<u32>()) {
                let min_r = r1.min(r2).max(1);
                let max_r = r1.max(r2);
                let (min_c, max_c) = {
                    let wb = self.wb.read();
                    let title = self.sheet_title.read().clone();
                    let ws = wb
                        .get_sheet(&title)
                        .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                        .map_err(map_rpyxl_err)?;
                    (ws.min_column().max(1), ws.max_column().max(1))
                };
                let mut outer_rows = Vec::with_capacity((max_r - min_r + 1) as usize);
                for r in min_r..=max_r {
                    let mut inner_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                    for c in min_c..=max_c {
                        let cell = Bound::new(
                            py,
                            PyCell::new(
                                Arc::clone(&self.wb),
                                self.original_package.clone(),
                                Arc::clone(&self.sheet_title),
                                r,
                                c,
                                None,
                            ),
                        )?;
                        inner_cols.push(cell.into_any());
                    }
                    outer_rows.push(PyTuple::new_bound(py, inner_cols));
                }
                return Ok(PyTuple::new_bound(py, outer_rows).into_any());
            }

            if let (Ok(s1), Ok(s2)) = (start.extract::<String>(), stop.extract::<String>()) {
                if s1.chars().all(|c| c.is_ascii_alphabetic())
                    && s2.chars().all(|c| c.is_ascii_alphabetic())
                {
                    let c1 = rpyxl_core::coordinate::column_index_from_string(&s1)
                        .map_err(map_rpyxl_err)?;
                    let c2 = rpyxl_core::coordinate::column_index_from_string(&s2)
                        .map_err(map_rpyxl_err)?;
                    let min_c = c1.min(c2);
                    let max_c = c1.max(c2);
                    let (min_r, max_r) = {
                        let wb = self.wb.read();
                        let title = self.sheet_title.read().clone();
                        let ws = wb
                            .get_sheet(&title)
                            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                            .map_err(map_rpyxl_err)?;
                        (ws.min_row().max(1), ws.max_row().max(1))
                    };
                    let mut outer_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                    for c in min_c..=max_c {
                        let mut inner_rows = Vec::with_capacity((max_r - min_r + 1) as usize);
                        for r in min_r..=max_r {
                            let cell = Bound::new(
                                py,
                                PyCell::new(
                                    Arc::clone(&self.wb),
                                    self.original_package.clone(),
                                    Arc::clone(&self.sheet_title),
                                    r,
                                    c,
                                    None,
                                ),
                            )?;
                            inner_rows.push(cell.into_any());
                        }
                        outer_cols.push(PyTuple::new_bound(py, inner_rows));
                    }
                    return Ok(PyTuple::new_bound(py, outer_cols).into_any());
                } else {
                    let (r1, c1) = coordinate_to_tuple(&s1).map_err(map_rpyxl_err)?;
                    let (r2, c2) = coordinate_to_tuple(&s2).map_err(map_rpyxl_err)?;
                    let min_r = r1.min(r2);
                    let max_r = r1.max(r2);
                    let min_c = c1.min(c2);
                    let max_c = c1.max(c2);
                    let mut outer_rows = Vec::with_capacity((max_r - min_r + 1) as usize);
                    for r in min_r..=max_r {
                        let mut inner_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                        for c in min_c..=max_c {
                            let cell = Bound::new(
                                py,
                                PyCell::new(
                                    Arc::clone(&self.wb),
                                    self.original_package.clone(),
                                    Arc::clone(&self.sheet_title),
                                    r,
                                    c,
                                    None,
                                ),
                            )?;
                            inner_cols.push(cell.into_any());
                        }
                        outer_rows.push(PyTuple::new_bound(py, inner_cols));
                    }
                    return Ok(PyTuple::new_bound(py, outer_rows).into_any());
                }
            }
        }

        // 3. String key
        let key_str = key.extract::<String>()?;
        if key_str.contains(':') {
            let parts: Vec<&str> = key_str.split(':').collect();
            if parts.len() == 2
                && parts[0].chars().all(|c| c.is_ascii_digit())
                && parts[1].chars().all(|c| c.is_ascii_digit())
            {
                let r1: u32 = parts[0].parse().unwrap_or(1);
                let r2: u32 = parts[1].parse().unwrap_or(1);
                let min_r = r1.min(r2).max(1);
                let max_r = r1.max(r2);
                let (min_c, max_c) = {
                    let wb = self.wb.read();
                    let title = self.sheet_title.read().clone();
                    let ws = wb
                        .get_sheet(&title)
                        .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                        .map_err(map_rpyxl_err)?;
                    (ws.min_column().max(1), ws.max_column().max(1))
                };
                let mut outer_rows = Vec::with_capacity((max_r - min_r + 1) as usize);
                for r in min_r..=max_r {
                    let mut inner_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                    for c in min_c..=max_c {
                        let cell = Bound::new(
                            py,
                            PyCell::new(
                                Arc::clone(&self.wb),
                                self.original_package.clone(),
                                Arc::clone(&self.sheet_title),
                                r,
                                c,
                                None,
                            ),
                        )?;
                        inner_cols.push(cell.into_any());
                    }
                    outer_rows.push(PyTuple::new_bound(py, inner_cols));
                }
                Ok(PyTuple::new_bound(py, outer_rows).into_any())
            } else if parts.len() == 2
                && parts[0].chars().all(|c| c.is_ascii_alphabetic())
                && parts[1].chars().all(|c| c.is_ascii_alphabetic())
            {
                let c1 = rpyxl_core::coordinate::column_index_from_string(parts[0])
                    .map_err(map_rpyxl_err)?;
                let c2 = rpyxl_core::coordinate::column_index_from_string(parts[1])
                    .map_err(map_rpyxl_err)?;
                let min_c = c1.min(c2);
                let max_c = c1.max(c2);
                let (min_r, max_r) = {
                    let wb = self.wb.read();
                    let title = self.sheet_title.read().clone();
                    let ws = wb
                        .get_sheet(&title)
                        .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                        .map_err(map_rpyxl_err)?;
                    (ws.min_row().max(1), ws.max_row().max(1))
                };
                let mut outer_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                for c in min_c..=max_c {
                    let mut inner_rows = Vec::with_capacity((max_r - min_r + 1) as usize);
                    for r in min_r..=max_r {
                        let cell = Bound::new(
                            py,
                            PyCell::new(
                                Arc::clone(&self.wb),
                                self.original_package.clone(),
                                Arc::clone(&self.sheet_title),
                                r,
                                c,
                                None,
                            ),
                        )?;
                        inner_rows.push(cell.into_any());
                    }
                    outer_cols.push(PyTuple::new_bound(py, inner_rows));
                }
                Ok(PyTuple::new_bound(py, outer_cols).into_any())
            } else {
                let (min_r, min_c, max_r, max_c) =
                    range_boundaries(&key_str).map_err(map_rpyxl_err)?;
                let mut outer_rows = Vec::with_capacity((max_r - min_r + 1) as usize);

                for r in min_r..=max_r {
                    let mut inner_cols = Vec::with_capacity((max_c - min_c + 1) as usize);
                    for c in min_c..=max_c {
                        let cell = Bound::new(
                            py,
                            PyCell::new(
                                Arc::clone(&self.wb),
                                self.original_package.clone(),
                                Arc::clone(&self.sheet_title),
                                r,
                                c,
                                None,
                            ),
                        )?;
                        inner_cols.push(cell.into_any());
                    }
                    outer_rows.push(PyTuple::new_bound(py, inner_cols));
                }
                Ok(PyTuple::new_bound(py, outer_rows).into_any())
            }
        } else if key_str.chars().all(|c| c.is_ascii_alphabetic()) {
            let col = rpyxl_core::coordinate::column_index_from_string(&key_str)
                .map_err(map_rpyxl_err)?;
            let (min_r, max_r) = {
                let wb = self.wb.read();
                let title = self.sheet_title.read().clone();
                let ws = wb
                    .get_sheet(&title)
                    .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                    .map_err(map_rpyxl_err)?;
                (ws.min_row().max(1), ws.max_row().max(1))
            };
            let mut col_cells = Vec::with_capacity((max_r - min_r + 1) as usize);
            for r in min_r..=max_r {
                let cell = Bound::new(
                    py,
                    PyCell::new(
                        Arc::clone(&self.wb),
                        self.original_package.clone(),
                        Arc::clone(&self.sheet_title),
                        r,
                        col,
                        None,
                    ),
                )?;
                col_cells.push(cell.into_any());
            }
            Ok(PyTuple::new_bound(py, col_cells).into_any())
        } else {
            let (r, c) = coordinate_to_tuple(&key_str).map_err(map_rpyxl_err)?;
            let (ver, val) = {
                let mut wb = self.wb.write();
                let is_data_only = wb.is_data_only();
                let title = self.sheet_title.read().clone();
                let ws = wb
                    .get_sheet_mut(&title)
                    .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                    .map_err(map_rpyxl_err)?;
                let cell = ws.get_or_create_cell(r, c).map_err(map_rpyxl_err)?;
                let val = if is_data_only {
                    match &cell.value {
                        CellValue::Formula { cached_value, .. } => {
                            cached_value.as_deref().cloned().unwrap_or(CellValue::Empty)
                        }
                        _ => cell.value.clone(),
                    }
                } else {
                    cell.value.clone()
                };
                (wb.version(), val)
            };
            let cell = Bound::new(
                py,
                PyCell::new(
                    Arc::clone(&self.wb),
                    self.original_package.clone(),
                    Arc::clone(&self.sheet_title),
                    r,
                    c,
                    Some((ver, val)),
                ),
            )?;
            Ok(cell.into_any())
        }
    }

    pub fn __setitem__(&self, key: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let (r, c) = coordinate_to_tuple(key).map_err(map_rpyxl_err)?;
        let cell_val = python_value_to_cell_value(value)?;
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
            .map_err(map_rpyxl_err)?;
        ws.set_cell_value(r, c, cell_val).map_err(map_rpyxl_err)?;
        Ok(())
    }

    pub fn append(&self, iterable: &Bound<'_, PyAny>) -> PyResult<u32> {
        let full_row = if let Ok(dict) = iterable.downcast::<PyDict>() {
            dict_to_cell_row(dict)?
        } else if let Ok(tuple) = iterable.downcast::<PyTuple>() {
            let mut values = Vec::with_capacity(tuple.len());
            for item in tuple.iter() {
                values.push(python_value_to_cell_value(&item)?);
            }
            values
        } else if let Ok(list) = iterable.downcast::<PyList>() {
            let mut values = Vec::with_capacity(list.len());
            for item in list.iter() {
                values.push(python_value_to_cell_value(&item)?);
            }
            values
        } else {
            let mut values = Vec::new();
            for item in iterable.iter()? {
                let item_val = item?;
                values.push(python_value_to_cell_value(&item_val)?);
            }
            values
        };

        let mut wb = self.wb.write();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet_mut(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        ws.append(full_row).map_err(map_rpyxl_err)
    }

    pub fn append_rows(&self, rows: &Bound<'_, PyAny>) -> PyResult<u32> {
        const BATCH_SIZE: usize = 1024;
        let mut batch = Vec::with_capacity(BATCH_SIZE);
        let mut last_row: Option<u32> = None;

        for row in rows.iter()? {
            let row = row?;
            if let Ok(dict) = row.downcast::<PyDict>() {
                batch.push(dict_to_cell_row(dict)?);
            } else if let Ok(tuple) = row.downcast::<PyTuple>() {
                let mut values = Vec::with_capacity(tuple.len());
                for item in tuple.iter() {
                    values.push(python_value_to_cell_value(&item)?);
                }
                batch.push(values);
            } else if let Ok(list) = row.downcast::<PyList>() {
                let mut values = Vec::with_capacity(list.len());
                for item in list.iter() {
                    values.push(python_value_to_cell_value(&item)?);
                }
                batch.push(values);
            } else {
                let mut values = Vec::new();
                for item in row.iter()? {
                    let item_val = item?;
                    values.push(python_value_to_cell_value(&item_val)?);
                }
                batch.push(values);
            }

            if batch.len() >= BATCH_SIZE {
                let mut wb = self.wb.write();
                let title_guard = self.sheet_title.read();
                let ws = wb
                    .get_sheet_mut(&title_guard)
                    .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
                    .map_err(map_rpyxl_err)?;
                last_row = Some(
                    ws.append_rows(std::mem::take(&mut batch))
                        .map_err(map_rpyxl_err)?,
                );
                batch.reserve(BATCH_SIZE);
            }
        }

        let mut wb = self.wb.write();
        let title_guard = self.sheet_title.read();
        let ws = wb
            .get_sheet_mut(&title_guard)
            .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
            .map_err(map_rpyxl_err)?;
        if !batch.is_empty() {
            Ok(ws.append_rows(batch).map_err(map_rpyxl_err)?)
        } else if let Some(r) = last_row {
            Ok(r)
        } else {
            Ok(ws.max_row())
        }
    }

    pub fn append_arrow(&self, obj: &Bound<'_, PyAny>) -> PyResult<u64> {
        let mut last_row: u64 = 0;
        let wb_arc = Arc::clone(&self.wb);
        let title = self.sheet_title.read().clone();
        let rows_written = crate::arrow::consume_arrow_stream(obj, |batch| {
            let mut wb = wb_arc.write();
            let ws = wb
                .get_sheet_mut(&title)
                .ok_or_else(|| RpyxlError::SheetNotFound(title.clone()))
                .map_err(map_rpyxl_err)?;
            last_row = ws.append_rows(batch).map_err(map_rpyxl_err)? as u64;
            Ok(())
        })?;
        let _ = rows_written;
        Ok(last_row)
    }

    #[pyo3(signature = (idx, amount=1))]
    pub fn insert_rows(&self, idx: i64, amount: i64) -> PyResult<()> {
        let (idx, amount) = structural_edit_args(idx, amount)?;
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| map_rpyxl_err(RpyxlError::SheetNotFound(title)))?;
        ws.insert_rows(idx, amount).map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (idx, amount=1))]
    pub fn delete_rows(&self, idx: i64, amount: i64) -> PyResult<()> {
        let (idx, amount) = structural_edit_args(idx, amount)?;
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| map_rpyxl_err(RpyxlError::SheetNotFound(title)))?;
        ws.delete_rows(idx, amount).map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (idx, amount=1))]
    pub fn insert_cols(&self, idx: i64, amount: i64) -> PyResult<()> {
        let (idx, amount) = structural_edit_args(idx, amount)?;
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| map_rpyxl_err(RpyxlError::SheetNotFound(title)))?;
        ws.insert_cols(idx, amount).map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (idx, amount=1))]
    pub fn delete_cols(&self, idx: i64, amount: i64) -> PyResult<()> {
        let (idx, amount) = structural_edit_args(idx, amount)?;
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| map_rpyxl_err(RpyxlError::SheetNotFound(title)))?;
        ws.delete_cols(idx, amount).map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (cell_range, rows=0, cols=0, translate=false))]
    pub fn move_range(
        &self,
        cell_range: &str,
        rows: i64,
        cols: i64,
        translate: bool,
    ) -> PyResult<()> {
        if translate {
            return Err(pyo3::exceptions::PyNotImplementedError::new_err(
                "Formula translation in move_range is not implemented",
            ));
        }
        let mut wb = self.wb.write();
        let title = self.sheet_title.read().clone();
        let ws = wb
            .get_sheet_mut(&title)
            .ok_or_else(|| map_rpyxl_err(RpyxlError::SheetNotFound(title)))?;
        ws.move_range(cell_range, rows, cols).map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (min_row=None, max_row=None, min_col=None, max_col=None, values_only=false))]
    pub fn iter_rows(
        &self,
        min_row: Option<u32>,
        max_row: Option<u32>,
        min_col: Option<u32>,
        max_col: Option<u32>,
        values_only: bool,
    ) -> PyResult<PyWorksheetRowIterator> {
        let (is_empty, (r_start, r_end, c_start, c_end), data_only, cached_sheet_idx) = {
            let wb = self.wb.read();
            let title = self.sheet_title.read();
            let idx = wb.sheets().iter().position(|s| s.title == *title);
            let ws = idx
                .and_then(|i| wb.get_sheet_by_index(i))
                .ok_or_else(|| RpyxlError::SheetNotFound((*title).clone()))
                .map_err(map_rpyxl_err)?;
            (
                ws.is_empty(),
                ws.resolve_bounds(min_row, max_row, min_col, max_col),
                wb.is_data_only(),
                idx,
            )
        };

        let empty = (is_empty
            && min_row.is_none()
            && max_row.is_none()
            && min_col.is_none()
            && max_col.is_none())
            || r_start > r_end
            || c_start > c_end;

        let (r_curr, r_finish) = if empty { (1, 0) } else { (r_start, r_end) };

        Ok(PyWorksheetRowIterator {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::clone(&self.sheet_title),
            r_current: r_curr,
            r_end: r_finish,
            c_start,
            c_end,
            values_only,
            data_only,
            cached_sheet_idx,
        })
    }

    #[pyo3(signature = (min_col=None, max_col=None, min_row=None, max_row=None, values_only=false))]
    pub fn iter_cols(
        &self,
        min_col: Option<u32>,
        max_col: Option<u32>,
        min_row: Option<u32>,
        max_row: Option<u32>,
        values_only: bool,
    ) -> PyResult<PyWorksheetColIterator> {
        let (is_empty, (r_start, r_end, c_start, c_end), data_only, cached_sheet_idx) = {
            let wb = self.wb.read();
            let title = self.sheet_title.read();
            let idx = wb.sheets().iter().position(|s| s.title == *title);
            let ws = idx
                .and_then(|i| wb.get_sheet_by_index(i))
                .ok_or_else(|| RpyxlError::SheetNotFound((*title).clone()))
                .map_err(map_rpyxl_err)?;
            (
                ws.is_empty(),
                ws.resolve_bounds(min_row, max_row, min_col, max_col),
                wb.is_data_only(),
                idx,
            )
        };

        let empty = (is_empty
            && min_row.is_none()
            && max_row.is_none()
            && min_col.is_none()
            && max_col.is_none())
            || r_start > r_end
            || c_start > c_end;

        let (c_curr, c_finish) = if empty { (1, 0) } else { (c_start, c_end) };

        Ok(PyWorksheetColIterator {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::clone(&self.sheet_title),
            c_current: c_curr,
            c_end: c_finish,
            r_start,
            r_end,
            values_only,
            data_only,
            cached_sheet_idx,
        })
    }

    #[getter]
    pub fn values(&self) -> PyResult<PyWorksheetRowIterator> {
        self.iter_rows(None, None, None, None, true)
    }

    #[getter]
    pub fn rows(&self) -> PyResult<PyWorksheetRowIterator> {
        self.iter_rows(None, None, None, None, false)
    }

    #[getter]
    pub fn columns(&self) -> PyResult<PyWorksheetColIterator> {
        self.iter_cols(None, None, None, None, false)
    }

    pub fn __repr__(&self) -> String {
        format!("<Worksheet \"{}\">", self.sheet_title.read())
    }
}

fn parse_style_assignments(assignments: &Bound<'_, PyAny>) -> PyResult<Vec<SheetStyleAssignments>> {
    let mut grouped: Vec<SheetStyleAssignments> = Vec::new();
    if let Ok(dict) = assignments.downcast::<PyDict>() {
        for (k, v) in dict.iter() {
            let title = k.extract::<String>()?;
            let list = v.downcast::<PyList>()?;
            let mut sheet_items = Vec::with_capacity(list.len());
            for item in list.iter() {
                let tuple = item.downcast::<PyTuple>()?;
                let r: u32 = tuple.get_item(0)?.extract()?;
                let c: u32 = tuple.get_item(1)?.extract()?;
                let idx: usize = tuple.get_item(2)?.extract()?;
                sheet_items.push((r, c, idx));
            }
            grouped.push((title, sheet_items));
        }
    } else if let Ok(list) = assignments.downcast::<PyList>() {
        let mut last_title_opt: Option<(Bound<'_, PyAny>, usize)> = None;
        for item in list.iter() {
            let tuple = item.downcast::<PyTuple>()?;
            let title_bound = tuple.get_item(0)?;
            let r: u32 = tuple.get_item(1)?.extract()?;
            let c: u32 = tuple.get_item(2)?.extract()?;
            let idx: usize = tuple.get_item(3)?.extract()?;
            if let Some((ref last_bound, group_idx)) = last_title_opt {
                if title_bound.is(last_bound) {
                    grouped[group_idx].1.push((r, c, idx));
                    continue;
                }
            }
            let title_str = title_bound.extract::<String>()?;
            let group_idx = grouped.len();
            grouped.push((title_str, vec![(r, c, idx)]));
            last_title_opt = Some((title_bound, group_idx));
        }
    } else {
        return Err(PyTypeError::new_err(
            "assignments must be a list of tuples or dict of sheet assignments",
        ));
    }
    Ok(grouped)
}

#[pyclass(name = "Workbook")]
pub struct PyWorkbook {
    wb: Arc<RwLock<Workbook>>,
    original_package: Option<Arc<[u8]>>,
}

#[pymethods]
impl PyWorkbook {
    #[new]
    pub fn new() -> Self {
        Self {
            wb: Arc::new(RwLock::new(Workbook::new())),
            original_package: None,
        }
    }

    #[getter]
    pub fn read_only(&self) -> bool {
        self.wb.read().is_read_only()
    }

    #[getter]
    pub fn write_only(&self) -> bool {
        false
    }

    #[getter]
    pub fn data_only(&self) -> bool {
        self.wb.read().is_data_only()
    }

    #[getter]
    pub fn compression_level(&self) -> Option<i32> {
        self.wb.read().compression_level
    }

    #[setter]
    pub fn set_compression_level(&mut self, level: Option<i32>) {
        self.wb.write().compression_level = level;
    }

    #[getter]
    pub fn active(&self) -> PyResult<PyWorksheet> {
        let wb = self.wb.read();
        let title = wb.active().title.clone();
        Ok(PyWorksheet {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::new(RwLock::new(title)),
        })
    }

    #[setter]
    pub fn set_active(&self, target: &Bound<'_, PyAny>) -> PyResult<()> {
        let mut wb = self.wb.write();
        if let Ok(idx) = target.extract::<usize>() {
            wb.set_active_index(idx).map_err(map_rpyxl_err)?;
        } else if let Ok(ws) = target.extract::<PyRef<'_, PyWorksheet>>() {
            let title = ws.sheet_title.read().clone();
            wb.set_active_by_title(&title).map_err(map_rpyxl_err)?;
        } else if let Ok(title) = target.extract::<String>() {
            wb.set_active_by_title(&title).map_err(map_rpyxl_err)?;
        } else {
            return Err(PyTypeError::new_err(
                "active sheet must be set with an index, sheet name, or Worksheet object",
            ));
        }
        Ok(())
    }

    #[getter]
    pub fn sheetnames(&self) -> Vec<String> {
        self.wb.read().sheetnames()
    }

    #[getter]
    pub fn worksheets(&self) -> Vec<PyWorksheet> {
        let wb = self.wb.read();
        wb.sheetnames()
            .into_iter()
            .map(|title| PyWorksheet {
                wb: Arc::clone(&self.wb),
                original_package: self.original_package.clone(),
                sheet_title: Arc::new(RwLock::new(title)),
            })
            .collect()
    }

    #[pyo3(signature = (title=None, index=None))]
    pub fn create_sheet(&self, title: Option<&str>, index: Option<usize>) -> PyResult<PyWorksheet> {
        let mut wb = self.wb.write();
        let ws = wb.create_sheet(title, index).map_err(map_rpyxl_err)?;
        let sheet_title = ws.title.clone();
        Ok(PyWorksheet {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::new(RwLock::new(sheet_title)),
        })
    }

    pub fn copy_worksheet(&self, worksheet: &Bound<'_, PyWorksheet>) -> PyResult<PyWorksheet> {
        let from_title = worksheet.borrow().sheet_title.read().clone();
        let mut wb = self.wb.write();
        let ws = wb.copy_worksheet(&from_title).map_err(map_rpyxl_err)?;
        let sheet_title = ws.title.clone();
        Ok(PyWorksheet {
            wb: Arc::clone(&self.wb),
            original_package: self.original_package.clone(),
            sheet_title: Arc::new(RwLock::new(sheet_title)),
        })
    }

    pub fn index(&self, worksheet: &Bound<'_, PyWorksheet>) -> PyResult<usize> {
        let ws = worksheet.borrow();
        if !Arc::ptr_eq(&self.wb, &ws.wb) {
            return Err(PyValueError::new_err(format!(
                "Worksheet '{}' is not in workbook",
                ws.sheet_title.read()
            )));
        }
        let title = ws.sheet_title.read().clone();
        let wb = self.wb.read();
        wb.index_of(&title).ok_or_else(|| {
            PyValueError::new_err(format!("Worksheet '{}' is not in workbook", title))
        })
    }

    pub fn remove(&self, worksheet: &Bound<'_, PyWorksheet>) -> PyResult<()> {
        let ws = worksheet.borrow();
        let title = ws.sheet_title.read().clone();
        let mut wb = self.wb.write();
        wb.remove_sheet(&title).map_err(map_rpyxl_err)?;
        Ok(())
    }

    pub fn remove_sheet(&self, title: &str) -> PyResult<()> {
        let mut wb = self.wb.write();
        wb.remove_sheet(title).map_err(map_rpyxl_err)?;
        Ok(())
    }

    pub fn __getitem__(&self, title: &str) -> PyResult<PyWorksheet> {
        let wb = self.wb.read();
        if wb.contains_sheet(title) {
            Ok(PyWorksheet {
                wb: Arc::clone(&self.wb),
                original_package: self.original_package.clone(),
                sheet_title: Arc::new(RwLock::new(title.to_string())),
            })
        } else {
            Err(PyKeyError::new_err(format!(
                "Worksheet {} does not exist.",
                title
            )))
        }
    }

    pub fn __contains__(&self, title: &str) -> bool {
        self.wb.read().contains_sheet(title)
    }

    pub fn __delitem__(&self, title: &str) -> PyResult<()> {
        let mut wb = self.wb.write();
        wb.remove_sheet(title).map_err(map_rpyxl_err)?;
        Ok(())
    }

    pub fn __len__(&self) -> usize {
        self.wb.read().sheet_count()
    }

    pub fn __iter__(slf: PyRef<'_, Self>) -> PyWorkbookIter {
        let wb = slf.wb.read();
        let titles = wb.sheetnames();
        PyWorkbookIter {
            wb: Arc::clone(&slf.wb),
            original_package: slf.original_package.clone(),
            sheet_titles: titles,
            index: 0,
        }
    }

    pub fn close(&self) -> PyResult<()> {
        Ok(())
    }

    pub fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    #[pyo3(signature = (_exc_type=None, _exc_val=None, _exc_tb=None))]
    pub fn __exit__(
        &self,
        _exc_type: Option<&Bound<'_, PyAny>>,
        _exc_val: Option<&Bound<'_, PyAny>>,
        _exc_tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        self.close()?;
        Ok(false)
    }

    fn _has_original_package(&self) -> bool {
        self.original_package.is_some()
    }

    fn _can_preserve_package(&self) -> bool {
        self.wb.read().can_preserve_package()
    }

    fn _enable_plain_structure(&self, py: Python<'_>) -> PyResult<bool> {
        let workbook = Arc::clone(&self.wb);
        py.allow_threads(move || {
            rpyxl_ooxml::writer::enable_plain_structural_edits(&mut workbook.write())
        })
        .map_err(map_rpyxl_err)
    }

    fn _original_package<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let bytes = self
            .original_package
            .as_ref()
            .ok_or_else(|| PyValueError::new_err("Workbook has no original package"))?;
        Ok(PyBytes::new_bound(py, bytes))
    }

    #[pyo3(signature = (font=None, fill=None, border=None, alignment=None, protection=None))]
    fn _intern_native_style(
        &self,
        font: Option<String>,
        fill: Option<String>,
        border: Option<String>,
        alignment: Option<String>,
        protection: Option<String>,
    ) -> u32 {
        self.wb.write().intern_native_style(RichStyle {
            font,
            fill,
            border,
            alignment,
            protection,
        })
    }

    fn _native_style_record(&self, index: u32) -> PyResult<RichStyleInput> {
        let wb = self.wb.read();
        let style = wb
            .get_native_style(index)
            .ok_or_else(|| PyValueError::new_err("Invalid native style id"))?;
        Ok((
            style.font.clone(),
            style.fill.clone(),
            style.border.clone(),
            style.alignment.clone(),
            style.protection.clone(),
        ))
    }

    fn _iter_native_styled_cells(&self, title: &str) -> PyResult<Vec<(u32, u32, u32)>> {
        let wb = self.wb.read();
        let Some(ws) = wb.get_sheet(title) else {
            return Ok(Vec::new());
        };
        let mut out = Vec::new();
        for (&(row, col), cell) in ws.cells() {
            if let Some(style) = &cell.rich_style {
                if let Some(id) = wb.native_style_id_of(style) {
                    out.push((row, col, id));
                }
            }
        }
        Ok(out)
    }

    fn _source_style_record(&self, index: usize) -> PyResult<RichStyleInput> {
        let wb = self.wb.read();
        let style = wb
            .source_styles()
            .get(index)
            .ok_or_else(|| PyIndexError::new_err("Source style index out of range"))?;
        Ok((
            style.font.clone(),
            style.fill.clone(),
            style.border.clone(),
            style.alignment.clone(),
            style.protection.clone(),
        ))
    }

    fn _update_cell_styles(
        &self,
        py: Python<'_>,
        records: Vec<RichStyleInput>,
        assignments: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let grouped = parse_style_assignments(assignments)?;
        let styles: Vec<_> = records
            .into_iter()
            .map(|(font, fill, border, alignment, protection)| {
                Arc::new(RichStyle {
                    font,
                    fill,
                    border,
                    alignment,
                    protection,
                })
            })
            .collect();
        let workbook = Arc::clone(&self.wb);
        py.allow_threads(move || -> RpyxlResult<()> {
            let mut wb = workbook.write();
            // Validate the whole batch before changing any cells.
            for (title, sheet_assignments) in &grouped {
                if wb.get_sheet(title).is_none() {
                    return Err(RpyxlError::SheetNotFound(title.clone()));
                }
                for &(row, column, index) in sheet_assignments {
                    if !(1..=MAX_ROW).contains(&row) {
                        return Err(RpyxlError::RowOutOfBounds(row));
                    }
                    if !(1..=MAX_COLUMN).contains(&column) {
                        return Err(RpyxlError::ColumnOutOfBounds(column));
                    }
                    if index >= styles.len() {
                        return Err(RpyxlError::ValueError(
                            "Invalid rich-style record index".into(),
                        ));
                    }
                }
            }
            for (title, sheet_assignments) in grouped {
                let sheet = wb.get_sheet_mut(&title).expect("validated worksheet");
                for (row, column, index) in sheet_assignments {
                    if let Some(cell) = sheet.get_cell_mut(row, column) {
                        cell.rich_style = Some(Arc::clone(&styles[index]));
                        cell.source_xf_explicit = true;
                    } else {
                        let cell = sheet.get_or_create_cell(row, column)?;
                        cell.rich_style = Some(Arc::clone(&styles[index]));
                        cell.source_xf_explicit = true;
                    }
                }
            }
            Ok(())
        })
        .map_err(map_rpyxl_err)
    }

    fn _replace_cell_styles(
        &self,
        py: Python<'_>,
        records: Vec<RichStyleInput>,
        assignments: &Bound<'_, PyAny>,
    ) -> PyResult<()> {
        let grouped = parse_style_assignments(assignments)?;
        let styles: Vec<_> = records
            .into_iter()
            .map(|(font, fill, border, alignment, protection)| {
                Arc::new(RichStyle {
                    font,
                    fill,
                    border,
                    alignment,
                    protection,
                })
            })
            .collect();
        let workbook = Arc::clone(&self.wb);
        py.allow_threads(move || -> RpyxlResult<()> {
            let mut wb = workbook.write();
            // Validate the complete replacement before clearing or creating cells.
            for (title, sheet_assignments) in &grouped {
                if wb.get_sheet(title).is_none() {
                    return Err(RpyxlError::SheetNotFound(title.clone()));
                }
                for &(row, column, index) in sheet_assignments {
                    if !(1..=MAX_ROW).contains(&row) {
                        return Err(RpyxlError::RowOutOfBounds(row));
                    }
                    if !(1..=MAX_COLUMN).contains(&column) {
                        return Err(RpyxlError::ColumnOutOfBounds(column));
                    }
                    if index >= styles.len() {
                        return Err(RpyxlError::ValueError(
                            "Invalid rich-style record index".into(),
                        ));
                    }
                }
            }
            for sheet in wb.sheets_mut() {
                sheet.clear_rich_styles();
            }
            for (title, sheet_assignments) in grouped {
                let sheet = wb.get_sheet_mut(&title).expect("validated worksheet");
                for (row, column, index) in sheet_assignments {
                    if let Some(cell) = sheet.get_cell_mut(row, column) {
                        cell.rich_style = Some(Arc::clone(&styles[index]));
                        cell.source_xf_explicit = true;
                    } else {
                        let cell = sheet.get_or_create_cell(row, column)?;
                        cell.rich_style = Some(Arc::clone(&styles[index]));
                        cell.source_xf_explicit = true;
                    }
                }
            }
            Ok(())
        })
        .map_err(map_rpyxl_err)
    }

    #[pyo3(signature = (path, *, preserve_original=true))]
    pub fn save(&self, path: &Bound<'_, PyAny>, preserve_original: bool) -> PyResult<()> {
        let py = path.py();
        let wb = Arc::clone(&self.wb);
        if let Some(path) = filesystem_path(path)? {
            return py
                .allow_threads(move || {
                    if preserve_original {
                        save_workbook(path, &wb.read())
                    } else {
                        save_workbook_generated(path, &wb.read())
                    }
                })
                .map_err(map_rpyxl_err);
        }
        check_binary_writer(path)?;
        let bytes = py
            .allow_threads(move || {
                let mut buffer = Cursor::new(Vec::new());
                if preserve_original {
                    write_workbook(&mut buffer, &wb.read())?;
                } else {
                    write_workbook_generated(&mut buffer, &wb.read())?;
                }
                Ok::<_, RpyxlError>(buffer.into_inner())
            })
            .map_err(map_rpyxl_err)?;
        write_binary_output(path, &bytes)
    }

    pub fn __repr__(&self) -> String {
        format!("<Workbook sheetnames={:?}>", self.wb.read().sheetnames())
    }
}

impl Default for PyWorkbook {
    fn default() -> Self {
        Self::new()
    }
}

#[pyclass]
pub struct PyWorkbookIter {
    wb: Arc<RwLock<Workbook>>,
    original_package: Option<Arc<[u8]>>,
    sheet_titles: Vec<String>,
    index: usize,
}

#[pymethods]
impl PyWorkbookIter {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__(&mut self) -> Option<PyWorksheet> {
        if self.index < self.sheet_titles.len() {
            let title = self.sheet_titles[self.index].clone();
            self.index += 1;
            Some(PyWorksheet {
                wb: Arc::clone(&self.wb),
                original_package: self.original_package.clone(),
                sheet_title: Arc::new(RwLock::new(title)),
            })
        } else {
            None
        }
    }
}

// -------------------------------------------------------------
// Read-Only Streaming Classes
// -------------------------------------------------------------

#[pyclass(name = "ReadOnlyCell")]
pub struct PyReadOnlyCell {
    #[pyo3(get)]
    pub row: u32,
    #[pyo3(get)]
    pub column: u32,
    coordinate: String,
    column_letter: String,
    value: PyObject,
    data_type: &'static str,
}

#[pymethods]
impl PyReadOnlyCell {
    #[getter]
    pub fn coordinate(&self) -> &str {
        &self.coordinate
    }

    #[getter]
    pub fn column_letter(&self) -> &str {
        &self.column_letter
    }

    #[getter]
    pub fn value<'py>(&self, py: Python<'py>) -> PyObject {
        self.value.clone_ref(py)
    }

    #[setter]
    pub fn set_value(&self, _val: &Bound<'_, PyAny>) -> PyResult<()> {
        Err(PyTypeError::new_err("Cannot assign to read-only cell"))
    }

    #[getter]
    pub fn data_type(&self) -> &'static str {
        self.data_type
    }

    pub fn __repr__(&self) -> String {
        format!("<ReadOnlyCell {}.{}>", self.coordinate, self.row)
    }
}

pub type StreamingRowMessage = RpyxlResult<Option<Vec<Vec<(u32, CellValue)>>>>;

#[pyclass(name = "WorksheetRowIterator")]
pub struct PyWorksheetRowIterator {
    pub(crate) wb: Arc<RwLock<Workbook>>,
    pub(crate) original_package: Option<Arc<[u8]>>,
    pub(crate) sheet_title: Arc<RwLock<String>>,
    pub(crate) r_current: u32,
    pub(crate) r_end: u32,
    pub(crate) c_start: u32,
    pub(crate) c_end: u32,
    pub(crate) values_only: bool,
    pub(crate) data_only: bool,
    pub(crate) cached_sheet_idx: Option<usize>,
}

#[pymethods]
impl PyWorksheetRowIterator {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__<'py>(&mut self, py: Python<'py>) -> PyResult<Option<Bound<'py, PyTuple>>> {
        if self.r_current > self.r_end {
            return Ok(None);
        }
        let r = self.r_current;
        self.r_current += 1;

        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = if let Some(idx) = self.cached_sheet_idx {
            match wb.get_sheet_by_index(idx) {
                Some(ws) if ws.title == *title_guard => ws,
                _ => {
                    let ws = wb
                        .get_sheet(&title_guard)
                        .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
                        .map_err(map_rpyxl_err)?;
                    self.cached_sheet_idx =
                        wb.sheets().iter().position(|st| st.title == *title_guard);
                    ws
                }
            }
        } else {
            let ws = wb
                .get_sheet(&title_guard)
                .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
                .map_err(map_rpyxl_err)?;
            self.cached_sheet_idx = wb.sheets().iter().position(|st| st.title == *title_guard);
            ws
        };

        let width = (self.c_end.saturating_sub(self.c_start) + 1) as usize;
        let mut row_items = Vec::with_capacity(width);

        let mut row_cell_iter = ws
            .cells()
            .range((r, self.c_start)..=(r, self.c_end))
            .peekable();

        if self.values_only {
            for c in self.c_start..=self.c_end {
                let cell_ref = if row_cell_iter
                    .peek()
                    .map(|(&(_, col), _)| col == c)
                    .unwrap_or(false)
                {
                    row_cell_iter.next().map(|(_, cell)| cell)
                } else {
                    None
                };
                let val = match cell_ref {
                    Some(cell) => match &cell.value {
                        CellValue::Formula { cached_value, .. } if self.data_only => {
                            cached_value.as_deref().unwrap_or(&CellValue::Empty)
                        }
                        _ => &cell.value,
                    },
                    None => &CellValue::Empty,
                };
                row_items.push(cell_value_to_python(py, val)?);
            }
        } else {
            let version = wb.version();
            for c in self.c_start..=self.c_end {
                let cell_ref = if row_cell_iter
                    .peek()
                    .map(|(&(_, col), _)| col == c)
                    .unwrap_or(false)
                {
                    row_cell_iter.next().map(|(_, cell)| cell)
                } else {
                    None
                };
                let val = match cell_ref {
                    Some(cell) => match &cell.value {
                        CellValue::Formula { cached_value, .. } if self.data_only => {
                            cached_value.as_deref().cloned().unwrap_or(CellValue::Empty)
                        }
                        _ => cell.value.clone(),
                    },
                    None => CellValue::Empty,
                };
                let py_cell = Bound::new(
                    py,
                    PyCell::new(
                        Arc::clone(&self.wb),
                        self.original_package.clone(),
                        Arc::clone(&self.sheet_title),
                        r,
                        c,
                        Some((version, val)),
                    ),
                )?;
                row_items.push(py_cell.into_any());
            }
        }

        Ok(Some(PyTuple::new_bound(py, row_items)))
    }
}

#[pyclass(name = "WorksheetColIterator")]
pub struct PyWorksheetColIterator {
    pub(crate) wb: Arc<RwLock<Workbook>>,
    pub(crate) original_package: Option<Arc<[u8]>>,
    pub(crate) sheet_title: Arc<RwLock<String>>,
    pub(crate) c_current: u32,
    pub(crate) c_end: u32,
    pub(crate) r_start: u32,
    pub(crate) r_end: u32,
    pub(crate) values_only: bool,
    pub(crate) data_only: bool,
    pub(crate) cached_sheet_idx: Option<usize>,
}

#[pymethods]
impl PyWorksheetColIterator {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__<'py>(&mut self, py: Python<'py>) -> PyResult<Option<Bound<'py, PyTuple>>> {
        if self.c_current > self.c_end {
            return Ok(None);
        }
        let c = self.c_current;
        self.c_current += 1;

        let wb = self.wb.read();
        let title_guard = self.sheet_title.read();
        let ws = if let Some(idx) = self.cached_sheet_idx {
            match wb.get_sheet_by_index(idx) {
                Some(ws) if ws.title == *title_guard => ws,
                _ => {
                    let ws = wb
                        .get_sheet(&title_guard)
                        .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
                        .map_err(map_rpyxl_err)?;
                    self.cached_sheet_idx =
                        wb.sheets().iter().position(|st| st.title == *title_guard);
                    ws
                }
            }
        } else {
            let ws = wb
                .get_sheet(&title_guard)
                .ok_or_else(|| RpyxlError::SheetNotFound((*title_guard).clone()))
                .map_err(map_rpyxl_err)?;
            self.cached_sheet_idx = wb.sheets().iter().position(|st| st.title == *title_guard);
            ws
        };

        let height = (self.r_end.saturating_sub(self.r_start) + 1) as usize;
        let mut col_items = Vec::with_capacity(height);

        if self.values_only {
            for r in self.r_start..=self.r_end {
                let cell_ref = ws.get_cell(r, c);
                let val = match cell_ref {
                    Some(cell) => match &cell.value {
                        CellValue::Formula { cached_value, .. } if self.data_only => {
                            cached_value.as_deref().unwrap_or(&CellValue::Empty)
                        }
                        _ => &cell.value,
                    },
                    None => &CellValue::Empty,
                };
                col_items.push(cell_value_to_python(py, val)?);
            }
        } else {
            let version = wb.version();
            for r in self.r_start..=self.r_end {
                let cell_ref = ws.get_cell(r, c);
                let val = match cell_ref {
                    Some(cell) => match &cell.value {
                        CellValue::Formula { cached_value, .. } if self.data_only => {
                            cached_value.as_deref().cloned().unwrap_or(CellValue::Empty)
                        }
                        _ => cell.value.clone(),
                    },
                    None => CellValue::Empty,
                };
                let py_cell = Bound::new(
                    py,
                    PyCell::new(
                        Arc::clone(&self.wb),
                        self.original_package.clone(),
                        Arc::clone(&self.sheet_title),
                        r,
                        c,
                        Some((version, val)),
                    ),
                )?;
                col_items.push(py_cell.into_any());
            }
        }

        Ok(Some(PyTuple::new_bound(py, col_items)))
    }
}

#[pyclass(name = "RowIterator")]
pub struct PyRowIterator {
    rx: std::sync::mpsc::Receiver<StreamingRowMessage>,
    pending: VecDeque<Vec<(u32, CellValue)>>,
    min_col: u32,
    max_col: Option<u32>,
    values_only: bool,
    data_only: bool,
    current_row_idx: u32,
    done: bool,
}

#[pymethods]
impl PyRowIterator {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__<'py>(&mut self, py: Python<'py>) -> PyResult<Option<Bound<'py, PyTuple>>> {
        if self.pending.is_empty() {
            if self.done {
                return Ok(None);
            }
            let rx = &mut self.rx;
            match py.allow_threads(move || rx.recv()) {
                Ok(Ok(Some(batch))) => {
                    self.pending.extend(batch);
                }
                Ok(Ok(None)) | Err(_) => {
                    self.done = true;
                    return Ok(None);
                }
                Ok(Err(e)) => {
                    self.done = true;
                    return Err(map_rpyxl_err(e));
                }
            }
        }
        let mut cells = match self.pending.pop_front() {
            Some(c) => c,
            None => return Ok(None),
        };
        let row_num = self.current_row_idx;
        self.current_row_idx += 1;

        let effective_max_col = self
            .max_col
            .unwrap_or_else(|| cells.iter().map(|(c, _)| *c).max().unwrap_or(self.min_col));
        let width = (effective_max_col.saturating_sub(self.min_col) + 1) as usize;

        if cells.windows(2).any(|w| w[0].0 > w[1].0) {
            cells.sort_by_key(|(c, _)| *c);
        }

        let mut row_items = Vec::with_capacity(width);
        let mut cell_iter = cells.into_iter().peekable();

        if self.values_only {
            for col in self.min_col..=effective_max_col {
                if cell_iter.peek().map(|(c, _)| *c == col).unwrap_or(false) {
                    let (_, val) = cell_iter.next().unwrap();
                    let resolved = match val {
                        CellValue::Formula {
                            cached_value,
                            formula,
                        } => {
                            if self.data_only {
                                cached_value.map(|b| *b).unwrap_or(CellValue::Empty)
                            } else {
                                CellValue::Formula {
                                    cached_value,
                                    formula,
                                }
                            }
                        }
                        other => other,
                    };
                    row_items.push(cell_value_to_python(py, &resolved)?);
                } else {
                    row_items.push(py.None().into_bound(py));
                }
            }
        } else {
            for col in self.min_col..=effective_max_col {
                let coord = tuple_to_coordinate(row_num, col).map_err(map_rpyxl_err)?;
                let col_letter = get_column_letter(col).map_err(map_rpyxl_err)?;
                if cell_iter.peek().map(|(c, _)| *c == col).unwrap_or(false) {
                    let (_, val) = cell_iter.next().unwrap();
                    let dt = val.data_type();
                    let resolved = match val {
                        CellValue::Formula {
                            cached_value,
                            formula,
                        } => {
                            if self.data_only {
                                cached_value.map(|b| *b).unwrap_or(CellValue::Empty)
                            } else {
                                CellValue::Formula {
                                    cached_value,
                                    formula,
                                }
                            }
                        }
                        other => other,
                    };
                    let py_val = cell_value_to_python(py, &resolved)?.unbind();
                    let cell = Bound::new(
                        py,
                        PyReadOnlyCell {
                            row: row_num,
                            column: col,
                            coordinate: coord,
                            column_letter: col_letter,
                            value: py_val,
                            data_type: dt,
                        },
                    )?;
                    row_items.push(cell.into_any());
                } else {
                    let cell = Bound::new(
                        py,
                        PyReadOnlyCell {
                            row: row_num,
                            column: col,
                            coordinate: coord,
                            column_letter: col_letter,
                            value: py.None(),
                            data_type: "n",
                        },
                    )?;
                    row_items.push(cell.into_any());
                }
            }
        }
        Ok(Some(PyTuple::new_bound(py, row_items)))
    }
}

#[pyclass(name = "ReadOnlyWorksheet")]
pub struct PyReadOnlyWorksheet {
    source: WorkbookSource,
    title: String,
    target_path: String,
    shared_strings: Arc<SharedStringsTable>,
    styles: Arc<Styles>,
    min_row: Option<u32>,
    max_row: Option<u32>,
    min_col: Option<u32>,
    max_col: Option<u32>,
    data_only: bool,
}

#[pymethods]
impl PyReadOnlyWorksheet {
    #[getter]
    pub fn title(&self) -> &str {
        &self.title
    }

    #[getter]
    pub fn min_row(&self) -> Option<u32> {
        self.min_row
    }

    #[getter]
    pub fn max_row(&self) -> Option<u32> {
        self.max_row
    }

    #[getter]
    pub fn min_column(&self) -> Option<u32> {
        self.min_col
    }

    #[getter]
    pub fn max_column(&self) -> Option<u32> {
        self.max_col
    }

    #[getter]
    pub fn dimensions(&self) -> PyResult<String> {
        let start = tuple_to_coordinate(self.min_row.unwrap_or(1), self.min_col.unwrap_or(1))
            .map_err(map_rpyxl_err)?;
        let end = tuple_to_coordinate(self.max_row.unwrap_or(1), self.max_col.unwrap_or(1))
            .map_err(map_rpyxl_err)?;
        Ok(format!("{}:{}", start, end))
    }

    pub fn calculate_dimension(&self) -> PyResult<String> {
        self.dimensions()
    }

    pub fn cell<'py>(&self, py: Python<'py>, row: u32, column: u32) -> PyResult<PyReadOnlyCell> {
        let cell_val = py
            .allow_threads(|| {
                let mut archive = zip::ZipArchive::new(self.source.open()?)
                    .map_err(|e| RpyxlError::IoError(format!("Invalid zip: {}", e)))?;
                rpyxl_ooxml::validate_zip_archive_security(&mut archive)?;
                let sheet_file = archive
                    .by_name(&self.target_path)
                    .map_err(|e| RpyxlError::IoError(format!("Cannot open sheet XML: {}", e)))?;
                read_single_cell(
                    sheet_file,
                    row,
                    column,
                    &self.shared_strings,
                    &self.styles,
                    self.data_only,
                )
            })
            .map_err(map_rpyxl_err)?;

        let dt = cell_val.data_type();
        let py_val = cell_value_to_python(py, &cell_val)?.unbind();
        let coord = tuple_to_coordinate(row, column).map_err(map_rpyxl_err)?;
        let col_letter = get_column_letter(column).map_err(map_rpyxl_err)?;

        Ok(PyReadOnlyCell {
            row,
            column,
            coordinate: coord,
            column_letter: col_letter,
            value: py_val,
            data_type: dt,
        })
    }

    pub fn __getitem__<'py>(
        &self,
        py: Python<'py>,
        key: &Bound<'py, PyAny>,
    ) -> PyResult<Bound<'py, PyAny>> {
        let key_str = key.extract::<String>()?;
        if key_str.contains(':') {
            let (min_r, min_c, max_r, max_c) = range_boundaries(&key_str).map_err(map_rpyxl_err)?;
            let mut outer = Vec::with_capacity((max_r - min_r + 1) as usize);
            for r in min_r..=max_r {
                let mut inner = Vec::with_capacity((max_c - min_c + 1) as usize);
                for c in min_c..=max_c {
                    let cell = self.cell(py, r, c)?;
                    inner.push(Bound::new(py, cell)?.into_any());
                }
                outer.push(PyTuple::new_bound(py, inner));
            }
            Ok(PyTuple::new_bound(py, outer).into_any())
        } else {
            let (r, c) = coordinate_to_tuple(&key_str).map_err(map_rpyxl_err)?;
            let cell = self.cell(py, r, c)?;
            Ok(Bound::new(py, cell)?.into_any())
        }
    }

    pub fn __setitem__(&self, _key: &str, _value: &Bound<'_, PyAny>) -> PyResult<()> {
        Err(PyTypeError::new_err("Worksheet is read-only"))
    }

    pub fn append(&self, _iterable: &Bound<'_, PyAny>) -> PyResult<u32> {
        Err(PyTypeError::new_err("Worksheet is read-only"))
    }

    #[pyo3(signature = (min_row=None, max_row=None, min_col=None, max_col=None, values_only=false))]
    pub fn iter_rows(
        &self,
        min_row: Option<u32>,
        max_row: Option<u32>,
        min_col: Option<u32>,
        max_col: Option<u32>,
        values_only: bool,
    ) -> PyResult<PyRowIterator> {
        let r_start = min_row.or(self.min_row).unwrap_or(1);
        let r_end = max_row.or(self.max_row).unwrap_or(1_048_576);
        let c_start = min_col.or(self.min_col).unwrap_or(1);
        let c_end_filter = max_col.or(self.max_col).unwrap_or(16_384);
        let c_end_spec = max_col.or(self.max_col);

        const BATCH_SIZE: usize = 128;
        let (tx, rx) = std::sync::mpsc::sync_channel::<StreamingRowMessage>(16);

        let source = self.source.clone();
        let target_path = self.target_path.clone();
        let shared_strings = Arc::clone(&self.shared_strings);
        let styles = Arc::clone(&self.styles);
        let data_only = self.data_only;

        std::thread::spawn(move || {
            let reader = match source.open() {
                Ok(reader) => reader,
                Err(e) => {
                    let _ = tx.send(Err(e));
                    return;
                }
            };
            let mut archive = match zip::ZipArchive::new(reader) {
                Ok(a) => a,
                Err(e) => {
                    let _ = tx.send(Err(RpyxlError::IoError(format!("Invalid zip: {}", e))));
                    return;
                }
            };
            let sheet_file = match archive.by_name(&target_path) {
                Ok(f) => f,
                Err(e) => {
                    let _ = tx.send(Err(RpyxlError::IoError(format!(
                        "Cannot open {}: {}",
                        target_path, e
                    ))));
                    return;
                }
            };

            let mut reader = StreamingRowReader::new(
                sheet_file,
                shared_strings,
                styles,
                r_start,
                r_end,
                c_start,
                c_end_filter,
                data_only,
            );

            let mut batch: Vec<Vec<(u32, CellValue)>> = Vec::with_capacity(BATCH_SIZE);
            let mut next_expected = r_start;
            loop {
                match reader.next_xml_row() {
                    Ok(Some((xml_row, cells))) => {
                        while next_expected < xml_row {
                            batch.push(Vec::new());
                            if batch.len() >= BATCH_SIZE {
                                if tx.send(Ok(Some(std::mem::take(&mut batch)))).is_err() {
                                    return;
                                }
                                batch.reserve(BATCH_SIZE);
                            }
                            next_expected += 1;
                        }
                        batch.push(cells);
                        if batch.len() >= BATCH_SIZE {
                            if tx.send(Ok(Some(std::mem::take(&mut batch)))).is_err() {
                                return;
                            }
                            batch.reserve(BATCH_SIZE);
                        }
                        next_expected = xml_row + 1;
                    }
                    Ok(None) => break,
                    Err(e) => {
                        let _ = tx.send(Err(e));
                        return;
                    }
                }
            }
            if !batch.is_empty() && tx.send(Ok(Some(batch))).is_err() {
                return;
            }
            let _ = tx.send(Ok(None));
        });

        Ok(PyRowIterator {
            rx,
            pending: VecDeque::with_capacity(BATCH_SIZE),
            min_col: c_start,
            max_col: c_end_spec,
            values_only,
            data_only: self.data_only,
            current_row_idx: r_start,
            done: false,
        })
    }

    #[getter]
    pub fn values(&self) -> PyResult<PyRowIterator> {
        self.iter_rows(None, None, None, None, true)
    }

    #[getter]
    pub fn rows(&self) -> PyResult<PyRowIterator> {
        self.iter_rows(None, None, None, None, false)
    }

    pub fn __repr__(&self) -> String {
        format!("<ReadOnlyWorksheet \"{}\">", self.title)
    }
}

#[pyclass(name = "ReadOnlyWorkbook")]
pub struct PyReadOnlyWorkbook {
    source: WorkbookSource,
    sheet_infos: Vec<SheetInfo>,
    shared_strings: Arc<SharedStringsTable>,
    styles: Arc<Styles>,
    active_index: usize,
    data_only: bool,
    is_closed: bool,
}

#[pymethods]
impl PyReadOnlyWorkbook {
    #[getter]
    pub fn read_only(&self) -> bool {
        true
    }

    #[getter]
    pub fn data_only(&self) -> bool {
        self.data_only
    }

    #[getter]
    pub fn sheetnames(&self) -> Vec<String> {
        self.sheet_infos.iter().map(|s| s.name.clone()).collect()
    }

    #[getter]
    pub fn active(&self) -> PyResult<PyReadOnlyWorksheet> {
        if self.sheet_infos.is_empty() {
            return Err(PyKeyError::new_err("Workbook has no sheets"));
        }
        let idx = if self.active_index < self.sheet_infos.len() {
            self.active_index
        } else {
            0
        };
        let info = &self.sheet_infos[idx];
        Ok(PyReadOnlyWorksheet {
            source: self.source.clone(),
            title: info.name.clone(),
            target_path: info.target_path.clone(),
            shared_strings: Arc::clone(&self.shared_strings),
            styles: Arc::clone(&self.styles),
            min_row: info.min_row,
            max_row: info.max_row,
            min_col: info.min_col,
            max_col: info.max_col,
            data_only: self.data_only,
        })
    }

    #[getter]
    pub fn worksheets(&self) -> Vec<PyReadOnlyWorksheet> {
        self.sheet_infos
            .iter()
            .map(|info| PyReadOnlyWorksheet {
                source: self.source.clone(),
                title: info.name.clone(),
                target_path: info.target_path.clone(),
                shared_strings: Arc::clone(&self.shared_strings),
                styles: Arc::clone(&self.styles),
                min_row: info.min_row,
                max_row: info.max_row,
                min_col: info.min_col,
                max_col: info.max_col,
                data_only: self.data_only,
            })
            .collect()
    }

    pub fn __getitem__(&self, title: &str) -> PyResult<PyReadOnlyWorksheet> {
        let info = self
            .sheet_infos
            .iter()
            .find(|s| s.name == title)
            .ok_or_else(|| PyKeyError::new_err(format!("Worksheet {} does not exist.", title)))?;

        Ok(PyReadOnlyWorksheet {
            source: self.source.clone(),
            title: info.name.clone(),
            target_path: info.target_path.clone(),
            shared_strings: Arc::clone(&self.shared_strings),
            styles: Arc::clone(&self.styles),
            min_row: info.min_row,
            max_row: info.max_row,
            min_col: info.min_col,
            max_col: info.max_col,
            data_only: self.data_only,
        })
    }

    pub fn __contains__(&self, title: &str) -> bool {
        self.sheet_infos.iter().any(|s| s.name == title)
    }

    pub fn __len__(&self) -> usize {
        self.sheet_infos.len()
    }

    pub fn __iter__(&self) -> PyReadOnlyWorkbookIter {
        PyReadOnlyWorkbookIter {
            source: self.source.clone(),
            sheet_infos: self.sheet_infos.clone(),
            shared_strings: Arc::clone(&self.shared_strings),
            styles: Arc::clone(&self.styles),
            data_only: self.data_only,
            index: 0,
        }
    }

    pub fn close(&mut self) -> PyResult<()> {
        self.is_closed = true;
        Ok(())
    }

    pub fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    #[pyo3(signature = (_exc_type=None, _exc_val=None, _exc_tb=None))]
    pub fn __exit__(
        &mut self,
        _exc_type: Option<&Bound<'_, PyAny>>,
        _exc_val: Option<&Bound<'_, PyAny>>,
        _exc_tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        self.close()?;
        Ok(false)
    }

    pub fn __repr__(&self) -> String {
        format!("<ReadOnlyWorkbook sheetnames={:?}>", self.sheetnames())
    }
}

#[pyclass]
pub struct PyReadOnlyWorkbookIter {
    source: WorkbookSource,
    sheet_infos: Vec<SheetInfo>,
    shared_strings: Arc<SharedStringsTable>,
    styles: Arc<Styles>,
    data_only: bool,
    index: usize,
}

#[pymethods]
impl PyReadOnlyWorkbookIter {
    fn __iter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    fn __next__(&mut self) -> Option<PyReadOnlyWorksheet> {
        if self.index < self.sheet_infos.len() {
            let info = &self.sheet_infos[self.index];
            self.index += 1;
            Some(PyReadOnlyWorksheet {
                source: self.source.clone(),
                title: info.name.clone(),
                target_path: info.target_path.clone(),
                shared_strings: Arc::clone(&self.shared_strings),
                styles: Arc::clone(&self.styles),
                min_row: info.min_row,
                max_row: info.max_row,
                min_col: info.min_col,
                max_col: info.max_col,
                data_only: self.data_only,
            })
        } else {
            None
        }
    }
}

// -------------------------------------------------------------
// Public load_workbook binding
// -------------------------------------------------------------

#[pyfunction]
#[pyo3(signature = (path, read_only=false, data_only=false))]
pub fn load_workbook<'py>(
    py: Python<'py>,
    path: &Bound<'_, PyAny>,
    read_only: bool,
    data_only: bool,
) -> PyResult<Bound<'py, PyAny>> {
    if read_only {
        let source = workbook_source(path)?;
        let package = py
            .allow_threads(|| XlsxPackage::from_reader(source.open()?, true, data_only))
            .map_err(map_rpyxl_err)?;
        let ro_wb = PyReadOnlyWorkbook {
            source,
            sheet_infos: package.sheets,
            shared_strings: package.shared_strings,
            styles: package.styles,
            active_index: package.active_sheet_index,
            data_only,
            is_closed: false,
        };
        Ok(Bound::new(py, ro_wb)?.into_any())
    } else {
        let snapshot = editable_workbook_snapshot(path)?;
        let archive = Arc::clone(&snapshot);
        let wb = py
            .allow_threads(move || -> RpyxlResult<Workbook> {
                let mut package =
                    XlsxPackage::from_reader(Cursor::new(Arc::clone(&archive)), false, data_only)?;
                let mut wb = package.to_workbook()?;
                if wb.sheets().iter().all(|sheet| sheet.xml_template.is_some())
                    && !package_may_have_macros(&mut package)
                {
                    if let (Some(styles_path), Some(styles_xml)) =
                        (&package.styles_path, package.styles.source_xml())
                    {
                        wb.package_template = Some(Arc::new(PackageTemplate {
                            archive,
                            workbook_path: package.workbook_path.clone(),
                            styles_path: styles_path.clone(),
                            styles_xml: styles_xml.to_owned(),
                            sheet_parts: package
                                .sheets
                                .iter()
                                .map(|sheet| sheet.target_path.clone())
                                .collect(),
                            sheet_names: package
                                .sheets
                                .iter()
                                .map(|sheet| sheet.name.clone())
                                .collect(),
                            active_index: package.active_sheet_index,
                            date_1904: package.styles.date_1904,
                        }));
                    }
                }
                Ok(wb)
            })
            .map_err(map_rpyxl_err)?;
        let py_wb = PyWorkbook {
            wb: Arc::new(RwLock::new(wb)),
            original_package: Some(snapshot),
        };
        Ok(Bound::new(py, py_wb)?.into_any())
    }
}

// -----------------------------------------------------------------------------
// Write-Only Streaming Implementation
// -----------------------------------------------------------------------------

#[pyclass(name = "WriteOnlyWorksheet")]
pub struct PyWriteOnlyWorksheet {
    sheet: Arc<RwLock<WriteOnlySheet>>,
}

#[pymethods]
impl PyWriteOnlyWorksheet {
    #[getter]
    pub fn title(&self) -> String {
        self.sheet.read().title().to_string()
    }

    #[setter]
    pub fn set_title(&self, title: String) {
        self.sheet.write().set_title(&title);
    }

    pub fn append(&self, iterable: &Bound<'_, PyAny>) -> PyResult<()> {
        let values = if let Ok(dict) = iterable.downcast::<PyDict>() {
            dict_to_cell_row(dict)?
        } else if let Ok(tuple) = iterable.downcast::<PyTuple>() {
            let mut vals = Vec::with_capacity(tuple.len());
            for item in tuple.iter() {
                vals.push(python_value_to_cell_value(&item)?);
            }
            vals
        } else if let Ok(list) = iterable.downcast::<PyList>() {
            let mut vals = Vec::with_capacity(list.len());
            for item in list.iter() {
                vals.push(python_value_to_cell_value(&item)?);
            }
            vals
        } else {
            let mut vals = Vec::new();
            for item in iterable.iter()? {
                let item_val = item?;
                vals.push(python_value_to_cell_value(&item_val)?);
            }
            vals
        };

        let mut sheet = self.sheet.write();
        sheet.append_row(&values).map_err(map_rpyxl_err)
    }

    pub fn append_rows(&self, rows: &Bound<'_, PyAny>) -> PyResult<()> {
        let mut sheet = self.sheet.write();
        let mut values = Vec::new();
        for row in rows.iter()? {
            let row = row?;
            if let Ok(dict) = row.downcast::<PyDict>() {
                let full_row = dict_to_cell_row(dict)?;
                sheet.append_row(&full_row).map_err(map_rpyxl_err)?;
            } else if let Ok(tuple) = row.downcast::<PyTuple>() {
                values.clear();
                values.reserve(tuple.len());
                for item in tuple.iter() {
                    values.push(python_value_to_cell_value(&item)?);
                }
                sheet.append_row(&values).map_err(map_rpyxl_err)?;
            } else if let Ok(list) = row.downcast::<PyList>() {
                values.clear();
                values.reserve(list.len());
                for item in list.iter() {
                    values.push(python_value_to_cell_value(&item)?);
                }
                sheet.append_row(&values).map_err(map_rpyxl_err)?;
            } else {
                values.clear();
                for item in row.iter()? {
                    let item_val = item?;
                    values.push(python_value_to_cell_value(&item_val)?);
                }
                sheet.append_row(&values).map_err(map_rpyxl_err)?;
            }
        }
        Ok(())
    }

    pub fn append_arrow(&self, obj: &Bound<'_, PyAny>) -> PyResult<u64> {
        let sheet_arc = Arc::clone(&self.sheet);
        crate::arrow::consume_arrow_stream(obj, |batch| {
            let mut sheet = sheet_arc.write();
            sheet.append_rows(&batch).map_err(map_rpyxl_err)
        })
    }

    pub fn extend(&self, rows: &Bound<'_, PyAny>) -> PyResult<()> {
        self.append_rows(rows)
    }

    pub fn close(&self) -> PyResult<()> {
        Ok(())
    }

    pub fn __getitem__(&self, _key: &Bound<'_, PyAny>) -> PyResult<()> {
        Err(PyTypeError::new_err(
            "'WriteOnlyWorksheet' object is not subscriptable",
        ))
    }

    #[pyo3(signature = (_row=1, _column=1, _value=None))]
    pub fn cell(&self, _row: u32, _column: u32, _value: Option<&Bound<'_, PyAny>>) -> PyResult<()> {
        Err(PyAttributeError::new_err(
            "'WriteOnlyWorksheet' object has no attribute 'cell'",
        ))
    }

    pub fn iter_rows(&self) -> PyResult<()> {
        Err(PyAttributeError::new_err(
            "'WriteOnlyWorksheet' object has no attribute 'iter_rows'",
        ))
    }

    pub fn __repr__(&self) -> String {
        format!("<WriteOnlyWorksheet {:?}>", self.sheet.read().title())
    }
}

#[pyclass(name = "WriteOnlyWorkbook")]
pub struct PyWriteOnlyWorkbook {
    sheets: Vec<Arc<RwLock<WriteOnlySheet>>>,
    closed: bool,
    compression_level: Option<i32>,
}

#[pymethods]
impl PyWriteOnlyWorkbook {
    #[new]
    pub fn new() -> Self {
        Self {
            sheets: Vec::new(),
            closed: false,
            compression_level: None,
        }
    }

    #[getter]
    pub fn compression_level(&self) -> Option<i32> {
        self.compression_level
    }

    #[setter]
    pub fn set_compression_level(&mut self, level: Option<i32>) {
        self.compression_level = level;
    }

    #[getter]
    pub fn write_only(&self) -> bool {
        true
    }

    #[getter]
    pub fn read_only(&self) -> bool {
        false
    }

    #[getter]
    pub fn sheetnames(&self) -> Vec<String> {
        self.sheets
            .iter()
            .map(|s| s.read().title().to_string())
            .collect()
    }

    #[getter]
    pub fn worksheets(&self) -> Vec<PyWriteOnlyWorksheet> {
        self.sheets
            .iter()
            .map(|s| PyWriteOnlyWorksheet {
                sheet: Arc::clone(s),
            })
            .collect()
    }

    #[pyo3(signature = (title=None, index=None))]
    pub fn create_sheet(
        &mut self,
        title: Option<String>,
        index: Option<usize>,
    ) -> PyResult<PyWriteOnlyWorksheet> {
        if self.closed {
            return Err(PyValueError::new_err("Workbook is closed"));
        }

        let sheet_title = title.unwrap_or_else(|| format!("Sheet{}", self.sheets.len() + 1));

        let sheet = WriteOnlySheet::new(&sheet_title).map_err(map_rpyxl_err)?;
        let sheet_arc = Arc::new(RwLock::new(sheet));

        if let Some(idx) = index {
            if idx < self.sheets.len() {
                self.sheets.insert(idx, Arc::clone(&sheet_arc));
            } else {
                self.sheets.push(Arc::clone(&sheet_arc));
            }
        } else {
            self.sheets.push(Arc::clone(&sheet_arc));
        }

        Ok(PyWriteOnlyWorksheet { sheet: sheet_arc })
    }

    pub fn __getitem__(&self, key: &Bound<'_, PyAny>) -> PyResult<PyWriteOnlyWorksheet> {
        if let Ok(name) = key.extract::<String>() {
            for sheet in &self.sheets {
                if sheet.read().title() == name {
                    return Ok(PyWriteOnlyWorksheet {
                        sheet: Arc::clone(sheet),
                    });
                }
            }
            Err(PyKeyError::new_err(format!(
                "Worksheet {} does not exist.",
                name
            )))
        } else if let Ok(idx) = key.extract::<isize>() {
            let len = self.sheets.len() as isize;
            let norm_idx = if idx < 0 { len + idx } else { idx };
            if norm_idx >= 0 && (norm_idx as usize) < self.sheets.len() {
                Ok(PyWriteOnlyWorksheet {
                    sheet: Arc::clone(&self.sheets[norm_idx as usize]),
                })
            } else {
                Err(PyIndexError::new_err("Worksheet index out of range"))
            }
        } else {
            Err(PyTypeError::new_err("Sheet key must be str or int"))
        }
    }

    pub fn index(&self, worksheet: &Bound<'_, PyWriteOnlyWorksheet>) -> PyResult<usize> {
        let title = worksheet.borrow().title();
        self.sheets
            .iter()
            .position(|s| s.read().title() == title)
            .ok_or_else(|| {
                PyValueError::new_err(format!("Worksheet '{}' is not in workbook", title))
            })
    }

    pub fn save(&mut self, path: &Bound<'_, PyAny>) -> PyResult<()> {
        if self.closed {
            return Err(PyValueError::new_err("Workbook is closed"));
        }
        if self.sheets.is_empty() {
            return Err(PyValueError::new_err(
                "Cannot save empty write-only workbook",
            ));
        }

        let py = path.py();
        let destination = filesystem_path(path)?;
        if destination.is_none() {
            check_binary_writer(path)?;
        }
        let sheets = self.sheets.clone();
        let level = self.compression_level;
        let bytes = py
            .allow_threads(move || {
                // Acquire and drop every native lock while detached from Python.
                let mut sheet_guards: Vec<_> = sheets.iter().map(|s| s.write()).collect();
                let mut refs: Vec<&mut WriteOnlySheet> =
                    sheet_guards.iter_mut().map(|g| &mut **g).collect();
                if let Some(destination) = destination {
                    rpyxl_ooxml::save_write_only_workbook_with_compression(
                        destination,
                        &mut refs,
                        level,
                    )?;
                    Ok::<_, RpyxlError>(None)
                } else {
                    let mut buffer = Cursor::new(Vec::new());
                    rpyxl_ooxml::write_write_only_workbook_with_compression(
                        &mut buffer,
                        &mut refs,
                        level,
                    )?;
                    Ok(Some(buffer.into_inner()))
                }
            })
            .map_err(map_rpyxl_err)?;
        if let Some(bytes) = bytes {
            write_binary_output(path, &bytes)?;
        }
        Ok(())
    }

    pub fn close(&mut self) -> PyResult<()> {
        self.closed = true;
        self.sheets.clear();
        Ok(())
    }

    pub fn __enter__(slf: PyRef<'_, Self>) -> PyRef<'_, Self> {
        slf
    }

    #[pyo3(signature = (_exc_type=None, _exc_val=None, _exc_tb=None))]
    pub fn __exit__(
        &mut self,
        _exc_type: Option<&Bound<'_, PyAny>>,
        _exc_val: Option<&Bound<'_, PyAny>>,
        _exc_tb: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<bool> {
        self.close()?;
        Ok(false)
    }

    pub fn __repr__(&self) -> String {
        let titles: Vec<String> = self
            .sheets
            .iter()
            .map(|s| s.read().title().to_string())
            .collect();
        format!("<WriteOnlyWorkbook sheetnames={:?}>", titles)
    }
}

impl Default for PyWriteOnlyWorkbook {
    fn default() -> Self {
        Self::new()
    }
}
