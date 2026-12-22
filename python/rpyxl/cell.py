"""Lightweight cell views. No Python cell grid is retained."""

from copy import deepcopy
from datetime import date, datetime, time

from ._compat import cell_metadata_property
from ._core import Cell as NativeCell
from ._models import CellMetadata, Hyperlink, column_letter

_LETTERS = tuple([""] + [chr(64 + i) for i in range(1, 27)])


class Cell:
    __slots__ = (
        "_native",
        "parent",
        "_metadata",
        "_row",
        "_column",
        "_coordinate",
        "_native_style_combo",
        "_native_style_id",
    )

    def __init__(self, parent, native, row=None, column=None, coordinate=None):
        self.parent = parent
        self._native = native
        self._metadata = None
        self._row = row
        self._column = column
        self._coordinate = coordinate
        self._native_style_combo = None
        self._native_style_id = -2

    def __getattr__(self, name):
        return getattr(self._native, name)

    @property
    def row(self):
        if self._row is not None:
            return self._row
        return self._native.row

    @property
    def column(self):
        if self._column is not None:
            return self._column
        return self._native.column

    @property
    def coordinate(self):
        if self._coordinate is not None:
            return self._coordinate
        col = self._column
        row = self._row
        if col is not None and row is not None:
            if 1 <= col <= 26:
                coord = f"{_LETTERS[col]}{row}"
            else:
                coord = f"{column_letter(col)}{row}"
            self._coordinate = coord
            return coord
        coord = self._native.coordinate
        self._coordinate = coord
        return coord

    @property
    def column_letter(self):
        col = self._column
        if col is not None:
            if 1 <= col <= 26:
                return _LETTERS[col]
            return column_letter(col)
        return self._native.column_letter

    @property
    def value(self):
        return self._native.value

    @value.setter
    def value(self, value):
        self.parent._check_writable()
        if self.parent._is_merged(self.column, self.row):
            raise AttributeError("MergedCell value is read-only")
        self._native.value = value

    @property
    def internal_value(self):
        return self.value

    @property
    def data_type(self):
        return self._native.data_type

    @data_type.setter
    def data_type(self, value):
        self.parent._check_writable()
        self._native.data_type = value

    @property
    def number_format(self):
        if not self.parent.parent.read_only:
            return self._native.number_format
        sheet = self.parent
        # Loading the shared metadata first gives the same warning and lifecycle
        # semantics as font/fill access. Only styled coordinates are retained.
        _ = sheet._metadata
        if sheet._number_formats is None:
            from ._compat import read_number_formats

            sheet._number_formats = read_number_formats(sheet.parent._source, sheet.title)
        return sheet._number_formats.get(self.coordinate, "General")

    @number_format.setter
    def number_format(self, value):
        self.parent._check_writable()
        self._native.number_format = value

    @property
    def is_date(self):
        if hasattr(self._native, "is_date"):
            return self._native.is_date
        return isinstance(self.value, (date, datetime, time))

    font = cell_metadata_property("font")
    fill = cell_metadata_property("fill")
    border = cell_metadata_property("border")
    alignment = cell_metadata_property("alignment")
    protection = cell_metadata_property("protection")

    @property
    def comment(self):
        return self.parent._metadata.cells.get(self.coordinate, CellMetadata()).comment

    @comment.setter
    def comment(self, value):
        self.parent._check_writable()
        metadata = self.parent._metadata.cells.setdefault(self.coordinate, CellMetadata())
        metadata.comment = deepcopy(value)
        # Clear old native annotations; the sidecar is authoritative (and can
        # represent authors and richer hyperlink fields that native cannot).
        self._native.comment = None

    @property
    def hyperlink(self):
        return self.parent._metadata.cells.get(self.coordinate, CellMetadata()).hyperlink

    @hyperlink.setter
    def hyperlink(self, value):
        self.parent._check_writable()
        if isinstance(value, str):
            value = Hyperlink(ref=self.coordinate, target=value)
        else:
            value = deepcopy(value)
            if value is not None:
                value.ref = self.coordinate
        self.parent._metadata.cells.setdefault(self.coordinate, CellMetadata()).hyperlink = value
        self._native.hyperlink = None
        if value is not None and self.value is None:
            self.value = value.target or value.location

    @property
    def has_style(self):
        workbook = self.parent.parent
        if workbook._native_style_reader is not None:
            from ._compat import STYLE_DEFAULTS

            return self.number_format != "General" or any(
                workbook._native_style_reader.get(self, name) != default()
                for name, default in STYLE_DEFAULTS.items()
            )
        writer = workbook._native_style_writer
        if writer is not None and writer.active and self._metadata is None:
            from ._compat import STYLE_DEFAULTS

            combo = writer.get_combo(self)
            return self.number_format != "General" or any(
                val is not None and val != default()
                for val, default in zip(combo, STYLE_DEFAULTS.values())
            )
        metadata = self.parent._metadata.cells.get(self.coordinate)
        if metadata is not None:
            from ._compat import STYLE_DEFAULTS

            if any(
                getattr(metadata, name) is not None and getattr(metadata, name) != default()
                for name, default in STYLE_DEFAULTS.items()
            ):
                return True
        return self.number_format != "General"

    def offset(self, row=0, column=0):
        return self.parent.cell(self.row + row, self.column + column)

    def __repr__(self):
        return f"<Cell {self.parent.title!r}.{self.coordinate}>"


class MergedCell(Cell):
    @property
    def value(self):
        return None

    @value.setter
    def value(self, value):
        raise AttributeError("MergedCell value is read-only")


TYPE_STRING = "s"
TYPE_FORMULA = "f"
TYPE_NUMERIC = "n"
TYPE_BOOL = "b"
TYPE_NULL = "n"
TYPE_INLINE = "inlineStr"
TYPE_ERROR = "e"
TYPE_FORMULA_CACHE_STRING = "str"
TYPE_DATE = "d"

__all__ = [
    "TYPE_BOOL",
    "TYPE_DATE",
    "TYPE_ERROR",
    "TYPE_FORMULA",
    "TYPE_FORMULA_CACHE_STRING",
    "TYPE_INLINE",
    "TYPE_NULL",
    "TYPE_NUMERIC",
    "TYPE_STRING",
    "Cell",
    "MergedCell",
    "NativeCell",
]
