"""Worksheet facade: native values, sparse feature sidecars."""

from .._compat import (
    coordinate,
    metadata_property,
    move_metadata,
    structural_metadata,
)
from .._core import Worksheet as NativeWorksheet
from .._models import CellMetadata, column_letter, coordinate_parts, range_bounds
from ..cell import Cell, MergedCell

_LETTERS = tuple([""] + [chr(64 + i) for i in range(1, 27)])


class Worksheet:
    SHEETSTATE_VISIBLE = "visible"
    SHEETSTATE_HIDDEN = "hidden"
    SHEETSTATE_VERYHIDDEN = "veryHidden"
    ORIENTATION_PORTRAIT = "portrait"
    ORIENTATION_LANDSCAPE = "landscape"
    PAPERSIZE_A4 = 9
    PAPERSIZE_LETTER = 1

    def __init__(self, parent, native):
        self.parent = parent
        self._native = native
        self._number_formats = None
        self._write_only = getattr(parent, "write_only", False)
        self._read_only = getattr(parent, "read_only", False)

    def __getattr__(self, name):
        return getattr(self._native, name)

    def _check_writable(self):
        if self._read_only:
            raise TypeError("Cannot modify a read-only workbook")
        if self.parent._closed:
            raise ValueError("Workbook is closed")

    @property
    def _metadata(self):
        return self.parent._sheet_metadata(self.title)

    @property
    def _cells(self):
        return self._metadata.cells

    @property
    def title(self):
        return self._native.title

    @title.setter
    def title(self, value):
        self.parent._rename_sheet(self, value)

    merged_cells = metadata_property("merged_cells")
    column_dimensions = metadata_property("column_dimensions")
    row_dimensions = metadata_property("row_dimensions")
    auto_filter = metadata_property("auto_filter")
    sheet_properties = metadata_property("sheet_properties")
    protection = metadata_property("protection")
    page_setup = metadata_property("page_setup")
    data_validations = metadata_property("data_validations")
    conditional_formatting = metadata_property("conditional_formatting")
    tables = metadata_property("tables")
    _charts = metadata_property("charts")

    @property
    def freeze_panes(self):
        if self.parent._book is None and hasattr(self._native, "freeze_panes"):
            return self._native.freeze_panes
        val = self._metadata.freeze_panes
        if val is None and hasattr(self._native, "freeze_panes"):
            return self._native.freeze_panes
        return val

    @freeze_panes.setter
    def freeze_panes(self, value):
        self._check_writable()
        value = getattr(value, "coordinate", value)
        if value is not None:
            col, row = coordinate_parts(value)
            value = coordinate(col, row)
        coord = None if value == "A1" else value
        if self.parent._book is not None:
            self._metadata.freeze_panes = coord
        try:
            self._native.freeze_panes = coord
        except (AttributeError, TypeError):
            self._metadata.freeze_panes = coord

    @property
    def sheet_state(self):
        return self._metadata.sheet_state

    @sheet_state.setter
    def sheet_state(self, value):
        self._check_writable()
        if value not in ("visible", "hidden", "veryHidden"):
            raise ValueError("Invalid sheet state")
        self._metadata.sheet_state = value

    def _is_merged(self, col, row):
        # Ordinary value access must not trigger lazy read-only metadata loading.
        if self.parent._native_style_reader is not None and not self.parent._full_metadata_loaded:
            return self._native._is_merged_cell(row, col)
        book = self.parent._book
        metadata = book.sheets.get(self.title) if book is not None else None
        if metadata is not None and metadata.merged_cells.ranges:
            for merged in metadata.merged_cells:
                bounds = getattr(merged, "bounds", None)
                if bounds is None:
                    bounds = range_bounds(str(merged))
                c1, r1, c2, r2 = bounds
                if c1 <= col <= c2 and r1 <= row <= r2:
                    return (col, row) != (c1, r1)
        return False

    @property
    def _may_have_merges(self):
        if self.parent._native_style_reader is not None and not self.parent._full_metadata_loaded:
            return True
        book = self.parent._book
        if book is None:
            return False
        metadata = book.sheets.get(self.title)
        return bool(metadata is not None and metadata.merged_cells.ranges)

    def _wrap_cell(self, native, row=None, column=None, coordinate=None):
        if not self._may_have_merges:
            return Cell(self, native, row=row, column=column, coordinate=coordinate)
        if self.parent._native_style_reader is not None and not self.parent._full_metadata_loaded:
            r = row if row is not None else native.row
            c = column if column is not None else native.column
            is_merged = self._native._is_merged_cell(r, c)
        else:
            r = row if row is not None else native.row
            c = column if column is not None else native.column
            is_merged = self._is_merged(c, r)
        cls = MergedCell if is_merged else Cell
        return cls(self, native, row=r, column=c, coordinate=coordinate)

    def _wrap_result(self, result):
        if isinstance(result, (tuple, list)):
            return tuple(self._wrap_result(item) for item in result)
        return self._wrap_cell(result)

    def cell(
        self,
        row,
        column,
        value=None,
        font=None,
        fill=None,
        border=None,
        alignment=None,
        protection=None,
    ):
        if not (1 <= row <= 1048576 and 1 <= column <= 16384):
            if not 1 <= row <= 1048576:
                raise ValueError("Row outside Excel limits")
            raise ValueError("Column outside Excel limits")
        if self._write_only:
            raise AttributeError("'WriteOnlyWorksheet' object has no attribute 'cell'")
        if self._read_only:
            if value is not None:
                self._check_writable()
            native = self._native.cell(row=row, column=column)
            return self._wrap_cell(native, row=row, column=column)

        if value is not None:
            if self._may_have_merges:
                cell = self._wrap_cell(
                    self._native.cell(row=row, column=column), row=row, column=column
                )
                cell.value = value
            else:
                native = self._native.cell(row=row, column=column, value=value)
                cell = Cell(self, native, row=row, column=column)
        else:
            native = self._native.cell(row=row, column=column)
            if not self._may_have_merges:
                cell = Cell(self, native, row=row, column=column)
            else:
                cell = self._wrap_cell(native, row=row, column=column)

        if (
            font is not None
            or fill is not None
            or border is not None
            or alignment is not None
            or protection is not None
        ):
            writer = self.parent._native_style_writer
            if writer is not None and writer.active and cell._metadata is None:
                if writer.set_components(
                    cell,
                    font=font,
                    fill=fill,
                    border=border,
                    alignment=alignment,
                    protection=protection,
                ):
                    return cell
            cells = self._cells
            coord = cell.coordinate
            meta = cells.get(coord)
            if meta is None:
                meta = cells[coord] = CellMetadata(row=row, column=column)
            pool = self.parent._style_pool
            if font is not None:
                meta.font = pool.assign(font)
            if fill is not None:
                meta.fill = pool.assign(fill)
            if border is not None:
                meta.border = pool.assign(border)
            if alignment is not None:
                meta.alignment = pool.assign(alignment)
            if protection is not None:
                meta.protection = pool.assign(protection)
            meta.style_dirty = True
            cell._metadata = meta
        return cell

    def apply_style(
        self,
        range_string,
        font=None,
        fill=None,
        border=None,
        alignment=None,
        protection=None,
    ):
        """Apply styles across a cell range in a fast bulk operation."""
        self._check_writable()
        c1, r1, c2, r2 = range_bounds(range_string)
        writer = self.parent._native_style_writer
        if writer is not None and writer.active:
            if writer.apply_style_rect(
                self,
                r1,
                c1,
                r2,
                c2,
                font=font,
                fill=fill,
                border=border,
                alignment=alignment,
                protection=protection,
            ):
                return
        pool = self.parent._style_pool
        f = pool.assign(font) if font is not None else None
        fi = pool.assign(fill) if fill is not None else None
        b = pool.assign(border) if border is not None else None
        a = pool.assign(alignment) if alignment is not None else None
        p = pool.assign(protection) if protection is not None else None
        cells = self._cells
        for r in range(r1, r2 + 1):
            for col in range(c1, c2 + 1):
                if 1 <= col <= 26:
                    coord = f"{_LETTERS[col]}{r}"
                else:
                    coord = f"{column_letter(col)}{r}"
                meta = cells.get(coord)
                if meta is None:
                    meta = cells[coord] = CellMetadata(row=r, column=col)
                if f is not None:
                    meta.font = f
                if fi is not None:
                    meta.fill = fi
                if b is not None:
                    meta.border = b
                if a is not None:
                    meta.alignment = a
                if p is not None:
                    meta.protection = p
                meta.style_dirty = True

    def __getitem__(self, key):
        return self._wrap_result(self._native[key])

    def __setitem__(self, key, value):
        self._check_writable()
        col, row = coordinate_parts(key)
        self.cell(row=row, column=col).value = value

    def __iter__(self):
        return self.iter_rows()

    def append(self, iterable):
        self._check_writable()
        return self._native.append(iterable)

    def append_arrow(self, arrow_obj):
        """Ingest a Polars/PyArrow/Pandas object implementing __arrow_c_stream__ with zero Python boxing."""
        self._check_writable()
        return self._native.append_arrow(arrow_obj)

    def append_rows(self, iterable_of_rows):
        """Append multiple rows in a high-performance single FFI crossing.

        Supports Arrow streams (Polars/PyArrow/Pandas via __arrow_c_stream__),
        lists/tuples of rows, and 2D NumPy arrays.
        """
        self._check_writable()
        if hasattr(iterable_of_rows, "__arrow_c_stream__") and hasattr(
            self._native, "append_arrow"
        ):
            try:
                return self._native.append_arrow(iterable_of_rows)
            except TypeError:
                pass
        if hasattr(iterable_of_rows, "itertuples") and callable(
            getattr(iterable_of_rows, "itertuples")
        ):
            iterable_of_rows = iterable_of_rows.itertuples(index=False, name=None)
        elif hasattr(iterable_of_rows, "iter_rows") and callable(
            getattr(iterable_of_rows, "iter_rows")
        ):
            iterable_of_rows = iterable_of_rows.iter_rows()
        elif (
            hasattr(iterable_of_rows, "tolist")
            and callable(getattr(iterable_of_rows, "tolist"))
            and getattr(iterable_of_rows, "ndim", 0) == 2
        ):
            iterable_of_rows = iterable_of_rows.tolist()
        return self._native.append_rows(iterable_of_rows)

    def extend(self, iterable_of_rows):
        """Python collection protocol alias for append_rows."""
        return self.append_rows(iterable_of_rows)

    def iter_rows(self, min_row=None, max_row=None, min_col=None, max_col=None, values_only=False):
        if self._write_only:
            raise AttributeError("'WriteOnlyWorksheet' object has no attribute 'iter_rows'")
        args = {
            "min_row": min_row,
            "max_row": max_row,
            "min_col": min_col,
            "max_col": max_col,
        }
        if values_only:
            return iter(self._native.iter_rows(values_only=True, **args))
        if self._read_only:
            wrap = self._wrap_cell
            return (
                tuple(wrap(cell) for cell in row)
                for row in self._native.iter_rows(values_only=False, **args)
            )

        row_iter = self._native.iter_rows(values_only=False, **args)
        if not self._may_have_merges:
            cell_cls = Cell
            return (tuple(cell_cls(self, cell) for cell in row) for row in row_iter)
        wrap = self._wrap_cell
        return (tuple(wrap(cell) for cell in row) for row in row_iter)

    def iter_cols(self, min_col=None, max_col=None, min_row=None, max_row=None, values_only=False):
        if self._write_only:
            raise AttributeError("'WriteOnlyWorksheet' object has no attribute 'iter_cols'")
        if self._read_only:
            raise NotImplementedError("Column iteration is unavailable in read-only mode")
        args = {
            "min_col": min_col,
            "max_col": max_col,
            "min_row": min_row,
            "max_row": max_row,
        }
        if values_only:
            return iter(self._native.iter_cols(values_only=True, **args))

        col_iter = self._native.iter_cols(values_only=False, **args)
        if not self._may_have_merges:
            cell_cls = Cell
            return (tuple(cell_cls(self, cell) for cell in col) for col in col_iter)
        wrap = self._wrap_cell
        return (tuple(wrap(cell) for cell in col) for col in col_iter)

    @property
    def rows(self):
        return self.iter_rows()

    @property
    def columns(self):
        return self.iter_cols()

    @property
    def values(self):
        return self.iter_rows(values_only=True)

    def calculate_dimension(self, force=False):
        return self._native.dimensions

    def add_data_validation(self, validation):
        self._check_writable()
        self.data_validations.add(validation)

    def add_table(self, table):
        self._check_writable()
        if any(table.displayName in sheet.tables for sheet in self.parent.worksheets):
            raise ValueError("Table name already exists in this workbook")
        self.tables.add(table)

    def add_chart(self, chart, anchor=None):
        self._check_writable()
        self._metadata.add_chart(chart, anchor)

    @staticmethod
    def _range(range_string, start_row, start_column, end_row, end_column):
        if range_string is None:
            range_string = (
                coordinate(start_column, start_row) + ":" + coordinate(end_column, end_row)
            )
        bounds = range_bounds(range_string)
        return coordinate(bounds[0], bounds[1]) + ":" + coordinate(bounds[2], bounds[3]), bounds

    def _clear_loaded_merged_values(self):
        # Work row-by-row over the native used bounds, not a Python cell grid.
        # Valid merged files normally have nothing to clear; malformed producers
        # can leave hidden values which openpyxl discards on editable load.
        for merged in self._metadata.merged_cells:
            c1, r1, c2, r2 = range_bounds(str(merged))
            low_col, high_col = max(c1, self.min_column), min(c2, self.max_column)
            if low_col > high_col:
                continue
            for row in range(max(r1, self.min_row), min(r2, self.max_row) + 1):
                for values in self._native.iter_rows(
                    min_row=row,
                    max_row=row,
                    min_col=low_col,
                    max_col=high_col,
                    values_only=True,
                ):
                    for col, value in enumerate(values, low_col):
                        if value is not None and (col, row) != (c1, r1):
                            self._native.cell(row=row, column=col).value = None

    def merge_cells(
        self,
        range_string=None,
        start_row=None,
        start_column=None,
        end_row=None,
        end_column=None,
    ):
        self._check_writable()
        ref, (c1, r1, c2, r2) = self._range(
            range_string, start_row, start_column, end_row, end_column
        )
        metadata = self._metadata
        if any(str(merged) == ref for merged in metadata.merged_cells):
            return
        for merged in metadata.merged_cells:
            a, b, c, d = range_bounds(str(merged))
            if max(a, c1) <= min(c, c2) and max(b, r1) <= min(d, r2):
                raise ValueError("Overlapping merged ranges are not supported")
        for row in range(r1, r2 + 1):
            for col in range(c1, c2 + 1):
                if (col, row) == (c1, r1):
                    continue
                native = self._native.cell(row=row, column=col)
                native.value = None
                native.number_format = "General"
                native.comment = None
                native.hyperlink = None
                ref_cell = coordinate(col, row)
                if self.parent._native_package_api:
                    metadata.cells[ref_cell] = CellMetadata(style_dirty=True)
                else:
                    metadata.cells.pop(ref_cell, None)
        metadata.merged_cells.add(ref)

    def unmerge_cells(
        self,
        range_string=None,
        start_row=None,
        start_column=None,
        end_row=None,
        end_column=None,
    ):
        self._check_writable()
        ref, (c1, r1, c2, r2) = self._range(
            range_string, start_row, start_column, end_row, end_column
        )
        metadata = self._metadata
        metadata.merged_cells.remove(ref)
        if self.parent._native_style_reader is not None:
            # Full feature metadata omits source cell styles. Inspect native
            # views without creating cells, and retain only explicit clears.
            for row in range(max(r1, self.min_row), min(r2, self.max_row) + 1):
                for col in range(max(c1, self.min_column), min(c2, self.max_column) + 1):
                    if (col, row) == (c1, r1):
                        continue
                    key = coordinate(col, row)
                    native = self._native[key]
                    if native._source_style_id is not None or native.number_format != "General":
                        native.number_format = "General"
                        metadata.cells[key] = CellMetadata(style_dirty=True)
        for key in list(metadata.cells):
            col, row = coordinate_parts(key)
            if c1 <= col <= c2 and r1 <= row <= r2 and (col, row) != (c1, r1):
                if self.parent._native_package_api:
                    metadata.cells[key] = CellMetadata(style_dirty=True)
                else:
                    del metadata.cells[key]

    def _check_structural_metadata(self):
        self._check_writable()
        if self.parent.write_only:
            raise TypeError("Structural edits are unavailable in write-only mode")
        if self.parent._try_native_structure():
            return None
        self.parent._prepare_structure()
        book = self.parent._book
        if book is None:
            return None
        sheet = book.sheets.get(self.title)
        if book.defined_names or any(s.charts for s in book.sheets.values()):
            raise NotImplementedError(
                "Structural edits with defined names or chart references are unsafe"
            )
        if sheet is not None and (
            sheet.merged_cells.ranges
            or sheet.freeze_panes
            or sheet.auto_filter.ref
            or sheet.data_validations
            or sheet.conditional_formatting
            or sheet.tables
        ):
            raise NotImplementedError(
                "Structural edits with merges, panes, filters, validations, conditional formatting "
                "or tables are not supported; remove those features first"
            )
        return sheet

    def _structural(self, method, axis, idx, amount):
        if not isinstance(idx, int) or idx < 1 or not isinstance(amount, int) or amount < 0:
            raise ValueError("Index must be positive and amount must be nonnegative")
        sheet = self._check_structural_metadata()
        shifted = (
            structural_metadata(sheet, axis, idx, amount, method.startswith("delete"))
            if sheet
            else None
        )
        getattr(self._native, method)(idx, amount)
        self.parent._structure_changed = self.parent._has_original
        if shifted is not None:
            self.parent._book.sheets[self.title] = shifted

    def insert_rows(self, idx, amount=1):
        self._structural("insert_rows", "row", idx, amount)

    def delete_rows(self, idx, amount=1):
        self._structural("delete_rows", "row", idx, amount)

    def insert_cols(self, idx, amount=1):
        self._structural("insert_cols", "col", idx, amount)

    def delete_cols(self, idx, amount=1):
        self._structural("delete_cols", "col", idx, amount)

    def move_range(self, cell_range, rows=0, cols=0, translate=False):
        if translate:
            raise NotImplementedError("Formula translation is not supported")
        sheet = self._check_structural_metadata()
        shifted = move_metadata(sheet, cell_range, rows, cols) if sheet else None
        self._native.move_range(cell_range, rows=rows, cols=cols, translate=False)
        self.parent._structure_changed = self.parent._has_original
        if shifted is not None:
            self.parent._book.sheets[self.title] = shifted

    def __repr__(self):
        return f"<Worksheet {self.title!r}>"


__all__ = ["NativeWorksheet", "Worksheet"]
