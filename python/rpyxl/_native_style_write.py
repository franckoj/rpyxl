"""Zero-sidecar native style writer for new editable workbooks.

Stores deduplicated RichStyle records directly inside Rust's Workbook pool and
assigns compact u32 style IDs to cells without allocating Python CellMetadata
objects or coordinate strings. Uses an integer-keyed transition table so
repeated style assignments skip _style_token(), WeakValueDictionary lookups,
tuple slicing, and FrozenStyle equality checks on the hot path.
"""

from ._models import CellMetadata, MetadataSheet, column_letter
from ._native_styles import _component_xml
from ._style_pool import FrozenStyle
from .styles import _STYLE_TYPES

STYLE_FIELDS = ("font", "fill", "border", "alignment", "protection")
STYLE_FIELD_INDEX = {name: i for i, name in enumerate(STYLE_FIELDS)}
EMPTY_COMBO = (None, None, None, None, None)


class NativeStyleWriter:
    __slots__ = (
        "workbook",
        "active",
        "_comp_xml",
        "_combo_to_id",
        "_id_to_combo",
        "_transitions",
        "_fast_obj",
        "_interned_ids",
        "_flushing",
    )

    def __init__(self, workbook):
        self.workbook = workbook
        self.active = True
        self._comp_xml = {}
        self._combo_to_id = {}
        self._id_to_combo = {}
        # (prev_style_id, field_idx, id(frozen)) -> (new_style_id, new_combo)
        self._transitions = {}
        # id(mutable_style) -> (style_revision, frozen) for leaf models without children
        self._fast_obj = {}
        # id(frozen) -> frozen (keeps strong ref only for unique interned styles in workbook)
        self._interned_ids = {}
        self._flushing = False

    def freeze_style(self, value):
        """Return a FrozenStyle for built-in style models, or None if opaque."""
        if value is None:
            return None
        val_type = type(value)
        if val_type is FrozenStyle:
            vid = id(value)
            if vid in self._interned_ids:
                return value
            interned = self.workbook._style_pool._intern(value)
            self._interned_ids[id(interned)] = interned
            return interned
        if val_type in _STYLE_TYPES:
            # Fast path for tracked leaf models (Font, Alignment, Protection) whose setters
            # bump _style_revision and clear _style_cache on mutation.
            rev = value._style_revision
            if rev is not None and not value._style_opaque:
                if not value._style_children:
                    cached = value._style_cache
                    if cached is not None:
                        frozen = cached[1]
                        if id(frozen) in self._interned_ids:
                            return frozen
                else:
                    # One-level child revision fast path (covers PatternFill(fgColor=Color(...))).
                    children = value._style_children
                    cached = value._style_cache
                    if cached is not None and all(
                        c._style_revision is not None
                        and not c._style_opaque
                        and not c._style_children
                        for c in children.values()
                    ):
                        # Validate child revisions against cached token without rebuilding sets.
                        token_children = cached[0][1]
                        if len(token_children) == len(children) and all(
                            children[name]._style_revision == ctok[0]
                            for name, ctok in token_children
                        ):
                            frozen = cached[1]
                            if id(frozen) in self._interned_ids:
                                return frozen
        frozen = self.workbook._style_pool.assign(value)
        if frozen is None:
            return None
        if type(frozen) is FrozenStyle:
            self._interned_ids[id(frozen)] = frozen
            return frozen
        return None  # Opaque model: caller must fall back to metadata sidecar

    def component_xml(self, name, frozen):
        if frozen is None:
            return None
        key = (name, id(frozen))
        xml = self._comp_xml.get(key)
        if xml is None:
            xml = _component_xml(name, frozen)
            self._comp_xml[key] = xml
        return xml

    def intern_combo(self, combo):
        style_id = self._combo_to_id.get(combo)
        if style_id is not None:
            return style_id
        xmls = tuple(self.component_xml(name, val) for name, val in zip(STYLE_FIELDS, combo))
        style_id = self.workbook._native._intern_native_style(*xmls)
        self._combo_to_id[combo] = style_id
        self._id_to_combo[style_id] = combo
        return style_id

    def _load_cell_state(self, cell):
        combo = cell._native_style_combo
        if combo is not None:
            return combo, cell._native_style_id
        style_id = cell.parent._native._get_cell_style_id(cell.row, cell.column)
        if style_id is None:
            cell._native_style_combo = EMPTY_COMBO
            cell._native_style_id = -1
            return EMPTY_COMBO, -1
        combo = self._id_to_combo.get(style_id)
        if combo is None:
            from ._native_style_read import decode_record

            rec = self.workbook._native._native_style_record(style_id)
            combo = decode_record(rec, self.workbook._style_pool)
            self._id_to_combo[style_id] = combo
            self._combo_to_id[combo] = style_id
        cell._native_style_combo = combo
        cell._native_style_id = style_id
        return combo, style_id

    def get_combo(self, cell):
        return self._load_cell_state(cell)[0]

    def set_component_idx(self, cell, idx, value):
        """Ultra-fast indexed component assignment using transition table."""
        if not self.active:
            return False
        if value is not None:
            frozen = self.freeze_style(value)
            if frozen is None:
                self.flush()
                return False
            fid = id(frozen)
        else:
            frozen = None
            fid = 0
        prev_id = cell._native_style_id
        if prev_id == -2:
            combo, prev_id = self._load_cell_state(cell)
        else:
            combo = cell._native_style_combo
        if combo[idx] is frozen:
            return True
        tkey = (prev_id, idx, fid)
        hit = self._transitions.get(tkey)
        if hit is not None:
            new_id, new_combo = hit
        else:
            new_combo = combo[:idx] + (frozen,) + combo[idx + 1 :]
            if new_combo == EMPTY_COMBO:
                new_id = -1
            else:
                new_id = self.intern_combo(new_combo)
            self._transitions[tkey] = (new_id, new_combo)
        cell._native_style_combo = new_combo
        cell._native_style_id = new_id
        if new_id == -1:
            cell.parent._native._clear_cell_rich_style(cell.row, cell.column)
        else:
            cell.parent._native._set_cell_style_id(cell.row, cell.column, new_id)
        return True

    def set_component(self, cell, name, value):
        return self.set_component_idx(cell, STYLE_FIELD_INDEX[name], value)

    def set_components(
        self, cell, font=None, fill=None, border=None, alignment=None, protection=None
    ):
        """Assign multiple style components in one Rust call. Returns False if fallback is needed."""
        if not self.active:
            return False
        raw = (font, fill, border, alignment, protection)
        frozen_list = [None, None, None, None, None]
        for i, val in enumerate(raw):
            if val is not None:
                f = self.freeze_style(val)
                if f is None:
                    self.flush()
                    return False
                frozen_list[i] = f
        combo, _ = self._load_cell_state(cell)
        new_combo = tuple(frozen_list[i] if raw[i] is not None else combo[i] for i in range(5))
        style_id = self.intern_combo(new_combo)
        cell._native_style_combo = new_combo
        cell._native_style_id = style_id
        cell.parent._native._set_cell_style_id(cell.row, cell.column, style_id)
        return True

    def apply_style_rect(
        self,
        ws,
        r1,
        c1,
        r2,
        c2,
        font=None,
        fill=None,
        border=None,
        alignment=None,
        protection=None,
    ):
        """Apply style components to a rectangular range entirely inside Rust."""
        if not self.active:
            return False
        raw = (font, fill, border, alignment, protection)
        xmls = [None, None, None, None, None]
        for i, name in enumerate(STYLE_FIELDS):
            val = raw[i]
            if val is not None:
                f = self.freeze_style(val)
                if f is None:
                    self.flush()
                    return False
                xmls[i] = self.component_xml(name, f)
        ws._native._apply_style_rect(r1, c1, r2, c2, *xmls)
        return True

    def flush(self):
        """Materialize all native-only styled cells into MetadataBook and deactivate."""
        if not self.active or self._flushing:
            return
        self._flushing = True
        self.active = False
        wb = self.workbook
        try:
            native = wb._native
            if not hasattr(native, "_iter_native_styled_cells"):
                return
            from ._models import MetadataBook
            from ._native_style_read import decode_record

            for title in wb.sheetnames:
                entries = native._iter_native_styled_cells(title)
                if not entries:
                    continue
                if wb._book is None:
                    wb._book = MetadataBook()
                sheet = wb._book.sheets.get(title)
                if sheet is None:
                    sheet = wb._book.sheets[title] = MetadataSheet(title=title)
                cells = sheet.cells
                for row, col, style_id in entries:
                    combo = self._id_to_combo.get(style_id)
                    if combo is None:
                        rec = native._native_style_record(style_id)
                        combo = decode_record(rec, wb._style_pool)
                        self._id_to_combo[style_id] = combo
                        self._combo_to_id[combo] = style_id
                    coord = f"{column_letter(col)}{row}"
                    meta = cells.get(coord)
                    if meta is None:
                        meta = cells[coord] = CellMetadata(
                            font=combo[0],
                            fill=combo[1],
                            border=combo[2],
                            alignment=combo[3],
                            protection=combo[4],
                            style_dirty=True,
                            row=row,
                            column=col,
                        )
                    else:
                        if combo[0] is not None:
                            meta.font = combo[0]
                        if combo[1] is not None:
                            meta.fill = combo[1]
                        if combo[2] is not None:
                            meta.border = combo[2]
                        if combo[3] is not None:
                            meta.alignment = combo[3]
                        if combo[4] is not None:
                            meta.protection = combo[4]
                        meta.style_dirty = True
                        meta.row = row
                        meta.column = col
        finally:
            self._flushing = False
