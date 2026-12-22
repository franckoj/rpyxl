"""Tests for zero-copy Apache Arrow C Data Interface (__arrow_c_stream__) ingestion."""

from datetime import date
from io import BytesIO

import openpyxl
import pytest
import rpyxl

pa = pytest.importorskip("pyarrow")


def test_append_arrow_mixed_types_roundtrip():
    table = pa.table(
        {
            "name": pa.array(["Alice", "Bob", None, "Dana"], type=pa.utf8()),
            "age": pa.array([30, None, 25, 41], type=pa.int64()),
            "score": pa.array([98.5, 72.25, 88.0, None], type=pa.float64()),
            "active": pa.array([True, False, True, None], type=pa.bool_()),
            "joined": pa.array(
                [date(2024, 1, 15), date(2023, 6, 30), None, date(2025, 12, 1)],
                type=pa.date32(),
            ),
            "formula": pa.array(["=B2+1", "=B3+1", "=B4+1", "=B5+1"], type=pa.large_utf8()),
        }
    )

    wb = rpyxl.Workbook()
    ws = wb.active
    ws.append(["name", "age", "score", "active", "joined", "formula"])
    ws.append_arrow(table)

    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    loaded = openpyxl.load_workbook(buf, data_only=False)
    lws = loaded.active
    rows = list(lws.iter_rows(values_only=True))
    loaded.close()

    assert rows[0] == ("name", "age", "score", "active", "joined", "formula")
    assert rows[1][0:4] == ("Alice", 30, 98.5, True)
    assert rows[1][4].date() == date(2024, 1, 15)
    assert rows[1][5] == "=B2+1"
    assert rows[2][0:4] == ("Bob", None, 72.25, False)
    assert rows[3][0:4] == (None, 25, 88.0, True)
    assert rows[4][0:4] == ("Dana", 41, None, None)


def test_append_rows_auto_dispatches_arrow_stream():
    table = pa.table({"a": [1, 2, 3], "b": ["x", "y", "z"]})
    wb = rpyxl.Workbook()
    ws = wb.active
    ws.append_rows(table)
    assert list(ws.iter_rows(values_only=True)) == [(1, "x"), (2, "y"), (3, "z")]
    wb.close()
