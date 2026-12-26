"""Tests for creating and editing cells."""

from datetime import datetime, timedelta, timezone
from pathlib import Path

import pytest

from numbers_parser import Document, EmptyCell
from numbers_parser.cell import _pack_decimal128, _unpack_decimal128
from numbers_parser.constants import EPOCH, MAX_COL_COUNT, MAX_ROW_COUNT


def test_edit_cell_values(configurable_save_file: Path) -> None:
    """Test editing cell values and saving the document."""
    doc = Document("tests/data/test-save-1.numbers")
    sheets = doc.sheets
    tables = sheets[0].tables
    table = tables[0]

    with pytest.raises(IndexError) as e:
        table.write(0)  # type: ignore[call-overload]
    assert "invalid cell reference" in str(e.value)
    with pytest.raises(ValueError, match="determine cell type from type"):
        table.write(0, 0, object())  # type: ignore[call-overload]

    table.write("B2", "new_b2")
    table.write(1, 2, "new_c2")
    table.write(2, 0, True)  # noqa: FBT003
    table.write(2, 1, 7890)
    table.write(2, 2, 78.90)
    table.write(4, 3, datetime(2021, 6, 15))
    table.write(4, 4, timedelta(minutes=1891))
    table.write(5, 3, datetime(2020, 12, 25, tzinfo=timezone.utc))
    table.write(5, 4, timedelta(seconds=7890))
    table.write(5, 5, "7890")

    assert isinstance(table.cell(3, 4), EmptyCell)
    assert isinstance(table.cell(4, 5), EmptyCell)

    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    sheets = doc.sheets
    tables = sheets[0].tables
    table = tables[0]

    assert table.cell(1, 1).value == "new_b2"
    assert table.cell("C2").value == "new_c2"
    assert table.cell(2, 0).value
    assert table.cell(2, 1).value == 7890
    assert table.cell(2, 2).value == 78.90
    assert table.cell(4, 3).value == datetime(2021, 6, 15)
    assert table.cell(4, 4).value == timedelta(minutes=1891)
    expected_local_date = EPOCH + (
        datetime(2020, 12, 25, tzinfo=timezone.utc) - EPOCH.astimezone(timezone.utc)
    )
    assert table.cell(5, 3).value == expected_local_date
    assert table.cell(5, 4).value == timedelta(seconds=7890)
    assert table.cell(5, 5).value == "7890"


def test_negative_cell_coordinates_are_rejected() -> None:
    """Test that negative row and column coordinates raise IndexError."""
    doc = Document()
    table = doc.default_table

    with pytest.raises(IndexError, match="row -1 out of range"):
        table.write(-1, 0, "negative row")

    with pytest.raises(IndexError, match="column -1 out of range"):
        table.write(0, -1, "negative column")


@pytest.mark.parametrize(("num_rows", "num_cols"), [(1, 1), (1, 8), (12, 1)])
def test_document_supports_single_row_or_column(num_rows: int, num_cols: int) -> None:
    """Test creating documents with a single row or column."""
    doc = Document(num_rows=num_rows, num_cols=num_cols)
    assert doc.default_table.num_rows == num_rows
    assert doc.default_table.num_cols == num_cols


def test_large_table(configurable_save_file: Path) -> None:
    """Test writing and saving a large table."""
    doc = Document()
    sheets = doc.sheets
    tables = sheets[0].tables
    table = tables[0]
    for i in range(300):
        table.write(i, i, "wide")

    with pytest.raises(ValueError, match="rows cannot exceed"):
        table.add_row(MAX_ROW_COUNT - table.num_rows + 1)

    with pytest.raises(IndexError, match="exceeds maximum row"):
        table.write(MAX_ROW_COUNT, 0, "")

    with pytest.raises(ValueError, match="columns cannot exceed"):
        table.add_column(MAX_COL_COUNT - table.num_cols + 1)

    with pytest.raises(IndexError, match="exceeds maximum column"):
        table.write(0, MAX_COL_COUNT, "")

    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    sheets = doc.sheets
    tables = sheets[0].tables
    table = tables[0]

    data = table.rows()
    assert len(data) == 300
    assert len(data[299]) == 300
    assert table.cell(0, 0).value == "wide"
    assert table.cell(299, 299).value == "wide"


@pytest.mark.parametrize(
    "value",
    [
        0.0,
        0.1,
        1000.0,
        -123.456,
        0.000190864972793108,
        1.23456789012345e-20,
        987654321098765.0,
        0.1 + 0.2,
        1.7976931348623157e308,
        2.2250738585072014e-308,
        5e-324,
    ],
)
def test_decimal128_exact(value: float) -> None:
    """Test that numbers are unchanged when they are stored and read."""
    assert _unpack_decimal128(_pack_decimal128(value)) == value
    assert _unpack_decimal128(_pack_decimal128(-value)) == -value


@pytest.mark.parametrize("value", [float("nan"), float("inf"), float("-inf")])
def test_decimal128_non_finite(value: float) -> None:
    """Test that numbers without a decimal value are rejected."""
    with pytest.raises(ValueError, match="cannot store non-finite number"):
        _pack_decimal128(value)
