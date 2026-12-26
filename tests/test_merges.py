"""Tests for merged cells."""

from __future__ import annotations

from typing import TYPE_CHECKING

import pytest

from numbers_parser import RGB, Border, Document

if TYPE_CHECKING:
    from pathlib import Path

    from numbers_parser import Table

XXX_TABLE_1_REF = [
    ["XXX_COL_1", "XXX_COL_2", "XXX_COL_3", "XXX_COL_4", "XXX_COL_5"],
    ["XXX_1_1__1_2", None, "XXX_1_3", "XXX_1_4", "XXX_1_5"],
    ["XXX_2_1", "XXX_2_2", "XXX_2_3", "XXX_2_4", "XXX_2_5"],
    ["XXX_3_1", "XXX_3_2", "XXX_3_3__3_5", None, None],
    ["XXX_4_1", "XXX_4_2__4_5", None, None, None],
    ["XXX_5_1", "XXX_5_2__XXX_7_2", "XXX_5_3", "XXX_5_4", "XXX_5_5"],
    ["XXX_6_1", None, "XXX_6_3", "XXX_6_4__XXX_7_5", None],
    ["XXX_7_1", None, "XXX_7_3", None, None],
]


XXX_TABLE_1_CLASSES = [
    ["TextCell", "TextCell", "TextCell", "TextCell", "TextCell"],
    ["TextCell", "MergedCell", "TextCell", "TextCell", "TextCell"],
    ["TextCell", "TextCell", "TextCell", "TextCell", "TextCell"],
    ["TextCell", "TextCell", "TextCell", "MergedCell", "MergedCell"],
    ["TextCell", "TextCell", "MergedCell", "MergedCell", "MergedCell"],
    ["TextCell", "TextCell", "TextCell", "TextCell", "TextCell"],
    ["TextCell", "MergedCell", "TextCell", "TextCell", "MergedCell"],
    ["TextCell", "MergedCell", "TextCell", "MergedCell", "MergedCell"],
]


def test_table_contents() -> None:
    """Test cell values in a table with merged cells."""
    doc = Document("tests/data/test-9.numbers")
    sheets = doc.sheets
    tables = sheets[0].tables
    data = tables[0].rows(values_only=True)
    assert data == XXX_TABLE_1_REF


def test_cell_classes() -> None:
    """Test cell class types in a table with merged cells."""
    doc = Document("tests/data/test-9.numbers")
    sheets = doc.sheets
    tables = sheets[0].tables
    data = [[type(c).__name__ for c in row] for row in tables[0].iter_rows()]
    assert data == XXX_TABLE_1_CLASSES


def test_merge_references() -> None:
    """Test merge range properties on cells."""
    doc = Document("tests/data/test-9.numbers")
    sheets = doc.sheets
    table = sheets[0].tables[0]
    assert table.cell("B2").merge_range == "A2:B2"
    assert table.cell("B2").rect == (1, 0, 1, 1)
    assert table.cell("B2").size is None
    assert table.cell("C5").merge_range == "B5:E5"
    assert table.cell("C5").rect == (4, 1, 4, 4)
    assert table.cell("C5").size is None
    assert table.cell("C5").row_start == 4
    assert table.cell("C5").row_end == 4
    assert table.cell("C5").col_start == 1
    assert table.cell("C5").col_end == 4
    assert table.cell("A2").is_merged
    assert table.cell("A2").rect is None
    assert not table.cell("C1").is_merged
    assert table.cell("C1").size == (1, 1)
    assert table.cell("C1").merge_range is None
    assert table.cell("D7").size == (2, 2)

    table = sheets[1].tables[0]
    assert table.cell("A1").is_merged
    assert table.cell("A1").size == (1, 2)
    assert table.cell("B4").is_merged
    assert table.cell("B4").size == (2, 2)


def test_all_merged_ranges() -> None:
    """Test retrieving all merged ranges on tables."""
    doc = Document("tests/data/test-9.numbers")
    sheets = doc.sheets
    table = sheets[0].tables[0]
    assert table.merge_ranges == ["A2:B2", "B5:E5", "B6:B8", "C4:E4", "D7:E8"]
    table = sheets[1].tables[0]
    assert table.merge_ranges == ["A1:B1", "B4:C5"]


def test_create_rectangular_merge() -> None:
    """Test creating a rectangular cell merge."""
    doc = Document(num_rows=4, num_cols=4)
    table = doc.sheets[0].tables[0]

    table.merge_cells("B2:C3")

    assert table.merge_ranges == ["B2:C3"]
    assert table.cell("B2").is_merged
    assert table.cell("C2").merge_range == "B2:C3"


def test_invalid_merge_ranges_exceptions() -> None:
    """Test exceptions raised by invalid merge range specifications."""
    doc = Document(num_rows=4, num_cols=4)
    table = doc.sheets[0].tables[0]

    with pytest.raises(TypeError, match="cell ranges must be strings"):
        table.merge_cells(0.1234)  # type: ignore[arg-type]

    with pytest.raises(ValueError, match="invalid cell range A1:A2:A3"):
        table.merge_cells("A1:A2:A3")

    with pytest.raises(IndexError, match="row 4 out of range"):
        table.merge_cells("A1:A5")

    with pytest.raises(IndexError, match="column 4 out of range"):
        table.merge_cells("A1:E1")

    assert table.merge_ranges == []

    with pytest.raises(ValueError, match="end must not precede start"):
        table.merge_cells("C3:B2")

    assert table.merge_ranges == []

    table.merge_cells("A1:B2")
    with pytest.raises(ValueError, match="cell range B3:C3 overlaps another range"):
        table.merge_cells(["B3:B4", "B3:C3"])

    with pytest.raises(ValueError, match="overlaps an existing merged range"):
        table.merge_cells("B2:C3")

    assert table.merge_ranges == ["A1:B2"]


def numbered_table(num_rows: int = 6, num_cols: int = 5) -> tuple[Document, Table]:
    """Return a table without headers whose cells contain their own coordinates."""
    doc = Document(
        num_rows=num_rows,
        num_cols=num_cols,
        num_header_rows=0,
        num_header_cols=0,
    )
    table = doc.sheets[0].tables[0]
    for row in range(num_rows):
        for col in range(num_cols):
            table.write(row, col, f"{row},{col}")
    return doc, table


def check_reload(doc: Document, filename: Path) -> Table:
    """Check that merges and values survive a save, and return the saved table."""
    table = doc.sheets[0].tables[0]
    doc.save(filename)
    new_table = Document(filename).sheets[0].tables[0]
    assert new_table.merge_ranges == table.merge_ranges
    assert new_table.rows(values_only=True) == table.rows(values_only=True)
    for row, cells in enumerate(table.rows()):
        for col, cell in enumerate(cells):
            new_cell = new_table.cell(row, col)
            assert type(new_cell) is type(cell)
            assert (new_cell.is_merged, new_cell.size) == (cell.is_merged, cell.size)
            assert (new_cell.rect, new_cell.merge_range) == (cell.rect, cell.merge_range)
    return new_table


@pytest.mark.parametrize(
    ("start", "count", "expected"),
    [
        (0, 1, ["B4:C5"]),
        (2, 2, ["B5:C6"]),
        (3, 1, ["B3:C5"]),
        (4, 1, ["B3:C4"]),
        (None, 1, ["B3:C4"]),
        (0, -1, ["B2:C3"]),
        (1, -2, ["B2:C2"]),
        (3, -1, ["B3:C3"]),
        (3, -3, ["B3:C3"]),
        (4, -1, ["B3:C4"]),
        (None, -2, ["B3:C4"]),
        (None, -3, ["B3:C3"]),
        (2, -2, []),
    ],
)
def test_merges_follow_rows(
    configurable_save_file: Path,
    start: int | None,
    count: int,
    expected: list[str],
) -> None:
    """Test that merged ranges move when rows are inserted and deleted."""
    doc, table = numbered_table()
    table.merge_cells("B3:C4")
    values = table.rows(values_only=True)

    if count > 0:
        table.add_row(count, start_row=start)
        index = len(values) if start is None else start
        values[index:index] = [[None] * table.num_cols for _ in range(count)]
    else:
        table.delete_row(-count, start_row=start)
        index = len(values) + count if start is None else start
        del values[index : index - count]

    assert table.merge_ranges == expected
    assert table.rows(values_only=True) == values
    check_reload(doc, configurable_save_file)


@pytest.mark.parametrize(
    ("start", "count", "expected"),
    [
        (0, 1, ["C3:D4"]),
        (2, 1, ["B3:D4"]),
        (0, -1, ["A3:B4"]),
        (1, -1, ["B3:B4"]),
        (None, -2, ["B3:C4"]),
        (1, -2, []),
    ],
)
def test_merges_follow_columns(
    configurable_save_file: Path,
    start: int | None,
    count: int,
    expected: list[str],
) -> None:
    """Test that merged ranges move when columns are inserted and deleted."""
    doc, table = numbered_table()
    table.merge_cells("B3:C4")

    if count > 0:
        table.add_column(count, start_col=start)
    else:
        table.delete_column(-count, start_col=start)

    assert table.merge_ranges == expected
    check_reload(doc, configurable_save_file)


def test_merges_insert_with_default() -> None:
    """Test that a default value is not written to cells hidden by a merge."""
    _, table = numbered_table()
    table.merge_cells("B3:C4")
    table.add_row(start_row=3, default="new")
    assert table.merge_ranges == ["B3:C5"]
    assert table.rows(values_only=True)[3] == ["new", None, None, "new", "new"]


def test_merges_keep_borders() -> None:
    """Test that borders of merged cells are kept when rows are inserted."""
    _, table = numbered_table()
    table.merge_cells("B3:C4")
    border = Border(2.0, RGB(0, 0, 0), "solid")
    table.set_cell_border("B3", "left", border)
    table.add_row(start_row=0)
    assert table.cell("B4").border.left == border


def test_merges_keep_borders_of_new_anchor() -> None:
    """Test that borders are kept when the first row of a merge is deleted."""
    _, table = numbered_table()
    table.merge_cells("B3:C5")
    border = Border(2.0, RGB(0, 0, 0), "solid")
    table.set_cell_border("B3", "left", border, 3)
    table.delete_row(start_row=2)
    assert table.merge_ranges == ["B3:C4"]
    assert table.cell("B3").border.left == border
    table.delete_row(start_row=2)
    table.delete_column(start_col=2)
    assert table.merge_ranges == []
    assert table.cell("B3").border.left == border


@pytest.mark.parametrize(
    ("filename", "merges"),
    [
        # Merges stored as formulas and as dependency archives respectively
        ("issue-59.numbers", ["J2:K2"]),
        ("test-4.numbers", ["A2:B2"]),
    ],
)
def test_change_merges_in_existing_document(
    configurable_save_file: Path,
    filename: str,
    merges: list[str],
) -> None:
    """Test changing merges in documents with merges created by Numbers."""
    doc = Document(f"tests/data/{filename}")
    table = doc.sheets[0].tables[0]
    assert table.merge_ranges == merges
    table.merge_cells("A4:B5")
    check_reload(doc, configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    assert table.merge_ranges == sorted([*merges, "A4:B5"])
    table.add_row(start_row=1)
    assert "A5:B6" in table.merge_ranges
    check_reload(doc, configurable_save_file)

    table.delete_row(table.num_rows - 1, start_row=1)
    assert table.merge_ranges == []
    check_reload(doc, configurable_save_file)
