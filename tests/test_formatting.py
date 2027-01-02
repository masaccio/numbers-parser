"""Tests for cell formatting."""

from collections.abc import Generator
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import pytest
import pytest_check as check

from numbers_parser import (
    Cell,
    ControlFormattingType,
    Document,
    DurationStyle,
    DurationUnits,
    EmptyCell,
    FractionAccuracy,
    NegativeNumberStyle,
    PaddingType,
)
from numbers_parser.constants import CHECKBOX_FALSE_VALUE, CHECKBOX_TRUE_VALUE, STAR_RATING_VALUE

DATE_FORMAT_REF = [
    ["", "1 pm", "1:25 pm", "1:25:42 pm", "13:25", "13:25:42"],
    [
        "Saturday, 1 April 2023",
        "Saturday, 1 April 2023 1 pm",
        "Saturday, 1 April 2023 1:25 pm",
        "Saturday, 1 April 2023 1:25:42 pm",
        "Saturday, 1 April 2023 13:25",
        "Saturday, 1 April 2023 13:25:42",
    ],
    [
        "Sat, 1 Apr 2023",
        "Sat, 1 Apr 2023 1 pm",
        "Sat, 1 Apr 2023 1:25 pm",
        "Sat, 1 Apr 2023 1:25:42 pm",
        "Sat, 1 Apr 2023 13:25",
        "Sat, 1 Apr 2023 13:25:42",
    ],
    [
        "1 April 2023",
        "1 April 2023 1 pm",
        "1 April 2023 1:25 pm",
        "1 April 2023 1:25:42 pm",
        "1 April 2023 13:25",
        "1 April 2023 13:25:42",
    ],
    [
        "1 Apr 2023",
        "1 Apr 2023 1 pm",
        "1 Apr 2023 1:25 pm",
        "1 Apr 2023 1:25:42 pm",
        "1 Apr 2023 13:25",
        "1 Apr 2023 13:25:42",
    ],
    [
        "1 April",
        "1 April 1 pm",
        "1 April 1:25 pm",
        "1 April 1:25:42 pm",
        "1 April 13:25",
        "1 April 13:25:42",
    ],
    ["Apr 1", "Apr 1 1 pm", "Apr 1 1:25 pm", "Apr 1 1:25:42 pm", "Apr 1 13:25", "Apr 1 13:25:42"],
    [
        "April 2023",
        "April 2023 1 pm",
        "April 2023 1:25 pm",
        "April 2023 1:25:42 pm",
        "April 2023 13:25",
        "April 2023 13:25:42",
    ],
    ["April", "April 1 pm", "April 1:25 pm", "April 1:25:42 pm", "April 13:25", "April 13:25:42"],
    ["2023", "2023 1 pm", "2023 1:25 pm", "2023 1:25:42 pm", "2023 13:25", "2023 13:25:42"],
    [
        "1/4/2023",
        "1/4/2023 1 pm",
        "1/4/2023 1:25 pm",
        "1/4/2023 1:25:42 pm",
        "1/4/2023 13:25",
        "1/4/2023 13:25:42",
    ],
    [
        "01/04/2023",
        "01/04/2023 1 pm",
        "01/04/2023 1:25 pm",
        "01/04/2023 1:25:42 pm",
        "01/04/2023 13:25",
        "01/04/2023 13:25:42",
    ],
    [
        "1/4/23",
        "1/4/23 1 pm",
        "1/4/23 1:25 pm",
        "1/4/23 1:25:42 pm",
        "1/4/23 13:25",
        "1/4/23 13:25:42",
    ],
    [
        "01/04/23",
        "01/04/23 1 pm",
        "01/04/23 1:25 pm",
        "01/04/23 1:25:42 pm",
        "01/04/23 13:25",
        "01/04/23 13:25:42",
    ],
    ["1/4", "1/4 1 pm", "1/4 1:25 pm", "1/4 1:25:42 pm", "1/4 13:25", "1/4 13:25:42"],
    [
        "2023-04-01",
        "2023-04-01 1 pm",
        "2023-04-01 1:25 pm",
        "2023-04-01 1:25:42 pm",
        "2023-04-01 13:25",
        "2023-04-01 13:25:42",
    ],
]

NUMBER_FORMAT_REF = [
    [
        "12345.012346",
        "12345.012346",
        "12345.012346",
        "12345.012346",
        "12,345.012346",
        "12,345.012346",
        "12,345.012346",
        "12,345.012346",
    ],
    ["12345", "12345", "12345", "12345", "12,345", "12,345", "12,345", "12,345"],
    ["12345.0", "12345.0", "12345.0", "12345.0", "12,345.0", "12,345.0", "12,345.0", "12,345.0"],
    [
        "12345.012",
        "12345.012",
        "12345.012",
        "12345.012",
        "12,345.012",
        "12,345.012",
        "12,345.012",
        "12,345.012",
    ],
    [
        "12345.01234600",
        "12345.01234600",
        "12345.01234600",
        "12345.01234600",
        "12,345.01234600",
        "12,345.01234600",
        "12,345.01234600",
        "12,345.01234600",
    ],
    [
        "-12345.012346",
        "12345.012346",
        "(12345.012346)",
        "(12345.012346)",
        "-12,345.012346",
        "12,345.012346",
        "(12,345.012346)",
        "(12,345.012346)",
    ],
    ["-12345", "12345", "(12345)", "(12345)", "-12,345", "12,345", "(12,345)", "(12,345)"],
    [
        "-12345.0",
        "12345.0",
        "(12345.0)",
        "(12345.0)",
        "-12,345.0",
        "12,345.0",
        "(12,345.0)",
        "(12,345.0)",
    ],
    [
        "-12345.012",
        "12345.012",
        "(12345.012)",
        "(12345.012)",
        "-12,345.012",
        "12,345.012",
        "(12,345.012)",
        "(12,345.012)",
    ],
    [
        "-12345.01234600",
        "12345.01234600",
        "(12345.01234600)",
        "(12345.01234600)",
        "-12,345.01234600",
        "12,345.01234600",
        "(12,345.01234600)",
        "(12,345.01234600)",
    ],
]

CURRENCY_FORMAT_REF = [
    [
        "A$12345.01",
        "€12345.01",
        "£12345.01",
        "₹12345.01",
        "₩12345.01",
        "JP¥12345.01",
        "CN¥12345.01",
        "₪12345.01",
    ],
    [
        "₫12345.01",
        "CA$12345.01",
        "SEK 12345.01",
        "£\t12345.01",
        "£\t(12345.01)",
        "£12345.01",
        "£\t12345.01",
        "£\t(12,345.01)",
    ],
]

DATE_FORMATS = [
    "",
    "EEEE, d MMMM yyyy",
    "EEE, d MMM yyyy",
    "d MMMM yyyy",
    "d MMM yyyy",
    "d MMMM",
    "MMM d",
    "MMMM yyyy",
    "MMMM",
    "yyyy",
    "d/M/yyyy",
    "dd/MM/y",
    "d/M/yy",
    "dd/MM/yy",
    "d/M",
    "yyyy-MM-dd",
]

TIME_FORMATS = ["", "h a", "h:mm a", "h:mm:ss a", "HH:mm", "HH:mm:ss"]

OTHER_FORMAT_REF = [
    ["12.34%", "-12.34%", "12.34%", "12.34%", "12.34%", "(12.34%)", "12.34%", "(12.34%)", ""],
    [
        "1,234.56%",
        "-1,234.56%",
        "1,234.56%",
        "1,234.56%",
        "1,234.56%",
        "(1,234.56%)",
        "1,234.56%",
        "(1,234.56%)",
        "",
    ],
    ["12%", "-12%", "12%", "12%", "12%", "(12%)", "12%", "(12%)"],
    ["1,235%", "-1,235%", "1,235%", "1,235%", "1,235%", "(1,235%)", "1,235%", "(1,235%)"],
    ["12.3%", "-12.3%", "12.3%", "12.3%", "12.3%", "(12.3%)", "12.3%", "(12.3%)"],
    [
        "1,234.6%",
        "-1,234.6%",
        "1,234.6%",
        "1,234.6%",
        "1,234.6%",
        "(1,234.6%)",
        "1,234.6%",
        "(1,234.6%)",
    ],
    [
        "12.3400%",
        "-12.3400%",
        "12.3400%",
        "12.3400%",
        "12.3400%",
        "(12.3400%)",
        "12.3400%",
        "(12.3400%)",
    ],
    [
        "1,234.5600%",
        "-1,234.5600%",
        "1,234.5600%",
        "1,234.5600%",
        "1,234.5600%",
        "(1,234.5600%)",
        "1,234.5600%",
        "(1,234.5600%)",
    ],
    ["0", "00000000", "1234", "00001234"],
    [
        "0",
        "00000000",
        "10011010010",
        "10011010010",
        "11111111111111111111101100101110",
        "11111111111111111111101100101110",
        "10000011111111111111111111111110000001",
        "10000011111111111111111111111110000001",
        "10000000000000000000000000000000000000000001",
        "10000000000000000000000000000000000000000001",
    ],
    [
        "0",
        "00000000",
        "2322",
        "00002322",
        "37777775456",
        "37777775456",
        "2037777777601",
        "2037777777601",
        "200000000000001",
        "200000000000001",
    ],
    [
        "0",
        "00000000",
        "4D2",
        "000004D2",
        "FFFFFB2E",
        "FFFFFB2E",
        "20FFFFFF81",
        "20FFFFFF81",
        "80000000001",
        "80000000001",
    ],
    ["0", "00000000", "YA", "000000YA"],
    ["-64", "-84", "64"],
    ["445/553", "70/87", "4/5", "1", "3/4", "6/8", "13/16", "8/10", "80/100", "2"],
    [
        "1E+02",
        "1.0000E+02",
        "1E+03",
        "1.0000E+03",
        "1E+04",
        "1.0000E+04",
        "1E+05",
        "1.0000E+05",
        "1E+06",
        "1.0000E+06",
    ],
]


@pytest.mark.parametrize(
    ("seconds", "expected"),
    [
        (59.9994, "0m 59s 999ms"),
        (59.9996, "1m 0s 0ms"),
        (1.9999, "0m 2s 0ms"),
        (3599.9999, "60m 0s 0ms"),
        (61.5, "1m 1s 500ms"),
    ],
)
def test_duration_rounding(
    configurable_save_file: Path,
    seconds: float,
    expected: str,
) -> None:
    """Test that rounded milliseconds carry into larger units."""
    doc = Document()
    table = doc.sheets[0].tables[0]
    table.write(1, 1, timedelta(seconds=seconds))
    table.set_cell_formatting(
        1,
        1,
        "duration",
        duration_style=DurationStyle.SHORT,
        duration_unit_largest=DurationUnits.MINUTE,
        duration_unit_smallest=DurationUnits.MILLISECOND,
    )
    doc.save(configurable_save_file)
    table = Document(configurable_save_file).sheets[0].tables[0]
    assert table.cell(1, 1).formatted_value == expected


def test_duration_formatting() -> None:
    """Test duration cell formatting."""
    doc = Document("tests/data/duration_112.numbers")
    for sheet in doc.sheets:
        table = sheet.tables[0]
        for cells in table.iter_rows(min_row=1):
            if not isinstance(cells[13], EmptyCell):
                duration = cells[6].formatted_value
                ref = cells[13].formatted_value
                check.equal(duration, ref)


def test_date_formatting() -> None:
    """Test date cell formatting."""
    doc = Document("tests/data/date_formats.numbers")
    for sheet in doc.sheets:
        table = sheet.tables[0]
        for cells in table.iter_rows(min_row=1):
            if isinstance(cells[6], EmptyCell):
                assert isinstance(cells[7], EmptyCell)
            else:
                date = cells[6].formatted_value
                ref = cells[7].value
                check.equal(date, ref)


def test_custom_formatting(pytestconfig: pytest.Config) -> None:
    """Test custom cell formatting."""
    if pytestconfig.getoption("max_check_fails") is not None:
        max_check_fails = pytestconfig.getoption("max_check_fails")
    else:
        max_check_fails = -1
    doc = Document("tests/data/test-custom-formats.numbers")
    fails = 0
    for sheet in doc.sheets:
        table = sheet.tables[0]
        test_col = 1 if table.cell(0, 1).value == "Test" else 2
        for i, row in enumerate(table.iter_rows(min_row=1), start=2):
            value = row[test_col].formatted_value
            ref = row[test_col + 1].value
            check.equal(f"@{i}:{value}", f"@{i}:{ref}")
            if value != ref:
                fails += 1
            if 0 < fails >= max_check_fails:
                raise AssertionError


def test_custom_formatting_stress(pytestconfig: pytest.Config) -> None:
    """Stress test custom number formatting."""
    if pytestconfig.getoption("max_check_fails") is not None:
        max_check_fails = pytestconfig.getoption("max_check_fails")
    else:
        max_check_fails = -1

    doc = Document("tests/data/custom-format-stress.numbers")
    fails = 0
    table = doc.sheets[0].tables[0]
    for i, row in enumerate(table.iter_rows(min_row=2), start=3):
        if row[9].value:
            continue
        value = row[7].formatted_value
        ref = row[8].value
        check.equal(f"@{i}:'{value}'", f"@{i}:'{ref}'", row[0].value)
        if value != ref:
            fails += 1
        if 0 < fails >= max_check_fails:
            raise AssertionError


def test_standard_formatting_stress() -> None:
    """Stress test standard cell formatting."""

    def chunks(cells: tuple[Cell, ...]) -> Generator[tuple[int, Cell, str | None]]:
        for ii in range(0, len(cells), 2):
            yield (ii, cells[ii], cells[ii + 1].formatted_value)

    doc = Document("tests/data/standard-format-stress.numbers")
    for sheet in doc.sheets:
        table = sheet.tables[0]
        for cells in table.iter_rows(min_row=1):
            test_name = f"{sheet.name}:{cells[0].value}"
            if not test_name:
                continue
            raw_value = cells[1].value
            for idx, cell, formatted_value in chunks(cells[2:]):
                if isinstance(cell, EmptyCell):
                    continue
                subtest_name = table.cell(0, idx + 2).value
                check.equal(cell.value, raw_value, f"{test_name}:{subtest_name}:raw")
                check.equal(
                    formatted_value,
                    cell.formatted_value,
                    (f"{test_name}:{subtest_name}:formatted"),
                )


def test_write_date_format(configurable_save_file: Path) -> None:
    """Test writing and saving date and duration formats."""
    doc = Document(
        num_header_cols=0,
        num_header_rows=0,
        num_cols=len(TIME_FORMATS),
        num_rows=len(DATE_FORMATS),
    )
    table = doc.sheets[0].tables[0]

    ref_date = datetime(2023, 4, 1, 13, 25, 42)
    table.write("A1", ref_date)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting("A1", "datetime", date_time_format="XX")
    assert "Invalid format specifier 'XX' in date/time format" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting("A1")
    assert "no type defined for cell format" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting("A1", "invalid")
    assert "unsupported cell format type 'invalid'" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "datetime", "invalid")
    assert "too many positional arguments to set_cell_formatting" in str(e)

    table.write("A1", 0.1)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting("A1", "datetime", date_time_format="yyyy")
    assert "cannot use datetime formatting for cells of type NumberCell" in str(e)
    table.write("A1", "test")
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting("A1", "number", date_time_format="yyyy")
    assert "cannot use number formatting for cells of type TextCell" in str(e)

    for row in range(len(DATE_FORMATS)):  # pylint: disable=consider-using-enumerate
        for col in range(len(TIME_FORMATS)):  # pylint: disable=consider-using-enumerate
            date_time_format = " ".join([DATE_FORMATS[row], TIME_FORMATS[col]]).strip()
            table.write(row, col, ref_date)
            table.set_cell_formatting(row, col, "datetime", date_time_format=date_time_format)

    table.write(row + 1, 0, timedelta(days=1, hours=2))
    table.set_cell_formatting(
        row + 1,
        0,
        "duration",
        duration_style=DurationStyle.LONG,
        duration_unit_largest=DurationUnits.DAY,
        duration_unit_smallest=DurationUnits.MINUTE,
    )
    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    for row, cells in enumerate(DATE_FORMAT_REF):
        for col, ref_value in enumerate(cells):
            check.equal(table.cell(row, col).value, ref_date)
            check.equal(table.cell(row, col).formatted_value, ref_value)

    check.equal(table.cell(row + 1, 0).value, timedelta(days=1, hours=2))
    check.equal(table.cell(row + 1, 0).formatted_value, "1 day 2 hours 0 minutes")


def test_write_numbers_format(configurable_save_file: Path) -> None:
    """Test writing and saving number and currency formats."""
    doc = Document(num_header_cols=0, num_header_rows=0, num_cols=8, num_rows=10)
    table = doc.sheets[0].tables[0]

    ref_number = 12345.012346
    table.write(0, 0, ref_number)
    with pytest.warns(RuntimeWarning) as record:
        table.set_cell_formatting(
            0,
            0,
            "currency",
            negative_style=NegativeNumberStyle.RED,
            currency_code="GBP",
            use_accounting_style=True,
        )
    assert len(record) == 1
    assert str(record[0].message) == "use_accounting_style overriding negative_style"
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "currency", currency_code="XYZ")
    assert "Unsupported currency code 'XYZ'" in str(e)

    row = 0
    for value in [ref_number, -ref_number]:
        for decimal_places in [None, 0, 1, 3, 8]:
            col = 0
            for show_thousands_separator in [False, True]:
                for negative_style in NegativeNumberStyle:
                    table.write(row, col, value)
                    table.set_cell_formatting(
                        row,
                        col,
                        "number",
                        decimal_places=decimal_places,
                        negative_style=negative_style,
                        show_thousands_separator=show_thousands_separator,
                    )
                    col += 1
            row += 1

    for col, currency_code in enumerate(
        [
            "AUD",
            "EUR",
            "GBP",
            "INR",
            "KRW",
            "JPY",
            "CNY",
            "ILS",
        ],
    ):
        table.write(10, col, ref_number)
        table.set_cell_formatting(
            10,
            col,
            "currency",
            decimal_places=2,
            negative_style=NegativeNumberStyle.MINUS,
            show_thousands_separator=False,
            currency_code=currency_code,
        )

    for col, currency_code in enumerate(["VND", "CAD", "SEK"]):
        table.write(11, col, ref_number)
        table.set_cell_formatting(
            11,
            col,
            "currency",
            decimal_places=2,
            negative_style=NegativeNumberStyle.MINUS,
            show_thousands_separator=False,
            currency_code=currency_code,
        )
    table.write(11, 3, ref_number)
    table.set_cell_formatting(
        11,
        3,
        "currency",
        decimal_places=2,
        show_thousands_separator=False,
        currency_code="GBP",
        use_accounting_style=True,
    )
    table.write(11, 4, -ref_number)
    table.set_cell_formatting(
        11,
        4,
        "currency",
        decimal_places=2,
        show_thousands_separator=False,
        currency_code="GBP",
        use_accounting_style=True,
    )
    table.write(11, 5, ref_number)
    table.set_cell_formatting(
        11,
        5,
        "currency",
        decimal_places=2,
        negative_style=NegativeNumberStyle.RED,
        show_thousands_separator=False,
        currency_code="GBP",
    )
    table.write(11, 6, ref_number)
    table.set_cell_formatting(
        11,
        6,
        "currency",
        decimal_places=2,
        show_thousands_separator=False,
        currency_code="GBP",
        use_accounting_style=True,
    )
    table.write(11, 7, -ref_number)
    table.set_cell_formatting(
        11,
        7,
        "currency",
        decimal_places=2,
        show_thousands_separator=True,
        currency_code="GBP",
        use_accounting_style=True,
    )

    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    for row, cells in enumerate(NUMBER_FORMAT_REF):
        for col, ref_value in enumerate(cells):
            check.equal(abs(table.cell(row, col).value), ref_number)
            check.equal(table.cell(row, col).formatted_value, ref_value)

    for row, cells in enumerate(CURRENCY_FORMAT_REF):
        for col, ref_value in enumerate(cells):
            check.equal(abs(table.cell(row + 10, col).value), ref_number)
            check.equal(table.cell(row + 10, col).formatted_value, ref_value)


def test_write_mixed_number_formats(configurable_save_file: Path) -> None:
    """Test writing percentage, base, fraction, and scientific formats."""
    doc = Document(
        num_header_cols=0,
        num_header_rows=0,
        num_cols=len(TIME_FORMATS),
        num_rows=len(DATE_FORMATS),
    )
    table = doc.sheets[0].tables[0]

    table.write(0, 0, 0.0)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "base", base=1)
    assert "base must be in range 2-36" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "base", base=37)
    assert "base must be in range 2-36" in str(e)

    row = 0
    for decimal_places in [None, 0, 1, 4]:
        for show_thousands_separator in [False, True]:
            values = [12.3456, -12.3456] if show_thousands_separator else [0.1234, -0.1234]
            col = 0
            for negative_style in NegativeNumberStyle:
                for value in values:
                    table.write(row, col, value)
                    table.set_cell_formatting(
                        row,
                        col,
                        "percentage",
                        decimal_places=decimal_places,
                        negative_style=negative_style,
                        show_thousands_separator=show_thousands_separator,
                    )
                    col += 1
            row += 1

    table.write(row, 0, -1234)
    with pytest.raises(TypeError, match="base_use_minus_sign must be True for base 10"):
        table.set_cell_formatting(row, 0, "base", base=10, base_use_minus_sign=False)

    for base in [10, 2, 8, 16, 36]:
        col = 0
        base_values = {
            0: True,
            1234: True,
            -1234: False,  # False formats as two's complement
            -(0x1F0000007F): False,
            (-0x7FFFFFFFFFF): False,
        }
        for value, base_use_minus_sign in base_values.items():
            for base_places in [0, 8]:
                if base not in [2, 8, 16] and not base_use_minus_sign:
                    continue
                table.write(row, col, value)
                table.set_cell_formatting(
                    row,
                    col,
                    "base",
                    base=base,
                    base_places=base_places,
                    base_use_minus_sign=base_use_minus_sign,
                )
                col += 1
        row += 1

    table.write(row, 0, -100)
    table.set_cell_formatting(
        row,
        0,
        "base",
        base=16,
        base_use_minus_sign=True,
    )
    table.write(row, 1, -100)
    table.set_cell_formatting(
        row,
        1,
        "base",
        base=12,
        base_use_minus_sign=True,
    )
    table.write(row, 2, 100)
    table.set_cell_formatting(
        row,
        2,
        "base",
        base=16,
        base_use_minus_sign=False,
    )

    row += 1

    ref_value = 445 / 553
    for col, fraction_accuracy in enumerate(FractionAccuracy):
        with pytest.warns(RuntimeWarning):
            # Ignore warning about rounding the fraction
            table.write(row, col, ref_value)
        table.set_cell_formatting(row, col, "fraction", fraction_accuracy=fraction_accuracy)

    table.write(row, len(FractionAccuracy), 2.0)
    table.set_cell_formatting(
        row,
        len(FractionAccuracy),
        "fraction",
        fraction_accuracy=FractionAccuracy.HALVES,
    )

    row += 1

    col = 0
    for value in [100, 1000, 10000, 100000, 1000000]:
        for decimal_places in [0, 4]:
            table.write(row, col, value)
            table.set_cell_formatting(row, col, "scientific", decimal_places=decimal_places)
            col += 1

    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    for row, cells in enumerate(OTHER_FORMAT_REF):
        for col, expected_str in enumerate(cells):
            formatted_str = table.cell(row, col).formatted_value
            check.equal(f"[{row},{col}]:{formatted_str}", f"[{row},{col}]:{expected_str}")


def test_currency_symbols() -> None:
    """Test currency symbol and accounting style formatting."""
    doc = Document()
    table = doc.sheets[0].tables[0]
    table.write(0, 0, -12.50)
    table.set_cell_formatting(
        0,
        0,
        "currency",
        currency_code="EUR",
        use_accounting_style=True,
        decimal_places=1,
    )
    assert table.cell(0, 0).formatted_value == "€\t(12.5)"


def test_generated_custom_format_names_are_unique() -> None:
    """Test that generated names follow the highest number, not the latest one."""
    doc = Document()
    for name in ["Custom Format", "Custom Format 5", "Custom Format 4"]:
        doc.add_custom_format(name=name, type="text")

    names = [doc.add_custom_format(type="text").name for _ in range(3)]

    assert names == ["Custom Format 6", "Custom Format 7", "Custom Format 8"]
    assert len(doc.custom_formats) == 6


def test_write_custom_numbers(configurable_save_file: Path, pytestconfig: pytest.Config) -> None:
    """Test creating, saving, and validating custom number formats."""
    if pytestconfig.getoption("max_check_fails") is not None:
        max_check_fails = pytestconfig.getoption("max_check_fails")
    else:
        max_check_fails = -1

    doc = Document("tests/data/custom-formats1.numbers")
    custom_formats = doc.custom_formats
    assert list(custom_formats.keys()) == ["Custom Format", "Custom Format 1"]
    custom_format = doc.add_custom_format()
    assert custom_format.name == "Custom Format 2"

    doc = Document("tests/data/custom-formats2.numbers")
    with pytest.raises(KeyError) as key_err:
        custom_format = doc.add_custom_format(name="Custom Format 1")
    assert "'Custom Format 1' already exists" in str(key_err)
    with pytest.raises(TypeError) as e:
        custom_format = doc.add_custom_format(type="error")
    assert "unsupported cell format type 'ERROR'" in str(e)
    custom_format = doc.add_custom_format()
    assert custom_format.name == "Custom Format"

    doc = Document(num_header_cols=0, num_header_rows=0)
    table = doc.sheets[0].tables[0]
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "custom")
    assert "no format provided for custom format" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(0, 0, "custom", format=object())
    assert "format must be a CustomFormatting object or format name" in str(e)
    with pytest.raises(KeyError) as key_err:
        table.set_cell_formatting(0, 0, "custom", format="invalid")
    assert "format 'invalid' does not exist" in str(key_err)

    table.write(2, 0, datetime(2022, 1, 1))
    table.write(2, 1, "test")
    table.write(2, 2, 1.0)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(2, 0, "custom", format=doc.add_custom_format(type="number"))
    assert "cannot use number formatting for cells of type DateCell" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(2, 1, "custom", format=doc.add_custom_format(type="datetime"))
    assert "cannot use datetime formatting for cells of type TextCell" in str(e)
    with pytest.raises(TypeError) as e:
        table.set_cell_formatting(2, 2, "custom", format=doc.add_custom_format(type="text"))
    assert "cannot use text formatting for cells of type NumberCell" in str(e)

    row = 0
    for integer_format in [PaddingType.NONE, PaddingType.ZEROS, PaddingType.SPACES]:
        for decimal_format in [PaddingType.NONE, PaddingType.ZEROS, PaddingType.SPACES]:
            for num_integers in [0, 2]:
                for num_decimals in [0, 2]:
                    if num_integers == 0 and num_decimals == 0:
                        continue
                    for show_thousands_separator in [False, True]:
                        if num_integers == 0 and show_thousands_separator:
                            continue

                        format_name = "Fmt:"
                        format_name += "I=" + str(num_integers) + "_" + str(integer_format) + "_"
                        format_name += "D=" + str(num_decimals) + "_" + str(decimal_format)
                        format_name += "_Sep" if show_thousands_separator else ""
                        custom_format = doc.add_custom_format(
                            type="number",
                            name=format_name,
                            integer_format=integer_format,
                            decimal_format=decimal_format,
                            num_integers=num_integers,
                            num_decimals=num_decimals,
                            show_thousands_separator=show_thousands_separator,
                        )
                        for value in [0.23, 2.34, 23.0, 2345.67]:
                            table.write(row, 0, custom_format.name)
                            table.write(row, 1, str(integer_format))
                            table.write(row, 2, str(decimal_format))
                            table.write(row, 3, num_integers)
                            table.write(row, 4, num_decimals)
                            table.write(row, 5, show_thousands_separator)
                            table.write(row, 6, value)
                            table.set_cell_formatting(row, 6, "custom", format=custom_format)
                            row += 1

    doc.save(configurable_save_file)

    ref_doc = Document("tests/data/custom-format-stress.numbers")
    table = ref_doc.sheets[0].tables[0]
    ref_values: dict[str, Any] = {}
    for _, cells in enumerate(table.iter_rows(min_row=2), start=3):
        key = f"{cells[0].value}:{cells[6].formatted_value}"
        if cells[9].value:
            ref_values[key] = None
        else:
            ref_values[key] = cells[8].value

    doc = Document(configurable_save_file)
    table = ref_doc.sheets[0].tables[0]
    fails = 0
    for i, cells in enumerate(table.iter_rows(min_row=2), start=3):
        key = f"{cells[0].value}:{cells[6].formatted_value}"
        ref = ref_values[key]
        if ref is None:
            continue
        formatted_val = cells[7].formatted_value
        check.equal(f"@{i}:'{formatted_val}'", f"@{i}:'{ref}'", cells[0].value)
        if formatted_val != ref:
            fails += 1
        if 0 < fails >= max_check_fails:
            raise AssertionError


def test_write_text_custom_formatting(configurable_save_file: Path) -> None:
    """Test creating and saving custom text formats."""
    doc = Document(num_header_cols=0, num_header_rows=0)

    with pytest.raises(TypeError) as e:
        _ = doc.add_custom_format(type="text", format="before %s %s after")
    assert "Custom formats only allow one text substitution" in str(e)

    string_format = doc.add_custom_format(type="text", format="before %s after")
    table = doc.sheets[0].tables[0]
    table.write(0, 0, "test")
    table.set_cell_formatting(0, 0, "custom", format=string_format)
    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    assert table.cell(0, 0).formatted_value == "before test after"


def test_write_datetime_custom_formatting(configurable_save_file: Path) -> None:
    """Test creating and saving custom datetime formats."""
    doc = Document(num_header_cols=0, num_header_rows=0)
    string_format = doc.add_custom_format(type="datetime", format="dd MMMM, yyyy")
    table = doc.sheets[0].tables[0]
    table.write(0, 0, datetime(2023, 4, 1, 13, 25, 42))
    table.write(0, 1, datetime(2023, 4, 2, 13, 25, 42))
    table.set_cell_formatting(0, 0, "custom", format=string_format)
    table.set_cell_formatting(0, 1, "custom", format=string_format.name)
    doc.save(configurable_save_file)

    doc = Document(configurable_save_file)
    table = doc.sheets[0].tables[0]
    assert table.cell(0, 0).formatted_value == "01 April, 2023"
    assert table.cell(0, 1).formatted_value == "02 April, 2023"


def run_test_interactive_formats(filename: str | Path) -> None:
    """Verify interactive control formatting in a document."""
    doc = Document(filename)
    table = doc.sheets[0].tables[0]
    assert table.cell(0, 0).value is False
    assert table.cell(0, 0).formatted_value == CHECKBOX_FALSE_VALUE
    assert table.cell(0, 1).value is True
    assert table.cell(0, 1).formatted_value == CHECKBOX_TRUE_VALUE

    assert table.cell(1, 0).value == 0.0
    assert table.cell(1, 0).formatted_value == ""
    assert table.cell(1, 1).value == 3.0
    assert table.cell(1, 1).formatted_value == STAR_RATING_VALUE * 3
    assert table.cell(1, 2).value == 5.0
    assert table.cell(1, 2).formatted_value == STAR_RATING_VALUE * 5


def test_interactive_formats() -> None:
    """Test reading interactive control formats."""
    run_test_interactive_formats("tests/data/test-actions.numbers")


def test_write_interactive_formats(configurable_save_file: Path) -> None:
    """Test writing and saving interactive control formats."""
    doc = Document()
    table = doc.sheets[0].tables[0]

    table.write(0, 0, False)  # noqa: FBT003
    table.write(0, 1, True)  # noqa: FBT003
    table.set_cell_formatting(0, 0, "tickbox")
    table.set_cell_formatting(0, 1, "tickbox")

    table.write(1, 0, 0.0)
    table.write(1, 1, 3.0)
    table.write(1, 2, 5.0)
    for col in range(3):
        table.set_cell_formatting(1, col, "rating")

    table.write(2, 0, 20.0)
    table.set_cell_formatting(2, 0, "slider")
    table.write(2, 1, 36.7)
    table.set_cell_formatting(
        2,
        1,
        "slider",
        maximum=50.0,
        increment=0.1,
        decimal_places=2,
        control_format=ControlFormattingType.FRACTION,
        fraction_accuracy=FractionAccuracy.SIXTEENTHS,
    )
    table.write(2, 2, 3430.0)
    table.set_cell_formatting(
        2,
        2,
        "slider",
        minimum=-10000,
        maximum=10000,
        increment=10,
        decimal_places=0,
        show_thousands_separator=True,
        use_accounting_style=True,
        control_format=ControlFormattingType.CURRENCY,
    )
    table.write(3, 0, "Dog")
    table.write(3, 1, 100.0)
    table.write(3, 2, "")
    table.write(3, 3, "")
    table.set_cell_formatting(3, 0, "popup", popup_values=["Cat", "Dog", "Rabbit"], allow_none=True)
    table.set_cell_formatting(3, 1, "popup", popup_values=[100.0, "Two hundred", 300])
    table.set_cell_formatting(3, 2, "popup", popup_values=["Cat", "Dog", "Rabbit"], allow_none=True)
    with pytest.raises(IndexError) as e:
        table.set_cell_formatting(3, 3, "popup", popup_values=["Cat", "Dog", "Rabbit"])
    assert "none value not allowed for popup" in str(e)

    with pytest.raises(IndexError) as e:
        table.set_cell_formatting(3, 0, "popup", popup_values=["unknown"])
    assert "current cell value 'Dog' does not match any popup values" in str(e)

    with pytest.raises(TypeError) as type_err:
        table.set_cell_formatting(2, 2, "stepper", control_format="unknown")
    assert "unsupported number format 'unknown' for stepper" in str(type_err)

    doc.save(configurable_save_file)

    run_test_interactive_formats(configurable_save_file)


@pytest.mark.parametrize(
    ("first", "second", "expected"),
    [
        (("currency", {"currency_code": "USD"}), ("number", {"decimal_places": 3}), "1.000"),
        (("currency", {}), ("percentage", {}), "100%"),
        (("number", {"decimal_places": 3}), ("currency", {"currency_code": "USD"}), "$1.00"),
        (("rating", {}), ("popup", {"popup_values": [1, 2]}), "1.0"),
        (
            ("slider", {"control_format": ControlFormattingType.CURRENCY}),
            ("number", {"decimal_places": 1}),
            "1.0",
        ),
    ],
)
def test_replace_cell_format(
    configurable_save_file: Path,
    first: tuple[str, dict[str, Any]],
    second: tuple[str, dict[str, Any]],
    expected: str,
) -> None:
    """Test that a new cell format replaces a format of a different type."""
    doc = Document()
    table = doc.sheets[0].tables[0]
    table.write(1, 1, 1.0)
    table.write(2, 1, 1.0)
    table.set_cell_formatting(1, 1, first[0], **first[1])
    table.set_cell_formatting(1, 1, second[0], **second[1])
    table.set_cell_formatting(2, 1, second[0], **second[1])
    assert table.cell(1, 1).formatted_value == expected
    doc.save(configurable_save_file)

    # The cell is stored as if the first format had never been used
    table = Document(configurable_save_file).sheets[0].tables[0]
    cell, ref_cell = table.cell(1, 1), table.cell(2, 1)
    assert cell.formatted_value == expected
    assert cell._type == ref_cell._type
    assert cell._extra_bits == ref_cell._extra_bits
    assert (cell._control_id is None) == (ref_cell._control_id is None)


def test_no_space_date_formats() -> None:
    """Test date formats without spaces."""
    doc = Document("tests/data/date-format-nospace.numbers")
    for row in doc.default_table.rows():
        if row[0].formula is None:
            continue
        assert row[0].formatted_value == row[1].value
