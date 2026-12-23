"""Tests for CSV conversion."""

import runpy
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import patch

import pytest
from pytest_console_scripts import ScriptRunner

from numbers_parser import Document, _get_version
from numbers_parser._csv2numbers import Transformer
from numbers_parser.constants import EPOCH


def local_date(year: int, month: int, day: int) -> datetime:
    """Return a UTC date as the local naive datetime exposed by Numbers."""
    return EPOCH + (
        datetime(year, month, day, tzinfo=timezone.utc) - EPOCH.astimezone(timezone.utc)
    )


@pytest.mark.script_launch_mode("inprocess")
def test_help(script_runner: ScriptRunner) -> None:
    """Test conversion with no transforms."""
    ret = script_runner.run(["csv2numbers"], print_result=False)
    assert not ret.success
    assert "At least one CSV file is required" in ret.stderr

    ret = script_runner.run(["csv2numbers", "--help"], print_result=False)
    assert ret.success
    assert "usage: csv2numbers" in ret.stdout


@pytest.mark.script_launch_mode("inprocess")
def test_version(script_runner: ScriptRunner) -> None:
    """Test Version number."""
    ret = script_runner.run(["csv2numbers", "-V"], print_result=False)
    assert ret.stderr == ""
    assert ret.stdout.strip() == _get_version()


def test_defaults(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with no options."""
    csv_path = str(tmp_path / "format-1.csv")
    shutil.copy("tests/data/format-1.csv", csv_path)

    ret = script_runner.run(["csv2numbers", csv_path], print_result=False)
    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")

    assert numbers_path.exists()
    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert table.cell(3, 1).value == "GROCERY STORE        LONDON"


@pytest.mark.script_launch_mode("inprocess")
def test_defaults_no_header(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with no options."""
    csv_path = str(tmp_path / "format-1.csv")
    shutil.copy("tests/data/format-1.csv", csv_path)

    ret = script_runner.run(["csv2numbers", "--no-header", csv_path], print_result=False)
    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")

    assert numbers_path.exists()
    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert table.cell(3, 1).value == "GROCERY STORE        LONDON"


@pytest.mark.script_launch_mode("inprocess")
def test_errors(script_runner: ScriptRunner) -> None:
    """Test error detection in command line."""
    ret = script_runner.run(
        ["csv2numbers", "--delete=XX", "tests/data/format-1.csv"],
        print_result=False,
    )
    assert "'XX': cannot delete" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", "--transform=XX=POS:YY", "tests/data/format-1.csv"],
        print_result=False,
    )
    assert "transform failed: column(s) do not exist in CSV" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", "--transform=XX=FUNC:Account", "tests/data/format-1.csv"],
        print_result=False,
    )
    assert "'FUNC': invalid transformation" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", '--rename=Foo«bar,"a,b'],
        print_result=False,
    )
    assert "malformed CSV string" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", "--rename=foo"],
        print_result=False,
    )
    assert "column rename maps must be formatted" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", '--delete=Foo«bar,"a,b'],
        print_result=False,
    )
    assert "can't parse argument" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", '--transform=Foo«bar,"a,b'],
        print_result=False,
    )
    assert "malformed CSV string" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", "--transform=foo"],
        print_result=False,
    )
    assert "invalid transformation format" in ret.stderr

    ret = script_runner.run(
        ["csv2numbers", "not-exists.csv"],
        print_result=False,
    )
    assert "not-exists.csv: file not found" in ret.stderr

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Category=LOOKUP:Description",
            "tests/data/matches.csv",
        ],
        print_result=False,
    )
    assert "LOOKUP must have exactly 2 arguments" in ret.stderr

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Category=LOOKUP:XX;YY",
            "tests/data/matches.csv",
        ],
        print_result=False,
    )
    assert "no such file or directory" in ret.stderr

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Category=LOOKUP:XX;tests/data/mapping.numbers",
            "tests/data/matches.csv",
        ],
        print_result=False,
    )
    assert "transform failed: column(s) do not exist in CSV" in ret.stderr

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Category=LOOKUP:Description;tests/data/corrupted.numbers",
            "tests/data/matches.csv",
        ],
        print_result=False,
    )
    assert "Index/Metadata.iwa: invalid IWA file Index/Metadata.iwa" in ret.stderr


@pytest.mark.script_launch_mode("inprocess")
def test_multifile(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with no options."""
    csv_path_1 = str(tmp_path / "format-1.csv")
    shutil.copy("tests/data/format-1.csv", csv_path_1)
    numbers_path_1 = Path(csv_path_1).with_suffix(".numbers")
    csv_path_2 = str(tmp_path / "format-2.csv")
    shutil.copy("tests/data/format-2.csv", csv_path_2)
    numbers_path_2 = Path(csv_path_2).with_suffix(".numbers")

    ret = script_runner.run(
        ["csv2numbers", csv_path_1, csv_path_2, "-o", numbers_path_1, numbers_path_2],
        print_result=False,
    )
    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success

    assert numbers_path_1.exists()
    assert numbers_path_2.exists()

    ret = script_runner.run(
        [
            "csv2numbers",
            "tests/data/format-1.csv",
            "tests/data/format-2.csv",
            "--output",
            "invalid",
        ],
        print_result=False,
    )
    assert "number of input and output file names do not match" in ret.stderr


@pytest.mark.filterwarnings(
    "ignore:'numbers_parser._csv2numbers' found in sys.modules:RuntimeWarning",
)
def test_main(capsys: pytest.CaptureFixture[str]) -> None:
    """Test running _csv2numbers module as __main__."""
    with patch.object(sys, "argv", ["_csv2numbers.py", "--help"]):
        with pytest.raises(SystemExit) as excinfo:
            # Use runpy instead of script_runner to ensure coverage
            runpy.run_module("numbers_parser._csv2numbers", run_name="__main__")

        assert excinfo.value.code == 0

    captured = capsys.readouterr()
    assert "strip whitespace from beginning" in captured.out
    assert captured.err == ""


@pytest.mark.script_launch_mode("inprocess")
def test_arg_len_mismatch(script_runner: ScriptRunner) -> None:
    """Test conversion with no transforms."""
    ret = script_runner.run(
        ["csv2numbers", "tests/data/format-1.csv", "tests/data/format-2.csv", "-o", "test.numbers"],
        print_result=False,
    )
    assert "The number of input and output file names do not match" in ret.stderr


@pytest.mark.script_launch_mode("inprocess")
def test_parse_error(script_runner: ScriptRunner) -> None:
    """Test conversion with no transforms."""
    ret = script_runner.run(
        ["csv2numbers", "tests/data/error.csv"],
        print_result=False,
    )
    assert "tests/data/error.csv@2: unexpected end of data" in ret.stderr


@pytest.mark.script_launch_mode("inprocess")
def test_transforms_format_1(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with transformation."""
    csv_path = str(tmp_path / "format-1.csv")
    shutil.copy("tests/data/format-1.csv", csv_path)

    ret = script_runner.run(
        [
            "csv2numbers",
            "--whitespace",
            "--reverse",
            "--day-first",
            "--date=Date",
            "--delete=Card Member,Account #",
            csv_path,
        ],
        print_result=False,
    )
    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")
    assert numbers_path.exists()

    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert table.cell(1, 1).value == "FLOWERS INC. 202-5551234"
    assert table.cell(2, 0).value == local_date(2008, 4, 2)
    assert table.cell(6, 2).value == 30.99


@pytest.mark.script_launch_mode("inprocess")
def test_transforms_format_2(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with transformation."""
    csv_path = str(tmp_path / "format-2.csv")
    shutil.copy("tests/data/format-2.csv", csv_path)

    ret = script_runner.run(
        [
            "csv2numbers",
            "--whitespace",
            "--day-first",
            "--date=Date",
            "--transform=Paid In=POS:Amount,Withdrawn=NEG:Amount",
            "--delete=Amount,Balance",
            csv_path,
        ],
        print_result=False,
    )
    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")
    assert numbers_path.exists()

    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert table.cell(0, 2).value == "Paid In"
    assert table.cell(0, 3).value == "Withdrawn"
    assert table.cell(1, 3).value == 1.4
    assert table.cell(3, 2).value == 10.0
    assert table.cell(3, 0).value == local_date(2003, 2, 4)


@pytest.mark.script_launch_mode("inprocess")
def test_transforms_format_3(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with transformation."""
    csv_path = str(tmp_path / "format-3.csv")
    shutil.copy("tests/data/format-3.csv", csv_path)

    ret = script_runner.run(
        [
            "csv2numbers",
            "--delete=2,3,4,5",
            "--date=0",
            "--day-first",
            "--no-header",
            "--rename=0:Date,1:Transaction,6:Amount",
            "--transform=6=MERGE:5;6",
            "--whitespace",
            csv_path,
        ],
        print_result=False,
    )

    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")
    assert numbers_path.exists()

    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert table.cell(5, 1).value == "AutoShop.com"
    assert table.cell(7, 0).value == local_date(2023, 9, 26)
    assert table.cell(0, 1).value == "Transaction"
    assert table.cell(0, 2).value == "Amount"
    assert table.cell(7, 2).value == -1283.72


@pytest.mark.script_launch_mode("inprocess")
def test_transforms_format_abs(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with transformation."""
    csv_path = str(tmp_path / "format-abs.csv")
    shutil.copy("tests/data/format-abs.csv", csv_path)

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Amount=ABS:Amount",
            csv_path,
        ],
        print_result=False,
    )

    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")
    assert numbers_path.exists()

    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    assert [table.cell(row, 2).value for row in range(table.num_rows)] == [
        "Amount",
        "",
        1.40,
        100.00,
        10.00,
        20.40,
        9.49,
    ]


@pytest.mark.script_launch_mode("inprocess")
def test_transforms_lookup(script_runner: ScriptRunner, tmp_path: Path) -> None:
    """Test conversion with transformation."""
    csv_path = str(tmp_path / "matches.csv")
    shutil.copy("tests/data/matches.csv", csv_path)

    ret = script_runner.run(
        [
            "csv2numbers",
            "--transform=Category=LOOKUP:Description;tests/data/mapping.numbers",
            csv_path,
        ],
        print_result=False,
    )

    assert ret.stdout == ""
    assert ret.stderr == ""
    assert ret.success
    numbers_path = Path(csv_path).with_suffix(".numbers")
    assert numbers_path.exists()

    doc = Document(str(numbers_path))
    table = doc.sheets[0].tables[0]
    categories = [table.cell(row_num, 3).value for row_num in range(table.num_rows)]
    assert categories == ["Category", "Groceries", "Fuel", "Clothes", "", "Flowers"]

    cls = Transformer("XX", "YY")
    with pytest.raises(NotImplementedError):
        cls.transform_row({})


@pytest.mark.parametrize(
    ("contents", "args", "expected"),
    [
        # Repeated and empty column names
        ("a,b,a\n1,2,3\n", [], [["a", "b", "a"], [1.0, 2.0, 3.0]]),
        ("a,,\n1,2,3\n", [], [["a", "", ""], [1.0, 2.0, 3.0]]),
        ("a,b,a\n1,2,3\n", ["--delete=2"], [["a", "b"], [1.0, 2.0]]),
        ("a,b,a\n1,2,3\n", ["--delete=a"], [["b", "a"], [2.0, 3.0]]),
        ("a,b,a\n1,2,3\n", ["--rename=2:c"], [["a", "b", "c"], [1.0, 2.0, 3.0]]),
        # Rows that are shorter and longer than the header
        ("a,b\n1\n2,3\n", ["--delete=b"], [["a"], [1.0], [2.0]]),
        ("a,b\n1,2,3\n4,5\n", [], [["a", "b", ""], [1.0, 2.0, 3.0], [4.0, 5.0, ""]]),
        ("a,b\n1,2,\n", [], [["a", "b"], [1.0, 2.0]]),
        ("1\n2,3\n", ["--no-header"], [[1.0, ""], [2.0, 3.0]]),
        ("a,b\n1,2\n\n3,4\n", ["--delete=b"], [["a"], [1.0], [None], [3.0]]),
        # Missing dates
        ("a,b\n1\n2,\n", ["--date=b"], [["a", "b"], [1.0, ""], [2.0, ""]]),
    ],
)
@pytest.mark.script_launch_mode("inprocess")
def test_irregular_columns(
    script_runner: ScriptRunner,
    tmp_path: Path,
    contents: str,
    args: list[str],
    expected: list[list[object]],
) -> None:
    """Test that no data is lost if columns can not be identified by a unique name."""
    csv_path = tmp_path / "irregular.csv"
    csv_path.write_text(contents, encoding="utf-8")
    ret = script_runner.run(["csv2numbers", *args, str(csv_path)], print_result=False)
    assert ret.stderr == ""
    assert ret.success

    table = Document(csv_path.with_suffix(".numbers")).sheets[0].tables[0]
    rows = table.rows(values_only=True)
    width = len(expected[0])
    assert [row[:width] for row in rows[: len(expected)]] == expected
    assert not any(value for row in rows for value in row[width:])


@pytest.mark.parametrize("args", [[], ["--no-header"]])
@pytest.mark.script_launch_mode("inprocess")
def test_empty_csv(script_runner: ScriptRunner, tmp_path: Path, args: list[str]) -> None:
    """Test that an empty CSV file is converted to an empty table."""
    csv_path = tmp_path / "empty.csv"
    csv_path.touch()
    ret = script_runner.run(["csv2numbers", *args, str(csv_path)], print_result=False)
    assert ret.stderr == ""
    assert ret.success
    assert csv_path.with_suffix(".numbers").exists()
