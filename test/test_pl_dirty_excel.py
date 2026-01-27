from pathlib import Path
from typing import Callable, Iterable

import openpyxl
import polars as pl
import pytest

from pl_dirty_excel import read_dirty_excel


@pytest.fixture
def write_table(tmp_path: Path) -> Callable[
    [Iterable[Iterable[object]], Iterable[str] | None, str | None],
    Path,
]:
    """
    Fixture to create an Excel file with specified data, merged cells, and sheet name.

    Args:
        tmp_path: pytest fixture providing a temporary directory.

    Returns:
        A callable that takes rows, merged_cells, and sheet_name as input and returns the path to the created Excel file.
    """
    def _write_table(
        rows: Iterable[Iterable[object]],
        merged_cells: Iterable[str] | None = None,
        sheet_name: str | None = None,
    ) -> Path:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        if sheet_name:
            sheet.title = sheet_name

        for row_idx, row in enumerate(rows, start=1):
            for col_idx, value in enumerate(row, start=1):
                sheet.cell(row=row_idx, column=col_idx, value=value)

        for merge in merged_cells or []:
            sheet.merge_cells(merge)

        path = tmp_path / "workbook.xlsx"
        workbook.save(path)
        return path

    return _write_table


def test_single_row_header(write_table: Callable[..., Path]) -> None:
    """Test reading a simple Excel file with a single-row header."""
    path = write_table(
        rows=[
            ["name", "age"],
            ["Alice", 30],
            ["Bob", 40],
        ],
    )

    result = read_dirty_excel(path)
    expected = pl.DataFrame({"name": ["Alice", "Bob"], "age": [30, 40]})

    assert result.equals(expected)


def test_multi_row_header_list(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file with a multi-row header specified as a list of row numbers."""
    path = write_table(
        rows=[
            ["Group", "Group"],
            ["A", "B"],
            [1, 2],
        ],
    )

    result = read_dirty_excel(path, header_rows=[1, 2])

    expected = pl.DataFrame({"Group__A": [1], "Group__B": [2]})
    assert result.equals(expected)


def test_merged_header_cells(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file with merged header cells."""
    path = write_table(
        rows=[
            ["Region", None, "Value"],
            ["East", "West", "Total"],
            [10, 20, 30],
        ],
        merged_cells=["A1:B1"],
    )

    result = read_dirty_excel(path, header_rows=[1, 2])

    expected = pl.DataFrame({"Region__East": [10], "Region__West": [20], "Value__Total": [30]})
    assert result.equals(expected)


def test_whitespace_and_fullwidth_normalization(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file with whitespace and full-width characters in the header."""
    path = write_table(
        rows=[
            [" Foo\nBar ", " Ｂａｚ  "],
            [1, 2],
        ],
    )

    result = read_dirty_excel(path)

    expected = pl.DataFrame({"FooBar": [1], "Baz": [2]})
    assert result.equals(expected)


def test_duplicate_header_resolution(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file with duplicate header names."""
    path = write_table(
        rows=[
            ["ID", "id", " ID  "],
            [100, 200, 300],
        ],
    )

    result = read_dirty_excel(path)

    expected = pl.DataFrame({"ID": [100], "id": [200], "ID_1": [300]})
    assert result.equals(expected)


def test_drop_empty_rows_and_columns(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file while dropping empty rows and columns."""
    path = write_table(
        rows=[
            [None, None],
            ["name", "value"],
            ["Alice", 1],
            [None, None],
        ],
    )

    result = read_dirty_excel(path, header_rows=1)
    print(result)

    expected = pl.DataFrame({"name": ["Alice"], "value": [1]})
    assert result.equals(expected)


def test_header_row_offset(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file with a header row offset."""
    path = write_table(
        rows=[
            ["metadata", "ignore"],
            ["preamble", None],
            ["City", "Population"],
            ["NYC", 8_000_000]
        ],
    )

    result = read_dirty_excel(path, header_rows=3)

    expected = pl.DataFrame({"City": ["NYC"], "Population": [8_000_000]})
    assert result.equals(expected)


def test_longer_output(write_table: Callable[..., Path]) -> None:
    """Test reading an Excel file and converting it to a longer format."""
    path = write_table(
        rows=[
            ["Group", "Group"],
            ["A", "B"],
            [1, 2],
        ],
    )

    result = read_dirty_excel(path, header_rows=[1, 2], to_longer=True)
    print(result)

    expected = pl.DataFrame({
        "col_1": ["Group", "Group"],
        "col_2": ["A", "B"],
        "value": [1, 2],
    })
    assert result.equals(expected)

def test_null_strings(write_table: Callable[..., Path]) -> None:
    """Test reading a simple Excel file with a single-row header."""
    path = write_table(
        rows=[
            ["name", "age"],
            ["Alice", "30"],
            ["Bob", "-"],
        ],
    )

    result = read_dirty_excel(path, null_candidate_strings=["-"])
    expected = pl.DataFrame({"name": ["Alice", "Bob"], "age": [30, None]})

    assert result.equals(expected)
