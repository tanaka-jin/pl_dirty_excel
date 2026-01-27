from pathlib import Path
import re
import unicodedata
from typing import Sequence, List, Union, Dict

import polars as pl
import openpyxl

import polars as pl


class HeaderRows:
    """
    Helper class to manage header row indices, converting Excel row numbers (1-based)
    to DataFrame row indices (0-based). This class also handles different ways of
    specifying header rows, such as a single integer, a sequence of integers, or a
    dictionary mapping row numbers to column names.
    """

    def __init__(self, values: int | Sequence[int] | Dict[int, str]) -> None:
        """
        Initializes the HeaderRows object.

        Args:
            values:  An integer representing the header row, a sequence of integers
                     representing multiple header rows, or a dictionary mapping row
                     numbers to column names.
        """
        if isinstance(values, int):
            self.values = {values: f"col_{values}"}
        elif isinstance(values, Sequence):
            self.values = {v: f"col_{v}" for v in values}
        elif isinstance(values, Dict):
            self.values = values

    def get_bottom_index(self) -> int:
        """
        Gets the bottom header row index to read data.

        Returns:
            The index of the bottom-most header row (0-based).
        """
        return max(self.get_index())

    def get_index(self) -> List[int]:
        """
        Gets the list of header row indices.

        Returns:
            A list of header row indices (0-based).
        """
        return [i - 1 for i in self.values.keys()]

    def get_names(self) -> List[str]:
        """
        Gets the list of header names.

        Returns:
            A list of header names corresponding to the header rows.
        """
        return list(self.values.values())

    def get_name(self, row: int) -> str:
        """
        Gets the name of a specific header row.

        Args:
            row: The row number (1-based).

        Returns:
            The name of the header row.
        """
        return self.values[row]


def read_dirty_excel(
    file: str | Path,
    sheet_name: str | None = None,
    header_rows: int | Sequence[int] | Dict[int, str] = 1,
    to_longer: bool = False,
    sep: str = "__",
    null_candidate_strings: list[str] = None,
) -> pl.DataFrame:
    """
    Loads an Excel worksheet and returns a Polars DataFrame after cleaning.

    This function performs the following cleaning operations:
    - Reads the header rows and cleans the column names.
    - Reads the data rows.
    - Optionally pivots the table to a longer format.
    - Casts numeric columns to either integer or float.

    Args:
        file: The path to the Excel file or a Google Sheets URL.
        sheet_name: The name of the sheet to read. If None, the first sheet is used.
        header_rows: Header row index/indices **in Excel row numbers (1-based)**.
            Accepts:
              - int: a single header row number (e.g., 1)
              - Sequence[int]: multiple header row numbers (e.g., [2, 1])
              - Dict[int, str]: a mapping from Excel row numbers to column names
            Defaults to 1 (the first row in Excel).
        to_longer: Whether to pivot the table to a longer format based on multi-row
            headers. Defaults to False.
        sep: The separator to join multi-row headers. Defaults to "__".
        null_candidate_strings: strings treated as null when converted to numbers

    Returns:
        A Polars DataFrame containing the cleaned data.
    """
    header_rows = HeaderRows(header_rows)
    column_names = _clean_header(file, sheet_name, header_rows, sep=sep)

    df = _read_file(file, sheet_name, header_row=header_rows.get_bottom_index())
    df = df.rename(dict(zip(df.columns, column_names)))

    if to_longer:
        df = _pivot_longer(df, header_rows, sep=sep)

    df = _cast_int_else_float(df, null_candidates=null_candidate_strings)

    return df


def _pivot_longer(
    df: pl.DataFrame,
    header_rows: HeaderRows,
    sep: str,
) -> pl.DataFrame:
    """
    Converts a wide DataFrame to a longer format based on multi-row headers.
    """
    id_cols = [i for i in df.columns if sep not in i]
    header_rows = header_rows.get_names()

    df = (
        df.unpivot(index=id_cols, on=None, variable_name="x_", value_name="value")
        .with_columns(
            [
                pl.col("x_").str.split(sep).list.get(i).alias(v)
                for i, v in enumerate(header_rows)
            ]
        )
        .select(pl.all().exclude(["x_", "value"]), pl.col("value"))
    )

    return df


def _read_file(
    file: str | Path,
    sheet_name: str,
    has_header: bool = True,
    header_row: int = None,
) -> pl.DataFrame:
    """
    Reads an Excel file into a Polars DataFrame.

    This function supports reading from both local Excel files and Google Sheets URLs.

    Args:
        file: The path to the Excel file or a Google Sheets URL.
        sheet_name: The name of the sheet to read.
        has_header: Whether the Excel file has a header. Defaults to True.
        header_row: The row number of the header row (0-indexed). Defaults to None.

    Returns:
        A Polars DataFrame containing the data from the Excel file.
    """
    if str(file).startswith("https://docs.google.com/spreadsheets"):
        from google.colab import sheets

        sheet = sheets.InteractiveSheet(
            url=file,
            worksheet_name=sheet_name,
            backend="polars",
            display=False,
            include_column_headers=False,
        )
        df = sheet.as_df()
        df = df.select(pl.all().replace("", None))

        # eliminate header rows
        if has_header:
            df = df.slice(header_row + 1)

        return df

    elif file.suffix in (".xlsx", ".xls") and not has_header:
        df = pl.read_excel(
            source=file,
            sheet_name=sheet_name,
            engine="calamine",
            has_header=False,
            infer_schema_length=100,
            drop_empty_rows=False,
        )
        return df

    elif file.suffix in (".xlsx", ".xls"):
        df = pl.read_excel(
            source=file,
            sheet_name=sheet_name,
            engine="calamine",
            read_options={"header_row": header_row},
            infer_schema_length=100,
        )
        return df

    else:
        raise ValueError(f"Unsupported file type: {file}")


def _clean_header(
    file: str | Path,
    sheet_name: str | None,
    header_rows: HeaderRows,
    sep: str = "__",
) -> List[str]:
    """
    Reads header rows and formats column names.

    This function performs the following operations to clean and format the header:
    - Reads the specified header rows from the Excel file.
    - Combines multi-row headers using the specified separator.
    - Fills null values in the header rows by propagating the last valid value forward.
    - Normalizes whitespace and full-width characters.
    - Adds a suffix to duplicate column names to ensure uniqueness.

    Args:
        file: The path to the Excel file or a Google Sheets URL.
        sheet_name: The name of the sheet to read.
        header_rows: A HeaderRows object specifying the header rows.
        sep: The separator to join multi-row headers. Defaults to "__".

    Returns:
        A list of cleaned column names.
    """

    raw_rows = header_rows.get_index()
    n_rows = max(raw_rows) + 1

    headers = _read_file(file, sheet_name, has_header=False).head(n_rows)

    headers = (
        headers.transpose()
        .select(pl.nth(raw_rows))
        .select(
            pl.all()
            .fill_null(strategy="forward")
            .str.normalize(form="NFKC")
            .str.replace_all("\n", "")
            .str.replace_all(r"\s+", " ")
            .str.strip_chars()
        )
        .select(
            pl.concat_str(
                pl.all().cast(pl.Utf8),
                separator=sep,
                ignore_nulls=True,
            ).alias("col")
        )
        .select(
            (
                pl.col("col")
                + pl.lit("_")
                + pl.int_range(pl.len()).over("col").cast(pl.Utf8).str.replace("0", "")
            ).str.strip_chars("_")
        )
        .transpose()
        .rows()[0]
    )

    return headers


def _cast_int_else_float(df: pl.DataFrame, null_candidates: list[str] = None) -> pl.DataFrame:
    """
    Casts columns to integer or float if possible.

    This function iterates through each column in the DataFrame and attempts to cast it
    to an Int64. If the cast is successful without loss of information (i.e., all
    non-null values can be represented as integers), the column is cast to Int64.
    Otherwise, it attempts to cast the column to Float64. If neither cast is possible
    without loss of information, the column is left unchanged.

    Args:
        df: The input Polars DataFrame.
        as_null_strings: strings replaced as null when converted to number

    Returns:
        A Polars DataFrame with columns cast to integer or float where possible.
    """
    exprs = []

    for c in df.columns:
        raw = pl.col(c)
        if null_candidates:
            s = raw.replace({v: None for v in null_candidates})
        else:
            s = raw

        i = s.cast(pl.Int64, strict=False)
        int_ok = df.select((s.is_null() | i.is_not_null()).all()).item()

        if int_ok:
            exprs.append(i.alias(c))
            continue

        f = raw.cast(pl.Float64, strict=False)
        float_ok = df.select((s.is_null() | f.is_not_null()).all()).item()

        if float_ok:
            exprs.append(f.alias(c))
        else:
            exprs.append(raw.alias(c))

    return df.with_columns(exprs)
