# pl_dirty_excel

神エクセル（形式が整っていない Excel ワークシート）をデータフレームとして読み込むためのライブラリ。

A library for reading messy Excel worksheets (Excel worksheets with inconsistent formatting) as dataframes.

## Installation

```bash
pip install git+https://github.com/tanaka-jin/pl_dirty_excel.git
```

## Usage

```python
from pl_dirty_excel import read_dirty_excel
import pandas as pd

# Read the excel file
df = read_dirty_excel("path/to/your/excel_file.xlsx")

# Example with complex parameters:
df = read_dirty_excel(
    "https://docs.google.com/spreadsheets/d/[SPREADSHEET_ID]",
    sheet_name="data",
    header_rows=[1, 3, 2],
    to_longer=True
)
# In this example, we are reading from a sheet named "data", using rows 1, 3, and 2 as combined headers, and converting the data to a longer format.
```

## Currently Supported Excel File Types

このライブラリは、さまざまな形式の問題があるExcelファイルを処理するように設計されています。
This library is designed to handle Excel files with various formatting issues, including:

- 結合された／複数行にまたがるヘッダー行 (Merged cells)
- 不規則なデータ開始位置 (Irregular data start positions)
- 横持ちのデータ (wide-format table)
