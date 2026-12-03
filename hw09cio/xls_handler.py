from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import xlrd


def read_xls_rows(path: Path) -> tuple[str, list[list[Any]]]:
    """Read first sheet of a legacy .xls file via xlrd as (sheet_name, rows)."""
    book = xlrd.open_workbook(str(path))
    sheet = book.sheet_by_index(0)
    rows: list[list[Any]] = []
    for r in range(sheet.nrows):
        row_vals: list[Any] = []
        for c in range(sheet.ncols):
            cell = sheet.cell(r, c)
            if cell.ctype == xlrd.XL_CELL_DATE:
                y, m, d, hh, mm, ss = xlrd.xldate_as_tuple(cell.value, book.datemode)
                row_vals.append(dt.date(y, m, d))
            elif cell.ctype == xlrd.XL_CELL_EMPTY:
                row_vals.append(None)
            else:
                row_vals.append(cell.value)
        rows.append(row_vals)
    return sheet.name or "Лист1", rows
