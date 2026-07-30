import io
from dataclasses import dataclass
from typing import Any, Optional

import openpyxl

from utils.excel_parser import XLS_SIGNATURE


@dataclass(frozen=True)
class _SimpleSide:
    style: Any = None


@dataclass(frozen=True)
class _SimpleBorder:
    left: _SimpleSide
    right: _SimpleSide
    top: _SimpleSide
    bottom: _SimpleSide


@dataclass(frozen=True)
class _SimpleCellAddress:
    coordinate: str


class _XlrdMergedRange:
    def __init__(self, min_row: int, min_col: int, max_row: int, max_col: int):
        self.min_row = min_row
        self.min_col = min_col
        self.max_row = max_row
        self.max_col = max_col
        self.start_cell = _SimpleCellAddress(self._coordinate(min_row, min_col))

    @staticmethod
    def _coordinate(row_idx: int, col_idx: int) -> str:
        from openpyxl.utils import get_column_letter

        return f"{get_column_letter(col_idx)}{row_idx}"

    def __str__(self) -> str:
        start = self._coordinate(self.min_row, self.min_col)
        end = self._coordinate(self.max_row, self.max_col)
        return start if start == end else f"{start}:{end}"


class _XlrdMergedCells:
    def __init__(self, ranges: list[_XlrdMergedRange]):
        self.ranges = ranges


class _XlrdCell:
    def __init__(self, value: Any, border: _SimpleBorder):
        self.value = value
        self.border = border


class _XlrdSheet:
    def __init__(self, book: Any, sheet: Any):
        self._book = book
        self._sheet = sheet
        self.title = sheet.name
        self.max_row = sheet.nrows
        self.max_column = sheet.ncols
        self.merged_cells = _XlrdMergedCells([
            _XlrdMergedRange(row_start + 1, col_start + 1, row_end, col_end)
            for row_start, row_end, col_start, col_end in sheet.merged_cells
        ])
        self._cell_cache: dict[tuple[int, int], _XlrdCell] = {}

    def cell(self, row: int, column: int) -> _XlrdCell:
        key = (row, column)
        if key not in self._cell_cache:
            self._cell_cache[key] = _XlrdCell(
                self._cell_value(row, column),
                self._cell_border(row, column),
            )
        return self._cell_cache[key]

    def _cell_value(self, row: int, column: int) -> Any:
        import xlrd

        row_idx = row - 1
        col_idx = column - 1
        if row_idx < 0 or col_idx < 0 or row_idx >= self._sheet.nrows or col_idx >= self._sheet.ncols:
            return None

        cell = self._sheet.cell(row_idx, col_idx)
        blank_type = getattr(xlrd, "XL_CELL_BLANK", 6)
        if cell.ctype in {xlrd.XL_CELL_EMPTY, blank_type}:
            return None
        if cell.ctype == xlrd.XL_CELL_DATE:
            try:
                return xlrd.xldate_as_datetime(cell.value, self._book.datemode)
            except Exception:
                return cell.value
        if cell.ctype == xlrd.XL_CELL_BOOLEAN:
            return bool(cell.value)
        if cell.ctype == xlrd.XL_CELL_ERROR:
            return None
        return cell.value

    def _cell_border(self, row: int, column: int) -> _SimpleBorder:
        try:
            xf_index = self._sheet.cell_xf_index(row - 1, column - 1)
            border = self._book.xf_list[xf_index].border
            left = border.left_line_style or None
            right = border.right_line_style or None
            top = border.top_line_style or None
            bottom = border.bottom_line_style or None
        except Exception:
            left = right = top = bottom = None
        return _SimpleBorder(
            left=_SimpleSide(left),
            right=_SimpleSide(right),
            top=_SimpleSide(top),
            bottom=_SimpleSide(bottom),
        )


class _XlrdWorkbook:
    def __init__(self, file_bytes: bytes):
        import xlrd

        self._book = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
        self.worksheets = [
            _XlrdSheet(self._book, self._book.sheet_by_index(sheet_index))
            for sheet_index in range(self._book.nsheets)
        ]

    def close(self) -> None:
        self._book.release_resources()


class WorkbookSnapshot:
    def __init__(self, file_bytes: bytes):
        self.file_bytes = file_bytes
        if file_bytes.startswith(XLS_SIGNATURE):
            self.workbook = _XlrdWorkbook(file_bytes)
        else:
            self.workbook = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)

    @property
    def first_sheet(self):
        return self.workbook.worksheets[0] if self.workbook.worksheets else None

    def close(self) -> None:
        self.workbook.close()


def first_sheet_from_snapshot(workbook_snapshot: Optional[WorkbookSnapshot]):
    return workbook_snapshot.first_sheet if workbook_snapshot is not None else None
