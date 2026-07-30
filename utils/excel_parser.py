import io
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter


XLS_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_SIGNATURE = b"PK"


def parse_excel_to_text(file_bytes: bytes, filename: str | None = None) -> str:
    """
    将 Excel 转为包含工作表名和单元格坐标的文本。

    支持通过 openpyxl 解析真实的 .xlsx/.xlsm 文件，通过 xlrd 解析真实的 .xls 文件。
    非法文件会抛出 ValueError，便于接口返回 400，而不是泄露内部 traceback。
    """
    suffix = Path(filename or "").suffix.lower()
    if suffix == ".xls" or file_bytes.startswith(XLS_SIGNATURE):
        return _parse_xls_to_text(file_bytes)
    if suffix in {".xlsx", ".xlsm"} or file_bytes.startswith(ZIP_SIGNATURE):
        return _parse_xlsx_to_text(file_bytes)
    raise ValueError("无法识别 Excel 文件格式，请上传有效的 .xlsx、.xlsm 或 .xls 文件")


def _parse_xlsx_to_text(file_bytes: bytes) -> str:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
    except Exception as exc:
        raise ValueError(f"无法解析 .xlsx/.xlsm 文件，文件可能损坏、加密或实际格式不是 Excel: {exc}") from exc

    rows_output: list[str] = []
    try:
        for sheet in wb.worksheets:
            merged_starts = {
                merged_range.start_cell.coordinate: str(merged_range)
                for merged_range in sheet.merged_cells.ranges
            }
            sheet_rows: list[str] = []

            for row_idx, row in enumerate(sheet.iter_rows(values_only=False), start=1):
                cell_strs = []
                for col_idx, cell in enumerate(row, start=1):
                    val_str = format_cell_value(cell.value)
                    if val_str == "":
                        continue

                    coord = f"{get_column_letter(col_idx)}{row_idx}"
                    merged_info = f" (合并{merged_starts[coord]})" if coord in merged_starts else ""
                    cell_strs.append(f"{coord}:{val_str}{merged_info}")

                if cell_strs:
                    sheet_rows.append(f"第{row_idx}行: " + ", ".join(cell_strs))

            if sheet_rows:
                rows_output.append(f"工作表: {sheet.title}")
                rows_output.extend(sheet_rows)
    finally:
        wb.close()

    return "\n".join(rows_output)


def _parse_xls_to_text(file_bytes: bytes) -> str:
    try:
        import xlrd
    except ImportError as exc:
        raise ValueError("当前环境缺少 xlrd，无法解析 .xls 文件，请重新构建镜像安装最新依赖") from exc

    try:
        book = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
    except Exception as exc:
        raise ValueError(f"无法解析 .xls 文件，文件可能损坏、加密或实际格式不是 Excel: {exc}") from exc

    rows_output: list[str] = []
    try:
        for sheet in book.sheets():
            merged_starts = {
                (rlo, clo): f"{get_column_letter(clo + 1)}{rlo + 1}:{get_column_letter(chi)}{rhi}"
                for rlo, rhi, clo, chi in sheet.merged_cells
            }
            sheet_rows: list[str] = []

            for row_idx in range(sheet.nrows):
                cell_strs = []
                for col_idx in range(sheet.ncols):
                    cell = sheet.cell(row_idx, col_idx)
                    if cell.ctype == xlrd.XL_CELL_EMPTY:
                        continue

                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate_as_datetime(value, book.datemode)
                        except Exception:
                            pass
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)

                    val_str = format_cell_value(value)
                    if val_str == "":
                        continue

                    coord = f"{get_column_letter(col_idx + 1)}{row_idx + 1}"
                    merged_info = f" (合并{merged_starts[(row_idx, col_idx)]})" if (row_idx, col_idx) in merged_starts else ""
                    cell_strs.append(f"{coord}:{val_str}{merged_info}")

                if cell_strs:
                    sheet_rows.append(f"第{row_idx + 1}行: " + ", ".join(cell_strs))

            if sheet_rows:
                rows_output.append(f"工作表: {sheet.name}")
                rows_output.extend(sheet_rows)
    finally:
        book.release_resources()

    return "\n".join(rows_output)


def format_cell_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, Decimal):
        value = float(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    return str(value).strip()
