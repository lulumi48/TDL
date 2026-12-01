"""Read matching TDL fields from an existing Excel report."""

import datetime
import io
import os
import unicodedata
from dataclasses import dataclass
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

import openpyxl
import xlrd
from defusedxml.common import DefusedXmlException
from openpyxl.utils.exceptions import InvalidFileException

MAX_FILE_BYTES = 12 * 1024 ** 2
MAX_EXPANDED_BYTES = 96 * 1024 ** 2
MAX_PREVIEW_BYTES = 8 * 1024 ** 2
MAX_ROWS = 1600
MAX_COLUMNS = 70
MAX_SHEETS = 30
MAX_CHOICES = 2000

ALIASES = {
    "專案類別": ("項目類別", "專案分類", "報告類別"),
    "業務": ("業務人員", "業務負責人", "Sales"),
    "客戶名稱": ("客戶", "客戶名", "公司名稱", "Customer"),
    "客戶狀態": ("客戶狀況",),
    "客戶類型": ("客戶分類", "客戶別"),
    "專案名稱": ("項目名稱", "計畫名稱", "Project Name"),
    "專案內容": ("工作內容", "專案說明", "項目內容", "報告內容"),
    "進度說明": ("專案進度", "工作進度", "進度", "進度描述"),
    "執行狀態": ("執行進度", "專案狀態", "工作狀態", "狀態"),
    "工程": ("工程廠", "廠別", "負責廠"),
    "工程負責": ("工程負責人", "工程人員"),
    "開案日期": ("日期", "開案日", "立案日期", "專案開始日期"),
    "下階段追蹤日期": ("下階段追蹤日", "下次追蹤日期", "追蹤日期", "下次追蹤日"),
    "更新日期": ("最後更新日期", "最後更新"),
    "預計結案日期": ("預計完成日期", "預計結案日", "目標完成日期", "預定完成日"),
    "備註": ("備考", "附註", "Remarks", "Note"),
}


class ExcelImportError(ValueError):
    pass


@dataclass(frozen=True)
class ExcelRow:
    sheet: str
    number: int
    values: dict

    @property
    def label(self):
        title = self.values.get("專案名稱") or self.values.get("客戶名稱") or self.values.get("專案內容", "")
        description = " ".join(title.split())[:70]
        return f"{self.sheet} · 第 {self.number} 列" + (f" · {description}" if description else "")


def label_key(value):
    value = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return "".join(character for character in value if character.isalnum())


def cell_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        value = value.date() if value.time() == datetime.time() else value
        return value.isoformat(sep=" ") if isinstance(value, datetime.datetime) else value.isoformat()
    if isinstance(value, (datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def lookup_fields(fields):
    labels = {label_key(field): field for field in fields}
    for field in fields:
        for alias in ALIASES.get(field, ()):
            labels.setdefault(label_key(alias), field)
    return labels


def header_fields(row, labels):
    return {index: labels[key] for index, value in enumerate(row) if (key := label_key(value)) in labels}


def sheet_reports(sheet, grid, labels):
    first = [(number, row, header_fields(row, labels)) for number, row in enumerate(grid[:25], 1)]
    if not first:
        return
    header_number, header, columns = max(first, key=lambda group: len(set(group[2].values())))

    # A label/value form has one label followed by its value, repeated down the sheet.
    vertical = {}
    first_value_row = 0
    for row_number, row in enumerate(grid, 1):
        values = [value for value in row if cell_text(value)]
        if len(values) == 2 and label_key(values[0]) in labels and label_key(values[1]) not in labels:
            field = labels[label_key(values[0])]
            if field not in vertical:
                vertical[field] = cell_text(values[1])
                first_value_row = first_value_row or row_number
    if len(columns) <= 1 and len(vertical) > 1:
        yield ExcelRow(sheet, first_value_row, vertical)
        return

    single_column_sheet = len(columns) == 1 and sum(bool(cell_text(value)) for value in header) == 1
    if len(columns) < 2 and not single_column_sheet:
        return
    meaningful = {"專案名稱", "客戶名稱", "專案內容", "進度說明", "備註"}
    for row_number, row in enumerate(grid[header_number:], header_number + 1):
        # Skip repeated header lines and footer rows with no report content.
        if len(header_fields(row, labels)) >= len(columns):
            continue
        values = {
            field: text for index, field in columns.items()
            if index < len(row) and (text := cell_text(row[index]))
        }
        if values and (len(columns) <= 2 or meaningful.intersection(values)):
            yield ExcelRow(sheet, row_number, values)


def xlsx_sheets(content):
    with ZipFile(io.BytesIO(content)) as archive:
        files = archive.infolist()
        if len(files) > 3500 or sum(file.file_size for file in files) > MAX_EXPANDED_BYTES:
            raise ExcelImportError("Excel 解壓後過大，請分成較小的檔案再上傳。")
    workbook = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True, keep_links=False)
    try:
        if len(workbook.worksheets) > MAX_SHEETS:
            raise ExcelImportError(f"每個 Excel 最多可有 {MAX_SHEETS} 個工作表。")
        for sheet in workbook.worksheets:
            yield sheet.title, list(sheet.iter_rows(max_row=MAX_ROWS, max_col=MAX_COLUMNS, values_only=True))
    finally:
        workbook.close()


def xls_sheets(content):
    workbook = xlrd.open_workbook(file_contents=content, on_demand=True, ragged_rows=True)
    try:
        if workbook.nsheets > MAX_SHEETS:
            raise ExcelImportError(f"每個 Excel 最多可有 {MAX_SHEETS} 個工作表。")
        for index in range(workbook.nsheets):
            sheet = workbook.sheet_by_index(index)
            grid = []
            for row in range(min(sheet.nrows, MAX_ROWS)):
                values = []
                for cell in sheet.row_slice(row, end_colx=MAX_COLUMNS):
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        values.append(xlrd.xldate_as_datetime(cell.value, workbook.datemode))
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        values.append(None)
                    else:
                        values.append(cell.value)
                grid.append(values)
            yield sheet.name, grid
            workbook.unload_sheet(index)
    finally:
        workbook.release_resources()


def parse_excel(file, fields):
    if not file or not file.filename:
        raise ExcelImportError("請先選擇 Excel 檔案。")
    extension = os.path.splitext(file.filename)[1].lower()
    if extension not in (".xlsx", ".xlsm", ".xls"):
        raise ExcelImportError("請選擇 .xlsx、.xlsm 或 .xls 格式的 Excel。")
    content = file.stream.read(MAX_FILE_BYTES + 1)
    if not content or len(content) > MAX_FILE_BYTES:
        raise ExcelImportError("Excel 檔案須有內容且不得超過 12 MB。")

    labels = lookup_fields(fields)
    results = []
    total_bytes = 0
    try:
        sheets = xls_sheets(content) if extension == ".xls" else xlsx_sheets(content)
        for name, grid in sheets:
            for report in sheet_reports(name, grid, labels):
                total_bytes += sum(len(text.encode("utf-8")) for text in report.values.values())
                if len(results) >= MAX_CHOICES or total_bytes > MAX_PREVIEW_BYTES:
                    raise ExcelImportError("Excel 內的報告太多，請分成較小的檔案再上傳。")
                results.append(report)
    except ExcelImportError:
        raise
    except (
        BadZipFile, InvalidFileException, xlrd.XLRDError, OSError, KeyError,
        IndexError, ValueError, TypeError, OverflowError, ParseError, DefusedXmlException,
    ) as error:
        raise ExcelImportError("無法讀取這份 Excel。請確認檔案未加密，並以 Excel 重新儲存後上傳。") from error
    if not results:
        raise ExcelImportError("找不到可帶入的報告欄位。請確認 Excel 含有「專案名稱」、「客戶名稱」或「進度說明」等欄位。")
    return results
