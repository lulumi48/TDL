"""Read matching TDL fields from an existing Excel report."""

import datetime
import io
import os
import re
import unicodedata
from dataclasses import dataclass
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

import openpyxl
import xlrd
from defusedxml.ElementTree import iterparse
from defusedxml.common import DefusedXmlException
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.xml.constants import SHEET_MAIN_NS

MAX_FILE_BYTES = 30 * 1024 ** 2
MAX_EXPANDED_BYTES = 96 * 1024 ** 2
MAX_PREVIEW_BYTES = 8 * 1024 ** 2
MAX_ROWS = 1600
MAX_COLUMNS = 70
MAX_SHEETS = 30
MAX_CHOICES = 2000
PROJECT_FIELDS = ("專案名稱", "專案內容", "進度說明")
DETAIL_FIELDS = ("專案內容", "進度說明", "備註")
TOTAL_LABELS = {"合計", "小計", "總計", "total", "subtotal", "grandtotal"}
SUMMARY_SHEETS = {"客戶統計", "客戶分析", "業績對應"}
DITTO = {"同上", "續上", "续上", "〃", "↑"}
CONTENT_PROGRESS = ("專案內容", "進度說明")

ALIASES = {
    "專案類別": ("項目類別", "專案分類", "報告類別"),
    "業務": ("業務人員", "業務負責人", "Sales"),
    "客戶名稱": ("客戶", "客戶名", "客户名称", "客户", "公司名稱", "Customer", "Customer Name"),
    "客戶狀態": ("客戶狀況",),
    "客戶類型": ("客戶分類", "客戶類別", "客戶別", "客户类型", "Customer Type"),
    "專案名稱": ("專案", "項目", "項目名稱", "项目", "项目名称", "計畫名稱", "Project", "Project Name", "Project Title"),
    "專案內容": ("工作內容", "專案說明", "項目內容", "项目内容", "项目说明", "專案摘要",
               "案件內容", "報告內容", "需求說明", "Project Description", "Scope of Work"),
    "進度說明": ("專案進度", "工作進度", "進度", "進度描述", "進度備註", "進度更新", "進度說明與備註",
               "進度及說明", "進展說明", "進展", "專案執行進度", "執行進度說明", "執行情形", "進度摘要", "目前進度", "最新進度",
               "實際進度", "處理進度", "追蹤進度", "開發進度", "本週進度", "本周進度", "本月進度",
               "本週工作進度", "上週進度", "進度回報", "进度说明", "项目进度", "工作进度", "目前进度",
               "本周进度", "最新进展", "Progress", "Progress Update", "Progress Notes", "Project Progress",
               "Status Update", "Status Notes", "Update Notes", "Weekly Update"),
    "執行狀態": ("執行進度", "專案狀態", "工作狀態", "狀態"),
    "工程": ("工程廠", "廠別", "負責廠"),
    "工程負責": ("工程負責人", "工程人員"),
    "開案日期": ("日期", "開案日", "立案日期", "專案開始日期", "Start Date"),
    "下階段追蹤日期": ("下階段追蹤日", "下次追蹤日期", "追蹤日期", "下次追蹤日"),
    "更新日期": ("最後更新日期", "最後更新"),
    "預計結案日期": ("預計完成日期", "預計結案日", "目標完成日期", "預定完成日"),
    "備註": ("備考", "附註", "Remarks", "Note"),
}

# Match specific product names and abbreviations. Short codes must be separate from other model letters and numbers.
CUSTOMER_TYPES = {
    "A/D電源(含ATX)": r"(?:a[ /-]*d|ac[ /-]*dc)\s*[電电]源|交直流[電电]源|(?<![a-z0-9])(?:a[ /-]+d|ac[ /-]*dc|atx(?:\s*\d+(?:\.\d+)?)?)(?![a-z0-9])",
    "AI/伺服器": r"伺服器|服务器|資料中心|数据中心|(?<![a-z0-9])(?:servers?|data[ -]?cent(?:er|re)s?)(?![a-z0-9])",
    "BBU": r"電池備援|电池备援|備援電池|备援电池|(?<![a-z0-9])(?:bbu|battery backup units?)(?![a-z0-9])",
    "記憶體(DDR)": r"記憶體|记忆体|內存|内存|(?<![a-z0-9])(?:lp)?ddr[2-6]?x?(?![a-z0-9])",
    "顯示卡(VGA)": r"顯示卡|显示卡|顯卡|显卡|(?<![a-z0-9])(?:vga|graphics cards?)(?![a-z0-9])",
    "桌上型電腦(Desktop)": r"桌上型?[電电][腦脑]|桌面[電电][腦脑]|桌[機机]|[台臺]式(?:[電电][腦脑]|[機机])|(?<![a-z0-9])desktops?(?![a-z0-9])",
    "筆記型電腦(NB)": r"筆記型電腦|笔记型电脑|筆記本|笔记本|筆電|笔电|(?<![a-z0-9])(?:nb|laptops?|notebooks?)(?![a-z0-9])",
    "工業電腦(IPC)": r"工業電腦|工业电脑|工控[機机]|工控電腦|工控电脑|(?<![a-z0-9])(?:ipc|industrial (?:pcs?|computers?))(?![a-z0-9])",
    "網通電源(POE)": r"網通電源|网通电源|(?:網路|网络|乙太網路|以太网)供[電电]|(?<![a-z0-9])(?:poe|power over ethernet)(?![a-z0-9])",
    "車用電子(Automotive)": r"車用|车用|車載|车载|車規|车规|汽車電子|汽车电子|(?<![a-z0-9])(?:automotive|vehicle electronics)(?![a-z0-9])",
    "電源模塊(Power Module)": r"[電电]源模[塊块組组]|(?<![a-z0-9])(?:power[ -]*modules?|dc[ /-]*dc[ -]*modules?)(?![a-z0-9])",
    "馬達控制(含變頻器)": r"馬達控制|马达控制|電機控制|电机控制|變頻器|变频器|(?<![a-z0-9])(?:vfd|motor (?:control|drives?))(?![a-z0-9])",
    "儲能電源": r"[儲储]能|(?<![a-z0-9])(?:b?ess|energy storage)(?![a-z0-9])",
    "光模塊": r"光模[塊块組组]|光收[發发]器|光收[發发]模[塊块組组]|(?<![a-z0-9])(?:optical (?:transceivers?|modules?)|sfp(?:28)?|qsfp(?:28|56|dd)?|osfp)(?![a-z0-9])",
    "其他": r"^(?:其他|其它|others?)(?:類型|类型)?$",
}
CUSTOMER_TYPE_OPTIONS = tuple(CUSTOMER_TYPES)
CUSTOMER_TYPE_PATTERNS = tuple((option, re.compile(pattern)) for option, pattern in CUSTOMER_TYPES.items())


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


CUSTOMER_TYPE_KEYS = {label_key(option): option for option in CUSTOMER_TYPE_OPTIONS}


def customer_type_matches(value):
    text = " ".join(unicodedata.normalize("NFKC", value).casefold().split())
    exact = CUSTOMER_TYPE_KEYS.get(label_key(text))
    if exact:
        return (exact,)
    return tuple(option for option, pattern in CUSTOMER_TYPE_PATTERNS if pattern.search(text))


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
    labels = {label_key(field): (field,) for field in fields}
    for field in fields:
        for alias in ALIASES.get(field, ()):
            labels.setdefault(label_key(alias), (field,))
    return labels


def header_label(value, labels):
    if not isinstance(value, str) or len(value) > 100:
        return ()
    text = unicodedata.normalize("NFKC", value).strip()
    key = label_key(text)
    if key in labels:
        return labels[key]
    base = re.sub(r"^\d{1,4}(?:[./-]\d{1,2}){1,2}\s*", "", text)
    base = re.sub(r"(?:\s*\([^()]*\)|\s*\d{1,4}(?:[./-]\d{1,2}){1,2})+$", "", base)
    key = label_key(base)
    if key in labels:
        return labels[key]
    if re.fullmatch(
        r"(?:專案內容|工作內容|項目內容|项目内容|projectdescription)(?:及|與|和|暨|and)?"
        r"(?:進度|進度說明|工作進度|进度说明|progress|progressupdate)",
        key,
    ):
        return tuple(field for field in CONTENT_PROGRESS if field in labels)
    return ()


def header_fields(row, labels):
    columns = {index: fields for index, value in enumerate(row) if (fields := header_label(value, labels))}
    if "進度說明" in labels and any(label_key(row[index]) == "執行狀態" for index in columns):
        for index in columns:
            if label_key(row[index]) == "執行進度":
                columns[index] = ("進度說明",)
    return columns


def column_fields(columns):
    return {field for fields in columns.values() for field in fields}


SECTION_TITLE = re.compile(
    r"(?im)^\s*(專案內容|工作內容|項目內容|项目内容|進度說明|進度|工作進度|进度说明|"
    r"project description|progress(?: update)?)\s*[:：][ \t]*"
)


def detail_values(fields, value, labels):
    if fields != CONTENT_PROGRESS:
        return ((field, value) for field in fields)
    markers = list(SECTION_TITLE.finditer(value))
    if not markers:
        return ((field, value) for field in fields)
    chunks = [("專案內容", value[:markers[0].start()].strip())]
    for i, marker in enumerate(markers):
        stop = markers[i + 1].start() if i + 1 < len(markers) else len(value)
        for field in header_label(marker[1], labels):
            chunks.append((field, value[marker.end():stop].strip()))
    return chunks


def collect_value(values, field, text):
    if not text:
        return
    entries = values.setdefault(field, [])
    if text not in entries and (field in DETAIL_FIELDS or not entries):
        entries.append(text)


def flat_values(values):
    return {field: "\n".join(entries) for field, entries in values.items()}


def project_row(values):
    return any(values.get(field) for field in PROJECT_FIELDS) and not any(
        label_key(values.get(field)) in TOTAL_LABELS for field in ("專案名稱", "客戶名稱")
    )


def merged_values(grid, columns, merges, header_number):
    shared = {}
    for first_col, first_row, _, last_row in merges:
        column = first_col - 1
        if column not in columns or not header_number < first_row < last_row:
            continue
        if first_row > len(grid) or column >= len(grid[first_row - 1]):
            continue
        value = cell_text(grid[first_row - 1][column])
        if value:
            for number in range(first_row + 1, min(last_row, len(grid)) + 1):
                if (number, column) in shared:
                    raise ExcelImportError("Excel 有重疊的合併儲存格，請修正後再上傳。")
                shared[number, column] = (first_row, value)
    return shared


def sheet_reports(sheet, grid, merges, labels):
    candidates = [
        (number, row, fields)
        for number, row in enumerate(grid[:60], 1)
        if (fields := header_fields(row, labels))
    ]
    if not candidates:
        return
    strong = [entry for entry in candidates if len(entry[2]) >= 2
              and set(PROJECT_FIELDS).intersection(column_fields(entry[2]))]
    header_number, header, columns = strong[0] if strong else max(
        candidates, key=lambda group: (bool(set(PROJECT_FIELDS).intersection(column_fields(group[2]))), len(group[2])),
    )
    header_keys = {label_key(value) for value in header}
    if sheet in SUMMARY_SHEETS and header_keys.intersection(("報告數", "系統編號")):
        return

    # A label/value form has one label followed by its value, repeated down the sheet.
    if len(columns) <= 1:
        vertical = {}
        first_value_row = 0
        for row_number, row in enumerate(grid, 1):
            values = [cell_text(value) for value in row if cell_text(value)]
            if len(values) == 2 and (fields := header_label(values[0], labels)) and not header_label(values[1], labels):
                for field, text in detail_values(fields, values[1], labels):
                    collect_value(vertical, field, text)
                first_value_row = first_value_row or row_number
        vertical = flat_values(vertical)
        if len(vertical) > 1 and project_row(vertical):
            yield ExcelRow(sheet, first_value_row, vertical)
            return

    single_column_sheet = len(columns) == 1 and sum(bool(cell_text(value)) for value in header) == 1
    if not set(PROJECT_FIELDS).intersection(column_fields(columns)) or (len(columns) < 2 and not single_column_sheet):
        return

    merges = tuple(merges)
    shared = merged_values(grid, columns, merges, header_number)
    reports = {}
    previous = None
    for number, row in enumerate(grid[header_number:], header_number + 1):
        repeated = header_fields(row, labels)
        if repeated and (
            repeated == columns
            or (len(repeated) >= 2 and set(PROJECT_FIELDS).intersection(column_fields(repeated))
                and len(repeated) * 2 >= sum(bool(cell_text(value)) for value in row))
        ):
            if repeated != columns:
                columns = repeated
                shared = merged_values(grid, columns, merges, number)
            previous = None
            continue
        values = {}
        raw_fields = set()
        project_number = number
        ditto = False
        for column, fields in columns.items():
            value = cell_text(row[column]) if column < len(row) else ""
            if value in DITTO and fields == ("專案名稱",):
                ditto = True
                continue
            if value:
                raw_fields.update(fields)
            elif entry := shared.get((number, column)):
                anchor, value = entry
                if fields == ("專案名稱",):
                    project_number = anchor
            if value:
                for field, text in detail_values(fields, value, labels):
                    collect_value(values, field, text)
        flattened = flat_values(values)
        prior = reports.get(previous, {})
        same_customer = not flattened.get("客戶名稱") or values["客戶名稱"] == prior.get("客戶名稱")
        progress_only = (
            raw_fields.intersection(("進度說明", "備註"))
            and not raw_fields.intersection(("專案名稱", "專案內容"))
        )
        if (project_number == number and prior.get("專案名稱") and same_customer
                and (ditto or progress_only) and column_fields(columns).intersection(("專案名稱",))):
            project_number = previous
        if not project_row(flattened) and not (
            project_number != number and prior and raw_fields == {"備註"}
        ):
            previous = None
            continue
        if not (raw_fields.intersection(PROJECT_FIELDS) or
                (project_number != number and "備註" in raw_fields)):
            continue
        combined = reports.setdefault(project_number, {})
        for field, entries in values.items():
            for text in entries:
                collect_value(combined, field, text)
        previous = project_number

    for number, values in reports.items():
        yield ExcelRow(sheet, number, flat_values(values))


def xlsx_merges(sheet):
    # Read-only worksheets omit merged ranges. Read their declarations without loading drawings.
    with sheet._get_source() as source:
        for _, element in iterparse(source, events=("end",)):
            if element.tag == f"{{{SHEET_MAIN_NS}}}mergeCell":
                yield range_boundaries(element.attrib["ref"])
            element.clear()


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
            grid = list(sheet.iter_rows(max_row=MAX_ROWS, max_col=MAX_COLUMNS, values_only=True))
            yield sheet.title, grid, xlsx_merges(sheet)
    finally:
        workbook.close()


def xls_sheets(content):
    workbook = xlrd.open_workbook(
        file_contents=content, on_demand=True, ragged_rows=True, formatting_info=True,
    )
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
            merges = [(first_col + 1, first_row + 1, last_col, last_row)
                      for first_row, last_row, first_col, last_col in sheet.merged_cells]
            yield sheet.name, grid, merges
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
        raise ExcelImportError(f"Excel 檔案須有內容且不得超過 {MAX_FILE_BYTES // 1024 ** 2} MB。")

    labels = lookup_fields(fields)
    results = []
    total_bytes = 0
    try:
        sheets = xls_sheets(content) if extension == ".xls" else xlsx_sheets(content)
        for name, grid, merges in sheets:
            for report in sheet_reports(name, grid, merges, labels):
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
        raise ExcelImportError("找不到可匯入的專案。請確認 Excel 含有「專案名稱」、「專案內容」或「進度說明」等欄位及資料。")
    return results
