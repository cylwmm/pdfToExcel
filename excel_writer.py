"""把提取出的字段写成 Excel：所有 PDF 汇总到一张表，一行一个 PDF。"""

from __future__ import annotations

from typing import Dict, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.worksheet import Worksheet

from extractor import BASIC_FIELDS, MONTH_FIELDS, parse_amount

TITLE = "广州市职工生育保险待遇申报受理回执汇总"
SUMMARY_SHEET_TITLE = "汇总"
AMOUNT_FORMAT = "#,##0.00"
DAY_FORMAT = "0"
DEFAULT_FONT = "宋体"
DEFAULT_FONT_SIZE = 11
HEADER_ROW_HEIGHT = 34

_HEADER_FILL = PatternFill("solid", fgColor="DCE6F1")
_THIN = Side(style="thin", color="A6A6A6")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_RIGHT = Alignment(horizontal="right", vertical="center")

_MONTH_KEYS = [name for name, _ in MONTH_FIELDS if name != "合计"]
# 需要保持文本：避免身份证号变科学计数、日期被 Excel 改写
TEXT_FIELDS = {"身份证号码", "受理号(穗好办查询)", "生育/手术时间"}
AMOUNT_FIELDS = {"计发基数", "合计", *_MONTH_KEYS}

# 表头顺序与用户提供的截图一致：基础信息 8 列 + 分月明细 8 列
COLUMN_NAMES: Sequence[str] = [name for name, _ in BASIC_FIELDS] + [name for name, _ in MONTH_FIELDS]

# 数值字段（用于决定单元格类型与格式）
_NUMERIC_FIELDS = AMOUNT_FIELDS | {"假期天数"}

# 列宽（按内容长度给，明细金额列窄一些）
_COLUMN_WIDTHS = {
    "身份证号码": 22,
    "姓名": 10,
    "受理号(穗好办查询)": 22,
    "单位名称": 34,
    "生育/手术时间": 16,
    "计发基数": 13,
    "假期天数": 10,
    "待遇类型": 16,
    "合计": 14,
}
_DEFAULT_MONTH_WIDTH = 16


def cell_value(name: str, raw: str):
    """按字段语义决定写入 Excel 的类型：金额/天数写数字，其余写文本。"""
    text = (raw or "").strip()
    if not text:
        return None
    if name in _NUMERIC_FIELDS:
        number = parse_amount(text)
        if number is not None:
            return int(number) if name == "假期天数" or number.is_integer() else number
    return text


def _apply_cell_format(cell, name: str, value) -> None:
    """按字段语义设置对齐与数字格式。"""
    if isinstance(value, (int, float)):
        cell.alignment = _RIGHT
        cell.number_format = DAY_FORMAT if name == "假期天数" else AMOUNT_FORMAT
    else:
        cell.alignment = _LEFT
        if name in TEXT_FIELDS:
            cell.number_format = "@"  # 文本格式，避免身份证号被转成科学计数


def _write_header(sheet: Worksheet, row: int) -> None:
    """表头：与截图一致，浅蓝底、加粗、居中、带框。"""
    for index, name in enumerate(COLUMN_NAMES, start=1):
        cell = sheet.cell(row=row, column=index, value=name)
        cell.font = Font(name=DEFAULT_FONT, size=DEFAULT_FONT_SIZE, bold=True)
        cell.fill = _HEADER_FILL
        cell.alignment = _CENTER
        cell.border = _BORDER
    sheet.row_dimensions[row].height = HEADER_ROW_HEIGHT


def _write_record(sheet: Worksheet, row: int, fields: Dict[str, str]) -> None:
    """写入一个 PDF 的数据行。"""
    for index, name in enumerate(COLUMN_NAMES, start=1):
        value = cell_value(name, fields.get(name, ""))
        cell = sheet.cell(row=row, column=index)
        # 金额 0 是有效值，不能用 `value or None` 判断
        cell.value = None if value == "" else value
        cell.border = _BORDER
        cell.font = Font(name=DEFAULT_FONT, size=DEFAULT_FONT_SIZE)
        _apply_cell_format(cell, name, value)
    sheet.row_dimensions[row].height = 20


def _apply_table_style_as_default(workbook: Workbook) -> None:
    """把表格样式设成工作簿的默认格式。

    Excel 的"常规"样式作用于所有空白单元格，之后在这些格子里录入内容
    会自动带上同样的边框和字体，不会出现"只有填了值的格子才有框"的割裂感。
    """
    border_id = workbook._borders.add(_BORDER)
    font_id = workbook._fonts.add(Font(name=DEFAULT_FONT, size=DEFAULT_FONT_SIZE))
    # StyleArray 下标固定：fontId, fillId, borderId, numFmtId, protectionId, ...
    workbook._cell_styles[0] = StyleArray([font_id, 0, border_id, 0, 0, 0, 0, 0, 0])
    normal = workbook._named_styles["Normal"]
    normal.border = _BORDER
    normal.font = Font(name=DEFAULT_FONT, size=DEFAULT_FONT_SIZE)


def _setup_columns(sheet: Worksheet) -> None:
    for index, name in enumerate(COLUMN_NAMES, start=1):
        width = _COLUMN_WIDTHS.get(name, _DEFAULT_MONTH_WIDTH)
        sheet.column_dimensions[
            sheet.cell(row=1, column=index).column_letter
        ].width = width


def _setup_print(sheet: Worksheet) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    # 表头冻结 + 自动筛选：多份数据时方便查阅
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(COLUMN_NAMES)).column_letter}1"


def build_workbook(records: Sequence[Dict[str, str]]) -> Workbook:
    """把所有 PDF 的字段汇总到一个工作表：第一行表头，之后一行一个 PDF。

    records 的顺序即写入顺序（调用方按文件顺序传入）。
    """
    workbook = Workbook()
    _apply_table_style_as_default(workbook)
    sheet = workbook.active
    sheet.title = SUMMARY_SHEET_TITLE

    _write_header(sheet, 1)
    for offset, fields in enumerate(records):
        _write_record(sheet, 2 + offset, fields)

    _setup_columns(sheet)
    _setup_print(sheet)
    return workbook
