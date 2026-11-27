"""把提取出的字段写成 Excel：一个 PDF 一个 sheet。"""

from __future__ import annotations

import re
from typing import Dict, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.worksheet import Worksheet

from extractor import BASIC_FIELDS, MONTH_FIELDS, parse_amount

TITLE = "广州市职工生育保险待遇申报受理回执"
MONTH_TABLE_TITLE = "生育津贴待遇分月明细"
AMOUNT_FORMAT = "#,##0.00"
DAY_FORMAT = "0"
DEFAULT_FONT = "宋体"
DEFAULT_FONT_SIZE = 11

_HEADER_FILL = PatternFill("solid", fgColor="DCE6F1")
_LABEL_FILL = PatternFill("solid", fgColor="F2F2F2")
_THIN = Side(style="thin", color="A6A6A6")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_RIGHT = Alignment(horizontal="right", vertical="center")
COLUMNS = 4  # 每行两个字段：标签 | 值 | 标签 | 值

_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
_MONTH_KEYS = [name for name, _ in MONTH_FIELDS if name != "合计"]
# 需要保持文本：避免身份证号变科学计数、日期被 Excel 改写
TEXT_FIELDS = {"身份证号码", "受理号(穗好办查询)", "生育/手术时间"}
AMOUNT_FIELDS = {"计发基数", "合计", *_MONTH_KEYS}


def safe_sheet_name(name: str, used: Sequence[str]) -> str:
    """Excel 表名：去掉非法字符、截到 31 字符、重名加序号。"""
    base = _INVALID_SHEET_CHARS.sub("_", name).strip("'") or "Sheet"
    base = base[:31]
    taken = {item.casefold() for item in used}
    candidate = base
    index = 2
    while candidate.casefold() in taken:
        suffix = f"_{index}"
        candidate = base[: 31 - len(suffix)] + suffix
        index += 1
    return candidate


def cell_value(name: str, raw: str):
    """按字段语义决定写入 Excel 的类型：金额/天数写数字，其余写文本。"""
    text = (raw or "").strip()
    if not text:
        return None
    if name in AMOUNT_FIELDS or name == "假期天数":
        number = parse_amount(text)
        if number is not None:
            return int(number) if name == "假期天数" or number.is_integer() else number
    return text


def _boxed(sheet: Worksheet, row: int, column: int, text: str, *, bold: bool, fill=None,
           size: int = DEFAULT_FONT_SIZE):
    """写一个带框的单元格：空值也照样占位并画框，保证整表是完整表格。"""
    # 不能用 `text or None`：金额 0 是有效值，会被当成空值丢掉。
    value = None if text is None or text == "" else text
    cell = sheet.cell(row=row, column=column, value=value)
    cell.border = _BORDER
    cell.font = Font(name=DEFAULT_FONT, size=size, bold=bold)
    if fill is not None:
        cell.fill = fill
    return cell


def _title_row(sheet: Worksheet, row: int, text: str, *, size: int, height: int, fill=None) -> None:
    """整行合并的区块标题。

    必须先把整框设在每个格子上再 merge_cells：合并后从属格变成 MergedCell，
    再设边框不生效。openpyxl 在合并时会把外边框重建到合并区（`_get_borders`/`format`）。
    """
    for column in range(1, COLUMNS + 1):
        cell = _boxed(sheet, row, column, text if column == 1 else "", bold=True, fill=fill,
                      size=size)
        cell.alignment = _CENTER
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=COLUMNS)
    sheet.row_dimensions[row].height = height


def _label(sheet: Worksheet, row: int, column: int, text: str, *, background=None) -> None:
    cell = _boxed(sheet, row, column, text, bold=True, fill=background or _LABEL_FILL)
    cell.alignment = _LEFT


def _value(sheet: Worksheet, row: int, column: int, name: str, fields: Dict[str, str]) -> None:
    value = cell_value(name, fields.get(name, ""))
    cell = _boxed(sheet, row, column, value, bold=False)
    if isinstance(value, (int, float)):
        cell.alignment = _RIGHT
        cell.number_format = DAY_FORMAT if name == "假期天数" else AMOUNT_FORMAT
    else:
        cell.alignment = _LEFT
        if name in TEXT_FIELDS:
            cell.number_format = "@"


def _write_rows(sheet: Worksheet, start_row: int, names: Sequence[str], fields: Dict[str, str],
                *, background=None) -> int:
    """每行两个字段：A=标签 B=值 C=标签 D=值。返回下一空行行号。"""
    row = start_row
    for pair in range(0, len(names), 2):
        for offset, name in enumerate(names[pair : pair + 2]):
            column = 1 + offset * 2
            _label(sheet, row, column, name, background=background)
            _value(sheet, row, column + 1, name, fields)
        sheet.row_dimensions[row].height = 20
        row += 1
    return row


def write_sheet(sheet: Worksheet, fields: Dict[str, str]) -> int:
    """写一个 sheet，返回最后一行的行号。

    版式：4 列，每行两个字段（标签 | 值 | 标签 | 值）。
    首行是回执标题，不放受理号；所有单元格都有细边框，空值也一样。
    """
    row = 1
    _title_row(sheet, row, TITLE, size=14, height=28)
    row += 1

    row = _write_rows(sheet, row, [name for name, _ in BASIC_FIELDS], fields)

    _title_row(sheet, row, MONTH_TABLE_TITLE, size=12, height=22, fill=_HEADER_FILL)
    row += 1

    row = _write_rows(sheet, row, [name for name, _ in MONTH_FIELDS], fields,
                      background=_HEADER_FILL)

    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 30
    sheet.column_dimensions["C"].width = 26
    sheet.column_dimensions["D"].width = 30
    sheet.sheet_view.showGridLines = False
    # 横向、按宽度缩放到一页：打印和系统预览才不会把右边两列裁掉
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    return row - 1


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


def build_workbook(fields: Dict[str, str], sheet_title: str) -> Workbook:
    """生成只含一个 sheet 的工作簿：一个 PDF 对应一个 Excel 文件。"""
    workbook = Workbook()
    _apply_table_style_as_default(workbook)
    sheet = workbook.active
    sheet.title = safe_sheet_name(sheet_title, ())
    write_sheet(sheet, fields)
    return workbook
