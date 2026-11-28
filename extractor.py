"""从《广州市职工生育保险待遇申报受理回执》PDF 首页提取字段。

两条提取通道，产出统一的 Token 列表后再按标签锚点取值：
1. 文本层：电子生成的 PDF 直接取字符框，快且精确。
2. OCR：扫描件（如本仓库样例）渲染成图后用 RapidOCR 本地离线识别。

取值规则（对应回执版式）：标签在左、值在右同一行；值可换行续写在下一行；
同一行出现多个标签时，值的右边界是右侧下一个标签的左边界。
"""

from __future__ import annotations

import re
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import pypdfium2 as pdfium

PAGE_INDEX = 0
# 扫描件渲染比例：2.5 ≈ 180dpi，180dpi 下 A4 正文小字号 OCR 已稳定。
RENDER_SCALE = 2.5
# 文本层字符数低于该值即视为扫描件，改用 OCR。
MIN_TEXT_LAYER_CHARS = 40
# 单个 OCR 引擎内部的算子线程数。批量时靠多进程并发摊开，单实例留 2 最划算
# （实测：进程 8 + intra 2 ≈ 590ms/份，进程 12 + intra 1 ≈ 542ms/份，
#   后者更快但更吃核；intra 2 在核数少的机器上退化更平滑）。
# 单个 OCR 引擎内部的算子线程数。
# 批量时靠多进程并发摊开，单实例留少量线程即可；但只处理一两个文件时，
# 进程数远小于核数，此时必须让单个实例吃满多核，否则浪费 CPU。
# 实测单份扫描件（A4@180dpi）：1 线程 3.3s / 2 线程 2.2s / 4 线程 1.7s / 8 线程 1.3s。
OCR_INTRA_THREADS = 2
_ocr_intra_threads = OCR_INTRA_THREADS


def set_ocr_parallelism(intra_threads: int) -> None:
    """按批大小调整单引擎线程数。

    线程数在建引擎时固定，改设置必须让已缓存的引擎失效，
    否则「先跑过批量（2 线程）再跑单份」会一直沿用旧线程数。
    """
    global _ocr_intra_threads
    intra_threads = max(1, int(intra_threads))
    if intra_threads == _ocr_intra_threads:
        return
    _ocr_intra_threads = intra_threads
    _engine_local.engine = None  # 丢弃旧引擎，下次按新线程数重建

# 基础信息字段：(Excel 中的字段名, 可匹配的标签写法；均为去标点归一化后的形式)
BASIC_FIELDS: Sequence[Tuple[str, Tuple[str, ...]]] = (
    ("身份证号码", ("身份证号码", "身份证号")),
    ("姓名", ("姓名",)),
    ("受理号(穗好办查询)", ("受理号穗好办查询", "受理号")),
    ("单位名称", ("单位名称",)),
    ("生育/手术时间", ("生育手术时间",)),
    ("计发基数", ("计发基数",)),
    ("假期天数", ("假期天数",)),
    ("待遇类型", ("待遇类型",)),
)

# 分月明细字段（表头列）
MONTH_FIELDS: Sequence[Tuple[str, Tuple[str, ...]]] = (
    ("生育/手术当月", ("生育手术当月",)),
    ("生育/手术第二月", ("生育手术第二月",)),
    ("生育/手术第三月", ("生育手术第三月",)),
    ("生育/手术第四月", ("生育手术第四月",)),
    ("生育/手术第五月", ("生育手术第五月",)),
    ("生育/手术第六月", ("生育手术第六月",)),
    ("生育/手术第七月", ("生育手术第七月",)),
    ("合计", ("合计",)),
)

ALL_FIELDS = BASIC_FIELDS + MONTH_FIELDS

# "合计"只有两个汉字，允许前缀匹配会把温馨提示里的"合计金额……"误判成标签，
# 因此这类短标签要求整词匹配。
EXACT_ONLY = {"合计"}

_ANCHOR_INDEX: List[Tuple[str, str]] = sorted(
    ((key, anchor) for key, anchors in ALL_FIELDS for anchor in anchors),
    key=lambda item: -len(item[1]),
)

_PUNCT = re.compile(r"[\s:：,，。、;；!！?？·…\"'“”‘’()（）\[\]【】<>《》\-—_/\\|]+")


def normalize(text: str) -> str:
    """去掉空白与标点，只留字母数字汉字，用于标签比对。"""
    return _PUNCT.sub("", text)


@dataclass
class Token:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    label: Optional[str] = None

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def height(self) -> float:
        return max(self.y1 - self.y0, 1.0)


class PdfFieldError(Exception):
    """PDF 无法读取或不是目标格式。"""


# --------------------------------------------------------------------------- #
# 取 token
# --------------------------------------------------------------------------- #


def _text_layer_tokens(page) -> List[Token]:
    page_height = page.get_size()[1]
    textpage = page.get_textpage()
    try:
        count = textpage.count_chars()
        if count < MIN_TEXT_LAYER_CHARS:
            return []
        chars = []
        for index in range(count):
            char = textpage.get_text_range(index, 1)
            left, bottom, right, top = textpage.get_charbox(index)
            # pdfium 的 y 轴朝上，统一翻转成"向下为正"，与 OCR 坐标系一致。
            chars.append((char, left, page_height - top, right, page_height - bottom))
    finally:
        textpage.close()

    visible = [item for item in chars if item[0].strip()]
    if not visible:
        return []
    heights = sorted(item[4] - item[2] for item in visible)
    median_height = max(heights[len(heights) // 2], 1.0)

    # 先按"底边对齐"分行：逗号、小数点的字符框很矮且贴基线，用底边比顶边稳。
    rows: List[List[Tuple[str, float, float, float, float]]] = []
    for item in sorted(visible, key=lambda entry: (entry[4], entry[1])):
        if rows and abs(rows[-1][0][4] - item[4]) <= 0.35 * median_height:
            rows[-1].append(item)
        else:
            rows.append([item])

    tokens: List[Token] = []
    for row in rows:
        row.sort(key=lambda entry: entry[1])
        run: List[Tuple[str, float, float, float, float]] = []
        for item in row:
            if run:
                gap = item[1] - run[-1][3]
                # 正常字距远小于半个字高；超过一个词宽才算真正的空白（分栏）。
                if gap > max(1.0, 0.9 * median_height):
                    tokens.append(_merge(run))
                    run = []
            run.append(item)
        if run:
            tokens.append(_merge(run))

    # 同一行内被大间隔切开的碎片，若能落进同一行且不属于任何标签，仍按词序保留，
    # 由上层的取值逻辑按标签边界筛选。
    return [token for token in tokens if token.text]


def _merge(run: Sequence[Tuple[str, float, float, float, float]]) -> Token:
    return Token(
        "".join(item[0] for item in run).strip(),
        min(item[1] for item in run),
        min(item[2] for item in run),
        max(item[3] for item in run),
        max(item[4] for item in run),
    )


_engine_local = threading.local()


def _get_ocr_engine():
    """每个线程一个 OCR 引擎。

    ONNX Runtime 的 InferenceSession 不是多线程安全地并发调用同一个实例的，
    同时一个 session 也只吃一个核。批量处理时按线程隔离引擎，N 个线程即可
    并行 N 路识别（实测 1000 份从 ~24 分钟降到 ~9 分钟）。
    """
    engine = getattr(_engine_local, "engine", None)
    if engine is None:
        from rapidocr_onnxruntime import RapidOCR

        engine = RapidOCR(intra_op_num_threads=_ocr_intra_threads, inter_op_num_threads=1)
        _engine_local.engine = engine
    return engine


def _ocr_tokens(page) -> List[Token]:
    """OCR 返回渲染图上的像素坐标，统一除回 PDF 点坐标，与文本层同一坐标系。"""
    import numpy as np

    image = page.render(scale=RENDER_SCALE).to_pil().convert("RGB")
    array = np.asarray(image)[:, :, ::-1]  # RapidOCR 沿用 OpenCV 的 BGR 约定
    results, _ = _get_ocr_engine()(array)
    tokens: List[Token] = []
    for box, text, _score in results or []:
        text = (text or "").strip()
        if not text:
            continue
        xs = [point[0] / RENDER_SCALE for point in box]
        ys = [point[1] / RENDER_SCALE for point in box]
        tokens.append(Token(text, min(xs), min(ys), max(xs), max(ys)))
    return tokens


# --------------------------------------------------------------------------- #
# 标签切分与取值
# --------------------------------------------------------------------------- #


def _match_label(text: str) -> Optional[Tuple[str, int]]:
    """若 text 以某个标签开头，返回 (字段名, 标签字符结束位置)。

    取最长匹配：`身份证号码` 与 `身份证号` 都可能是锚点，必须选长的那个，
    否则会把"码："当成值。
    """
    best: Optional[Tuple[str, int]] = None
    for key, anchor in _ANCHOR_INDEX:
        prefix = ""
        for index, char in enumerate(text, start=1):
            prefix += char
            if not anchor.startswith(normalize(prefix)):
                break
            if normalize(prefix) != anchor:
                continue
            rest = text[index:]
            # 短标签（如"合计"）必须整词命中：后面要么结束、要么紧跟冒号，
            # 否则会把正文里的"合计金额仅供参考"误判成标签。
            if key in EXACT_ONLY and rest[:1] not in ("", ":", "：", "\u3000", " "):
                break
            if best is None or index > best[1]:
                best = (key, index)
            break
    return best


def _split_label(tokens: Sequence[Token]) -> List[Token]:
    """把 OCR 常见的"标签：值"连体 token 拆成标签 token + 值 token。

    RapidOCR 会把整行文字（含多个标签）识别成一个框，因此要在 token 内部
    逐个定位标签，再按字符比例换算回像素坐标。
    """
    out: List[Token] = []
    for token in tokens:
        segments = _segment(token.text)
        if len(segments) == 1 and segments[0][0] is None:
            out.append(token)
            continue
        width = token.x1 - token.x0
        length = max(len(token.text), 1)
        for label, start, end in segments:
            if end <= start:
                continue
            text = token.text[start:end]
            if label is None and not normalize(text):
                continue
            x0 = token.x0 + width * start / length
            x1 = token.x0 + width * end / length
            out.append(Token(text.strip(" :：\u3000"), x0, token.y0, x1, token.y1, label))
    return out


def _segment(text: str) -> List[Tuple[Optional[str], int, int]]:
    """把一段文字切成 (标签名 | None, 起, 止) 片段。"""
    segments: List[Tuple[Optional[str], int, int]] = []
    index = 0
    value_start = 0
    length = len(text)
    while index < length:
        matched = _match_label(text[index:])
        if matched is None:
            index += 1
            continue
        key, cut = matched
        if index > value_start:
            segments.append((None, value_start, index))
        segments.append((key, index, index + cut))
        index += cut
        value_start = index
        while index < length and text[index] in " :：,，、）)\u3000":
            index += 1
        value_start = index
    if value_start < length:
        segments.append((None, value_start, length))
    return segments


def _cluster_lines(tokens: Sequence[Token]) -> List[List[Token]]:
    if not tokens:
        return []
    heights = sorted(token.height for token in tokens)
    median_height = heights[len(heights) // 2]
    tolerance = max(4.0, 0.55 * median_height)

    ordered = sorted(tokens, key=lambda token: token.yc)
    lines: List[List[Token]] = [[ordered[0]]]
    reference = ordered[0].yc
    for token in ordered[1:]:
        if token.yc - reference > tolerance:
            lines.append([token])
            reference = token.yc
        else:
            lines[-1].append(token)
    for line in lines:
        line.sort(key=lambda token: token.x0)
    return lines


def _clean_value(text: str) -> str:
    """去掉空白但保留标点：千分位逗号、"年月日"要原样拼回去。"""
    return re.sub(r"[\s\u3000]+", "", text)


# 值里出现这些内容说明串到别的区块了，直接丢弃。
_STOP_WORDS = ("温馨提示", "穗好办APP", "扫描评价")


def _read_order(tokens: Sequence[Token]) -> List[List[Token]]:
    """按行分组再按 x 排序，保证多行值（如折行的单位名称）拼接顺序正确。"""
    ordered = sorted(tokens, key=lambda token: token.y0)
    rows: List[List[Token]] = []
    for token in ordered:
        if rows:
            row = rows[-1]
            anchor = row[0]
            tolerance = 0.5 * min(anchor.height, token.height)
            if abs(token.yc - anchor.yc) <= tolerance:
                row.append(token)
                continue
        rows.append([token])
    for row in rows:
        row.sort(key=lambda token: token.x0)
    return rows


def _tokens_to_value(tokens: Sequence[Token]) -> str:
    parts: List[str] = []
    previous: Optional[Token] = None
    for row in _read_order(tokens):
        for token in row:
            text = _clean_value(token.text)
            if not text or not normalize(text):
                continue
            if any(word in text for word in _STOP_WORDS):
                return "".join(parts)
            if token.label:
                continue
            # 同一行内两个 ASCII 片段有明显间隙时补空格（如 "SYJTWB 11202"），
            # 相邻字符（含被拆出的 ","）直接拼接。
            if (
                previous is not None
                and abs(previous.yc - token.yc) <= 0.5 * token.height
                and previous.text[-1:].isascii()
                and previous.text[-1:].isalnum()
                and text[0].isascii()
                and text[0].isalnum()
                and token.x0 - previous.x1 > 0.35 * token.height
            ):
                parts.append(" ")
            parts.append(text)
            previous = token
    return "".join(parts).strip(":：,，。、;；")


def _fields_from_tokens(tokens: Sequence[Token], page_width: float) -> Dict[str, str]:
    expanded = _split_label(tokens)
    lines = _cluster_lines(expanded)
    heights = sorted(token.height for token in expanded) or [10.0]
    median_height = max(heights[len(heights) // 2], 6.0)
    values: Dict[str, str] = {}

    for index, line in enumerate(lines):
        labels = [token for token in line if token.label]
        for position, label in enumerate(labels):
            if label.label in values:
                continue
            right_edge = (
                labels[position + 1].x0
                if position + 1 < len(labels)
                else page_width + 1.0
            )
            zone_start = label.x1 - 0.01 * page_width
            picked = [
                token
                for token in line
                if not token.label and zone_start <= token.x0 < right_edge
            ]

            if not picked:
                last_in_line = position + 1 == len(labels)
                if last_in_line and index + 1 < len(lines):
                    picked = _continuation(
                        lines[index + 1], label, zone_start, page_width, median_height,
                        allow_label_column=False,
                    )
                if not picked and index + 1 < len(lines):
                    picked = _continuation(
                        lines[index + 1], label, zone_start, page_width, median_height,
                        allow_label_column=True,
                    )
            else:
                picked += _wrapped_value(lines, index, picked, right_edge, median_height)

            values[label.label] = _tokens_to_value(picked)

    return {key: values.get(key, "") for key, _ in ALL_FIELDS}


def _is_section_title(line: Sequence[Token], page_width: float, median_height: float) -> bool:
    """单 token 且水平居中 = 区块标题（如"待遇发放账户信息"），不是字段值。"""
    if len(line) != 1:
        return False
    token = line[0]
    if token.height > 1.6 * median_height:
        return False
    center = (token.x0 + token.x1) / 2
    return abs(center - page_width / 2) <= 0.18 * page_width


def _wrapped_value(
    lines: Sequence[Sequence[Token]],
    index: int,
    picked: Sequence[Token],
    right_edge: float,
    median_height: float,
) -> List[Token]:
    """值在标签行末被截断、续写到下一行时（如"单位名称"折行），把续行并入。

    只接受缩进与首行值起点基本一致、且不含任何标签的行，避免串行。
    """
    tolerance = max(6.0, 0.02 * right_edge)
    value_x0 = min(token.x0 for token in picked)
    extra: List[Token] = []
    for line in lines[index + 1 : index + 3]:
        if any(token.label for token in line):
            break
        gap = min(token.y0 for token in line) - max(token.y1 for token in picked)
        if gap > 1.6 * median_height:
            break
        body = [token for token in line if value_x0 - tolerance <= token.x0 < right_edge]
        if not body or abs(body[0].x0 - value_x0) > tolerance:
            break
        extra.extend(body)
        if body[-1].x1 < right_edge - tolerance:
            break
    return extra


def _continuation(
    line: Sequence[Token],
    label: Token,
    zone_start: float,
    page_width: float,
    median_height: float,
    allow_label_column: bool,
) -> List[Token]:
    """标签行没取到值时，从下一行按缩进续取值（如"单位名称"折行）。"""
    if any(token.label for token in line):
        return []
    if min(token.y0 for token in line) - label.y1 > 1.6 * median_height:
        return []
    if _is_section_title(line, page_width, median_height):
        return []
    start = label.x0 - 0.01 * page_width if allow_label_column else zone_start
    return [token for token in line if start <= token.x0 < page_width + 1.0]


# --------------------------------------------------------------------------- #
# 值规范化
# --------------------------------------------------------------------------- #

_NUMBER = re.compile(r"^-?\d+(?:\.\d+)?$")


def parse_amount(text: str) -> Optional[float]:
    """把 "1,234.50 元"/"¥1234" 之类转成数字；不是金额则返回 None。"""
    cleaned = re.sub(r"[\s\u3000,，¥￥元圆]", "", text or "")
    if _NUMBER.match(cleaned):
        return float(cleaned)
    return None


def _normalize_values(raw: Dict[str, str]) -> Dict[str, str]:
    out = dict(raw)

    id_number = re.sub(r"[^0-9Xx]", "", raw.get("身份证号码", "")).upper()
    out["身份证号码"] = id_number

    acceptance = re.search(r"[A-Za-z0-9]{8,}", raw.get("受理号(穗好办查询)", ""))
    if acceptance:
        out["受理号(穗好办查询)"] = acceptance.group(0)

    days = re.search(r"\d+(?:\.\d+)?", raw.get("假期天数", ""))
    if days:
        out["假期天数"] = days.group(0)

    return out


# --------------------------------------------------------------------------- #
# 对外接口
# --------------------------------------------------------------------------- #


def extract_fields(pdf_path: str | Path, prefer_text: bool = False) -> Dict[str, str]:
    """提取单个 PDF 首页的字段，返回 {字段名: 值}；缺失字段为空串。

    `prefer_text=True` 表示调用方已确认有文本层，跳过 OCR 兜底。
    """
    path = Path(pdf_path)
    try:
        document = pdfium.PdfDocument(str(path))
    except Exception as exc:  # noqa: BLE001 - pdfium 抛的异常类型不稳定
        raise PdfFieldError(f"无法读取 PDF：{path.name}") from exc
    try:
        if len(document) == 0:
            raise PdfFieldError(f"PDF 没有页面：{path.name}")
        page = document[PAGE_INDEX]
        try:
            tokens = _text_layer_tokens(page)
        except Exception:  # noqa: BLE001 - 各版本 pdfium 文本接口不一，退回 OCR
            tokens = []
        if len(tokens) < 5 and not prefer_text:
            tokens = _ocr_tokens(page)
        page_width = page.get_size()[0]
    finally:
        document.close()

    if not tokens:
        raise PdfFieldError(f"未识别到任何文字：{path.name}")
    return _normalize_values(_fields_from_tokens(tokens, page_width))


def has_text_layer(pdf_path: str | Path) -> bool:
    """PDF 首页是否带可用的文本层 —— 这类文件不用 OCR，很快。

    批量处理时先在主线程分流，文本层文件直接串行处理，
    把 OCR 线程池留给真正需要识别的扫描件。
    """
    try:
        document = pdfium.PdfDocument(str(pdf_path))
    except Exception:  # noqa: BLE001
        return False
    try:
        return bool(_text_layer_tokens(document[PAGE_INDEX]))
    except Exception:  # noqa: BLE001
        return False
    finally:
        document.close()
