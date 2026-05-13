"""
Excel 格式解析模块 — 基于 openpyxl。

解析 Excel 的格式信息（样式、合并、列宽行高等），
用于生成 POI Java 代码来重建相同格式的 Excel。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Font, Fill, Border, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from copy import copy


# ---------- 格式数据模型 ----------

@dataclass
class StyleInfo:
    """单元格样式定义（去重后的唯一样式）"""
    style_id: int
    font_name: str = "Arial"
    font_size: int = 11
    font_bold: bool = False
    font_italic: bool = False
    font_underline: bool = False
    font_color: str = "000000"          # RGB hex
    fill_fg_color: str | None = None     # 背景色 RGB
    fill_pattern: str = "solid"
    border_top: str = "none"
    border_bottom: str = "none"
    border_left: str = "none"
    border_right: str = "none"
    h_align: str = "left"
    v_align: str = "center"
    wrap_text: bool = False
    data_format: str = ""                # 数字格式，如 "yyyy-mm-dd"


@dataclass
class MergeInfo:
    """合并单元格区域"""
    start_row: int
    end_row: int
    start_col: int
    end_col: int
    start_col_letter: str = ""
    end_col_letter: str = ""


@dataclass
class CellFormat:
    """单个单元格的格式信息"""
    row: int        # 0-based
    col: int        # 0-based
    style_id: int   # 引用 StyleInfo.style_id
    value: Any = None  # 模板中的示例值


@dataclass
class DocFormat:
    """整个文档的格式信息"""
    sheet_name: str
    max_col: int
    max_row: int
    col_widths: dict[int, float]           # 0-based col -> width
    row_heights: dict[int, float]          # 0-based row -> height
    merges: list[MergeInfo] = field(default_factory=list)
    cells: list[CellFormat] = field(default_factory=list)
    styles: list[StyleInfo] = field(default_factory=list)


# ---------- 样式序列化 ----------

def _color_to_hex(color_obj) -> str:
    """openpyxl color → RRGGBB hex"""
    if color_obj is None:
        return "000000"
    # 尝试 rgb 属性
    if hasattr(color_obj, 'rgb') and color_obj.rgb:
        rgb = str(color_obj.rgb)
        if rgb and len(rgb) == 8:
            return rgb[2:]
        if rgb and len(rgb) == 6:
            return rgb
    # 尝试 value 属性（某些 openpyxl 版本）
    if hasattr(color_obj, 'value') and color_obj.value:
        v = str(color_obj.value)
        if len(v) == 8:
            return v[2:]
        if len(v) == 6:
            return v
    # theme 颜色
    if hasattr(color_obj, 'theme') and color_obj.theme is not None:
        theme_map = {0: "FFFFFF", 1: "000000", 2: "44546A", 3: "5B9BD5", 4: "ED7D31"}
        return theme_map.get(color_obj.theme, "000000")
    # 尝试直接转字符串
    try:
        s = str(color_obj)
        if s and len(s) >= 6 and s not in ("00000000",):
            return s[-6:] if len(s) > 6 else s
    except Exception:
        pass
    return "000000"


def _color_to_poi(color_obj) -> str:
    """openpyxl color → POI IndexedColors 名称（优先用 hex）"""
    hex_color = _color_to_hex(color_obj)
    # 常见颜色映射
    known = {
        "000000": "BLACK", "FFFFFF": "WHITE", "FF0000": "RED",
        "0000FF": "BLUE", "00FF00": "GREEN", "FFFF00": "YELLOW",
        "808080": "GREY_50_PERCENT", "C0C0C0": "GREY_25_PERCENT",
        "44546A": "GREY_80_PERCENT", "5B9BD5": "LIGHT_BLUE",
        "ED7D31": "ORANGE", "FFC000": "GOLD", "4472C4": "BLUE_GREY",
        "70AD47": "GREEN", "A5A5A5": "GREY_50_PERCENT",
        "FF6600": "ORANGE", "996633": "BROWN",
        "003366": "DARK_BLUE", "339966": "SEA_GREEN",
    }
    return known.get(hex_color, f'new byte[]{{(byte)0x{hex_color[0:2]},(byte)0x{hex_color[2:4]},(byte)0x{hex_color[4:6]}}}')


def _extract_style(cell: Cell) -> dict:
    """从 openpyxl Cell 提取样式字典"""
    font = cell.font
    fill = cell.fill
    border = cell.border
    alignment = cell.alignment

    return {
        "font_name": font.name or "Arial",
        "font_size": int(font.size or 11),
        "font_bold": bool(font.bold),
        "font_italic": bool(font.italic),
        "font_underline": bool(font.underline),
        "font_color": _color_to_hex(font.color),
        "fill_fg_color": _color_to_hex(fill.fgColor) if isinstance(fill, PatternFill) and fill.fgColor else None,
        "fill_pattern": fill.patternType if fill.patternType else "none",
        "border_top": str(border.top.style) if border.top else "none",
        "border_bottom": str(border.bottom.style) if border.bottom else "none",
        "border_left": str(border.left.style) if border.left else "none",
        "border_right": str(border.right.style) if border.right else "none",
        "h_align": str(alignment.horizontal) if alignment and alignment.horizontal else "left",
        "v_align": str(alignment.vertical) if alignment and alignment.vertical else "center",
        "wrap_text": bool(alignment.wrap_text) if alignment else False,
        "data_format": str(cell.number_format) if cell.number_format else "",
    }


def _style_key(d: dict) -> tuple:
    """样式字典 → 可哈希的 key（用于去重）"""
    return tuple(d[k] for k in sorted(d))


# ---------- 格式解析 ----------

def parse_format(file_path: str, data_start_row: int = 1) -> DocFormat:
    """解析 Excel 文件的格式信息

    Args:
        file_path:      xlsx 文件路径
        data_start_row: 数据起始行 (1-based)，此行及之后为数据区

    Returns:
        DocFormat: 格式信息
    """
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    sheet_name = ws.title
    max_col = ws.max_column or 0
    max_row = ws.max_row or 0

    # 列宽
    col_widths: dict[int, float] = {}
    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        w = ws.column_dimensions.get(letter)
        if w and w.width:
            col_widths[col_idx - 1] = w.width

    # 行高
    row_heights: dict[int, float] = {}
    for row_idx in range(1, max_row + 1):
        h = ws.row_dimensions.get(row_idx)
        if h and h.height:
            row_heights[row_idx - 1] = h.height

    # 合并区域
    merges: list[MergeInfo] = []
    for mr in ws.merged_cells.ranges:
        merges.append(MergeInfo(
            start_row=mr.min_row - 1,  # 0-based
            end_row=mr.max_row - 1,
            start_col=mr.min_col - 1,
            end_col=mr.max_col - 1,
            start_col_letter=get_column_letter(mr.min_col),
            end_col_letter=get_column_letter(mr.max_col),
        ))

    # 构建合并查找表
    merge_lookup: dict[tuple[int, int], tuple[int, int]] = {}
    for m in merges:
        for r in range(m.start_row, m.end_row + 1):
            for c in range(m.start_col, m.end_col + 1):
                merge_lookup[(r, c)] = (m.start_row, m.start_col)

    # 收集所有唯一样式
    style_map: dict[tuple, int] = {}  # key → style_id
    style_list: list[StyleInfo] = []

    def _get_or_create_style(d: dict) -> int:
        key = _style_key(d)
        if key in style_map:
            return style_map[key]
        sid = len(style_list)
        style_map[key] = sid
        style_list.append(StyleInfo(style_id=sid, **d))
        return sid

    # 遍历所有行，收集格式
    cells: list[CellFormat] = []
    for row_idx in range(1, max_row + 1):
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            style_dict = _extract_style(cell)
            sid = _get_or_create_style(style_dict)

            # 值处理：合并单元格取左上角
            val = cell.value
            if val is None:
                top = merge_lookup.get((row_idx - 1, col_idx - 1))
                if top:
                    top_cell = ws.cell(row=top[0] + 1, column=top[1] + 1)
                    val = top_cell.value

            cells.append(CellFormat(
                row=row_idx - 1,
                col=col_idx - 1,
                style_id=sid,
                value=val,
            ))

    wb.close()

    return DocFormat(
        sheet_name=sheet_name,
        max_col=max_col,
        max_row=max_row,
        col_widths=col_widths,
        row_heights=row_heights,
        merges=merges,
        cells=cells,
        styles=style_list,
    )
