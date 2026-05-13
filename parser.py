"""
Excel 解析模块 — 基于 openpyxl。

解析任意格式的 xlsx/xlsm 文件，提取：
- 所有 Sheet 的名称和数据
- 合并单元格区域
- 每列的数据类型推测
- 前 N 行预览数据
- 智能表头检测
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils import get_column_letter
from datetime import datetime, time


# ---------- 数据模型 ----------

@dataclass
class MergeRegion:
    """合并单元格区域"""
    start_row: int      # 1-based
    end_row: int
    start_col: int      # 1-based
    end_col: int
    start_col_letter: str = ""
    end_col_letter: str = ""


@dataclass
class ColumnInfo:
    """列信息"""
    col_index: int           # 0-based
    col_letter: str          # "A", "B", ...
    header_text: str         # 推测的表头文本
    sample_values: list[Any] = field(default_factory=list)
    java_type: str = "String"   # 推测的 Java 类型


@dataclass
class SheetResult:
    """单个 Sheet 的解析结果"""
    name: str
    total_rows: int
    total_cols: int
    merge_regions: list[MergeRegion] = field(default_factory=list)
    columns: list[ColumnInfo] = field(default_factory=list)
    preview_data: list[list[Any]] = field(default_factory=list)  # 前20行数据


@dataclass
class HeaderDetectResult:
    """智能表头检测结果"""
    header_row: int         # 表头起始行 (1-based)
    header_end_row: int     # 表头结束行 (1-based)，多行表头时有意义
    data_start_row: int     # 数据起始行 (1-based)
    is_multi_row: bool      # 是否多行表头
    confidence: str         # "high" | "medium" | "low"


# ---------- 类型推测 ----------

def _guess_java_type(cell: Cell) -> str:
    """根据单元格值和类型推测 Java 类型"""
    if cell.value is None:
        return "String"

    if cell.is_date:
        return "Date"

    t = cell.data_type
    if t == 'n':
        val = cell.value
        # 整数还是小数
        if isinstance(val, float) and val == int(val):
            return "Integer"
        if isinstance(val, (int, float)):
            return "BigDecimal"   # 财务场景保守用 BigDecimal
    elif t == 's':
        return "String"
    elif t == 'b':
        return "Boolean"
    elif t == 'd':
        return "Date"

    return "String"


def _java_type_of_column(sample_values: list[Any]) -> str:
    """根据多个样本值推测列的最合适 Java 类型

    规则：
    - 只要有一个日期 → Date
    - 有小数 → BigDecimal
    - 全是整数 → Integer
    - 全是字符串 → String
    """
    types = []
    for v in sample_values:
        if v is None:
            continue
        if isinstance(v, datetime):
            types.append("Date")
        elif isinstance(v, time):
            types.append("String")
        elif isinstance(v, bool):
            types.append("Boolean")
        elif isinstance(v, float):
            if v == int(v):
                types.append("Integer")
            else:
                types.append("BigDecimal")
        elif isinstance(v, int):
            types.append("Integer")
        elif isinstance(v, str):
            # 尝试判断是否为纯数字字符串
            types.append("String")

    if not types:
        return "String"

    # 优先级: Date > BigDecimal > Integer > Boolean > String
    if "Date" in types:
        return "Date"
    if "BigDecimal" in types:
        return "BigDecimal"
    if "Integer" in types:
        return "Integer"
    if "Boolean" in types:
        return "Boolean"

    return "String"


# ---------- 智能表头检测 ----------

def detect_header(ws: Worksheet, merge_lookup: dict) -> HeaderDetectResult:
    """启发式检测表头行和数据起始行

    规则：
    1. 全行有值的格子数 <= 1（且是合并单元格）→ 标题行，跳过
    2. 有值列数突然明显增多 → 表头起始
    3. 表头区域有纵向合并单元格 → 多行表头
    4. 数据起始 = 表头最后一行 + 1

    Args:
        ws:             openpyxl Worksheet
        merge_lookup:   {(row, col) -> (top_row, top_col)}

    Returns:
        HeaderDetectResult
    """
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0

    if max_row < 2 or max_col < 1:
        return HeaderDetectResult(1, 1, 2, False, "low")

    # 统计每行有值的独立列数（合并区域只算一次）
    row_stats: list[dict] = []
    for r in range(1, max_row + 1):
        seen_merge_roots: set[tuple] = set()
        non_empty = 0
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is not None:
                # 检查是否是合并区域的非左上角
                top = merge_lookup.get((r, c))
                if top and top != (r, c):
                    if top not in seen_merge_roots:
                        seen_merge_roots.add(top)
                        non_empty += 1
                else:
                    non_empty += 1
        row_stats.append({"row": r, "non_empty": non_empty})

    if not row_stats:
        return HeaderDetectResult(1, 1, 2, False, "low")

    # 规则1+2: 找非空列数的跳变点
    # 遍历行，找到 non_empty 首次 >= ceil(max_col * 0.3) 且 >= 2 的行
    threshold = max(2, int(max_col * 0.3 + 0.5))

    header_row = 1
    prev_count = 0
    for stat in row_stats:
        if stat["non_empty"] >= threshold and stat["non_empty"] >= prev_count * 1.5:
            header_row = stat["row"]
            break
        prev_count = stat["non_empty"]

    # 规则3: 检查表头是否多行（依赖纵向合并单元格）
    # 纵向合并：起始行 <= header_row 且结束行 > header_row
    header_end_row = header_row
    is_multi_row = False

    for (mr, mc), (tr, tc) in merge_lookup.items():
        # tr 是合并区域的起始行, mr 是当前行
        if tr <= header_row and mr > header_row:
            is_multi_row = True
            header_end_row = max(header_end_row, mr)

    # 也检查合并区域起始点在 header_row 处
    if not is_multi_row:
        for (mr, mc), (tr, tc) in merge_lookup.items():
            if tr == header_row and mr > tr:
                is_multi_row = True
                header_end_row = max(header_end_row, mr)

    data_start_row = header_end_row + 1

    # 置信度
    if is_multi_row:
        confidence = "high"
    elif header_row == 1:
        confidence = "low"
    else:
        confidence = "medium"

    return HeaderDetectResult(
        header_row=header_row,
        header_end_row=header_end_row,
        data_start_row=data_start_row,
        is_multi_row=is_multi_row,
        confidence=confidence,
    )


# ---------- 主解析入口 ----------

def parse_excel(file_path: str, header_row: int = 1, data_start_row: int = 2,
                preview_limit: int = 20, auto_detect: bool = True) -> tuple[list[SheetResult], HeaderDetectResult | None]:
    """解析 Excel 文件，返回所有 Sheet 的结构化数据

    Args:
        file_path:      xlsx/xlsm 文件路径
        header_row:     表头所在行号 (1-based)，auto_detect=False 时生效
        data_start_row: 数据起始行号 (1-based)，auto_detect=False 时生效
        preview_limit:  预览数据行数上限
        auto_detect:    是否自动检测表头和数据起始行（默认 True）

    Returns:
        (sheets, header_detect) — sheets 列表 + 智能检测结果
    """
    wb = load_workbook(file_path, data_only=True, read_only=False)
    results: list[SheetResult] = []
    first_detect: HeaderDetectResult | None = None

    for sheet_name in wb.sheetnames:
        ws: Worksheet = wb[sheet_name]

        # 行列范围
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0
        col_range = range(1, max_col + 1)

        # 收集合并单元格区域
        merge_regions = []
        for merged_range in ws.merged_cells.ranges:
            mr = MergeRegion(
                start_row=merged_range.min_row,
                end_row=merged_range.max_row,
                start_col=merged_range.min_col,
                end_col=merged_range.max_col,
                start_col_letter=get_column_letter(merged_range.min_col),
                end_col_letter=get_column_letter(merged_range.max_col),
            )
            merge_regions.append(mr)

        # 构建合并单元格查找表：{ (row, col) -> 左上角坐标 }
        merge_lookup: dict[tuple[int, int], tuple[int, int]] = {}
        for mr in merge_regions:
            for r in range(mr.start_row, mr.end_row + 1):
                for c in range(mr.start_col, mr.end_col + 1):
                    merge_lookup[(r, c)] = (mr.start_row, mr.start_col)

        # ---- 自动检测表头 ----
        hdr_detect = None
        is_multi_row = False
        header_end_row = header_row
        if auto_detect:
            hdr_detect = detect_header(ws, merge_lookup)
            header_row = hdr_detect.header_row
            header_end_row = hdr_detect.header_end_row
            data_start_row = hdr_detect.data_start_row
            is_multi_row = hdr_detect.is_multi_row
            if first_detect is None:
                first_detect = hdr_detect

        # 解析表头 — 多行时取最下层非空值
        columns: list[ColumnInfo] = []
        for col_idx in col_range:
            col_letter = get_column_letter(col_idx)

            # 多行表头：先取最后一行（子表头），空则回退到第一行
            if is_multi_row:
                cell = ws.cell(row=header_end_row, column=col_idx)
                header_value = _get_cell_value(cell, merge_lookup, ws)
                if not header_value or str(header_value).strip() == "":
                    cell = ws.cell(row=header_row, column=col_idx)
                    header_value = _get_cell_value(cell, merge_lookup, ws)
            else:
                cell = ws.cell(row=header_row, column=col_idx)
                header_value = _get_cell_value(cell, merge_lookup, ws)

            col = ColumnInfo(
                col_index=col_idx - 1,   # 输出 0-based
                col_letter=col_letter,
                header_text=str(header_value) if header_value is not None else "",
            )
            columns.append(col)

        # 收集样本值（前 preview_limit 行）
        sample_data: dict[int, list[Any]] = {c: [] for c in col_range}
        preview_data: list[list[Any]] = []

        data_count = 0
        for row_idx in range(data_start_row, max_row + 1):
            if data_count >= preview_limit:
                break

            row_values = []
            is_empty_row = True

            for col_idx in col_range:
                cell = ws.cell(row=row_idx, column=col_idx)
                val = _get_cell_value(cell, merge_lookup, ws)
                row_values.append(val)

                if val is not None and str(val).strip() != "":
                    is_empty_row = False
                    sample_data[col_idx].append(val)

            if not is_empty_row:
                preview_data.append(row_values)
                data_count += 1

        # 推测每列的 Java 类型
        for col_info in columns:
            ci = col_info.col_index + 1  # 转回 1-based
            samples = sample_data.get(ci, [])
            col_info.sample_values = samples
            col_info.java_type = _java_type_of_column(samples)

        result = SheetResult(
            name=sheet_name,
            total_rows=max_row,
            total_cols=max_col,
            merge_regions=merge_regions,
            columns=columns,
            preview_data=preview_data,
        )
        results.append(result)

    wb.close()
    return results, first_detect


def _get_cell_value(cell: Cell, merge_lookup: dict, ws: Worksheet) -> Any:
    """获取单元格值，自动处理合并单元格

    对于合并区域内的非左上角格子，返回左上角的值；
    对于数据行中无法解析的合并区域，返回标记字符串。
    """
    # 先直接取值
    val = cell.value
    if val is not None:
        return val

    # 为 None 时，检查是否在合并区域内
    top = merge_lookup.get((cell.row, cell.column))
    if top:
        # 找左上角格子的实际值
        top_cell = ws.cell(row=top[0], column=top[1])
        if top_cell.value is not None:
            return top_cell.value
        # 如果左上角也没有值（极端情况），返回标记
        return f"[MERGED: ({top[0]},{top[1]})]"

    return None
