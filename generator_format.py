"""
Java 代码生成模块（格式模式）。

接收解析后的格式信息，使用 Jinja2 模板生成 POI 代码：
- XxxTemplate.java — 带样式的 Excel 生成器（含合并单元格、列宽、样式等）
- XxxData.java    — 数据 DTO 类（用户传入 List<XxxData> 填充数据）
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from collections import defaultdict
from jinja2 import Environment, FileSystemLoader

from parser_format import DocFormat, CellFormat, StyleInfo, MergeInfo, _color_to_poi


def _col_letter(idx: int) -> str:
    """0-based → Excel 列字母（支持 AA, AB...）"""
    result = ""
    n = idx
    while n >= 0:
        result = chr(ord('A') + n % 26) + result
        n = n // 26 - 1
    return result


def _to_getter(field_name: str) -> str:
    if not field_name:
        return "getField"
    return "get" + field_name[0].upper() + field_name[1:]


def _to_setter(field_name: str) -> str:
    if not field_name:
        return "setField"
    return "set" + field_name[0].upper() + field_name[1:]


def _get_field_name(col_idx: int, field_names: list[str] | None) -> str:
    """获取字段名：优先用用户自定义"""
    if field_names and col_idx < len(field_names) and field_names[col_idx]:
        return field_names[col_idx]
    return f"col{col_idx}"


class FormatCodeGenerator:
    """格式 → POI 代码生成器"""

    def __init__(self, template_dir: str = None):
        if template_dir is None:
            template_dir = str(Path(__file__).parent / "templates")
        self.env = Environment(
            loader=FileSystemLoader(template_dir),
            trim_blocks=True,
            lstrip_blocks=True,
        )

    def generate_dto(self, doc, *,
                     class_name="ExcelTemplate",
                     package_name="com.example.dto",
                     field_names=None,
                     col_types=None):
        """生成数据 DTO 类"""
        if col_types is None:
            col_types = {}

        # 收集需要的 import
        need_bd = any(col_types.get(c, "String") == "BigDecimal" for c in range(doc.max_col))
        need_date = any(col_types.get(c, "String") == "Date" for c in range(doc.max_col))

        lines = ["package %s;" % package_name, ""]
        if need_bd:
            lines.append("import java.math.BigDecimal;")
        if need_date:
            lines.append("import java.util.Date;")
        if need_bd or need_date:
            lines.append("")

        lines.append("/**")
        lines.append(" * %sData — 数据对象" % class_name)
        lines.append(" * 由 Excel 模板自动生成，对应 Sheet: %s" % doc.sheet_name)
        lines.append(" *")
        lines.append(" * @author excel-to-java-util")
        lines.append(" * @date %s" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        lines.append(" */")
        lines.append("public class %sData {" % class_name)

        for c in range(doc.max_col):
            fname = field_names[c] if field_names and c < len(field_names) and field_names[c] else f"col{c}"
            jtype = col_types.get(c, "String")
            lines.append("    private %s %s;" % (jtype, fname))

        lines.append("")
        lines.append("    public %sData() {}" % class_name)
        lines.append("")

        for c in range(doc.max_col):
            fname = field_names[c] if field_names and c < len(field_names) and field_names[c] else f"col{c}"
            getter = _to_getter(fname)
            setter = _to_setter(fname)
            jtype = col_types.get(c, "String")
            lines.append("    public %s %s() {" % (jtype, getter))
            lines.append("        return %s;" % fname)
            lines.append("    }")
            lines.append("    public void %s(%s %s) {" % (setter, jtype, fname))
            lines.append("        this.%s = %s;" % (fname, fname))
            lines.append("    }")
            lines.append("")

        lines.append("}")
        return "\n".join(lines)

    def generate_template(self, doc: DocFormat, *,
                          class_name: str = "ExcelTemplate",
                          data_class: str = "ExcelTemplateData",
                          package_name: str = "com.example.export",
                          template_rows: int = 1,
                          field_names: list[str] | None = None,
                          ) -> str:
        """生成 POI 模板类"""
        # 列宽
        col_widths = doc.col_widths
        width_units = {}
        col_letters = {}
        for c in range(doc.max_col):
            col_letters[c] = _col_letter(c)
            pt = col_widths.get(c, 8.5)
            width_units[c] = int(pt * 256)  # POI 列宽单位

        # 行高
        row_heights = doc.row_heights

        # 样式 — 附加颜色 POI 名
        styles_data = []
        for s in doc.styles:
            d = {
                "style_id": s.style_id,
                "font_name": s.font_name,
                "font_size": s.font_size,
                "font_bold": s.font_bold,
                "font_italic": s.font_italic,
                "font_underline": s.font_underline,
                "font_color": s.font_color,
                "font_color_poi": _color_to_poi_format(s.font_color),
                "fill_fg_color": s.fill_fg_color,
                "fill_color_poi": _color_to_poi_format(s.fill_fg_color) if s.fill_fg_color else "",
                "fill_pattern": s.fill_pattern,
                "border_top": s.border_top,
                "border_bottom": s.border_bottom,
                "border_left": s.border_left,
                "border_right": s.border_right,
                "h_align": s.h_align if s.h_align == "center" else "left",
                "v_align": s.v_align,
                "wrap_text": s.wrap_text,
                "data_format": s.data_format,
            }
            styles_data.append(d)

        # 分组：模板行 cells + 数据行 cells
        template_cells_grouped = defaultdict(list)
        data_cells_grouped = defaultdict(list)

        for cell in doc.cells:
            if cell.row < template_rows:
                template_cells_grouped[cell.row].append(cell)
            else:
                data_cells_grouped[cell.row].append(cell)

        # 模板行数据
        template_cells_list = []
        for r in sorted(template_cells_grouped):
            cells = template_cells_grouped[r]
            template_cells_list.append({
                "row": r,
                "cells": [
                    {"col": c.col, "style_id": c.style_id, "value": c.value,
                     "value_str": _java_escape(str(c.value)) if c.value is not None else ""}
                    for c in cells
                ],
            })

        # 合并区域
        merges_data = []
        for m in doc.merges:
            merges_data.append({
                "start_row": m.start_row,
                "end_row": m.end_row,
                "start_col": m.start_col,
                "end_col": m.end_col,
            })

        # 数据字段（从数据区样式推断）
        data_fields = []
        first_data_row = min(data_cells_grouped) if data_cells_grouped else template_rows
        for cell in data_cells_grouped.get(first_data_row, []):
            fname = _get_field_name(cell.col, field_names)
            data_fields.append({
                "col_index": cell.col,
                "style_id": cell.style_id,
                "field_name": fname,
                "getter": _to_getter(fname),
                "java_type": get_style_java_type(doc.styles, cell.style_id),
            })

        if not data_fields:
            for c in range(doc.max_col):
                sid = 0
                for cell in template_cells_grouped.get(0, []):
                    if cell.col == c:
                        sid = cell.style_id
                        break
                fname = _get_field_name(c, field_names)
                data_fields.append({
                    "col_index": c,
                    "style_id": sid,
                    "field_name": fname,
                    "getter": _to_getter(fname),
                    "java_type": get_style_java_type(doc.styles, sid),
                })

        template = self.env.get_template("template_util.java.j2")
        return template.render(
            package_name=package_name,
            class_name=class_name,
            data_class=data_class,
            sheet_name=doc.sheet_name,
            max_col=doc.max_col,
            template_rows=template_rows,
            col_widths=col_widths,
            width_units=width_units,
            col_letters=col_letters,
            row_heights=row_heights,
            data_row_heights={},
            styles=styles_data,
            template_cells=template_cells_list,
            merges=merges_data,
            data_fields=data_fields,
            generated_date=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )


def _color_to_poi_format(hex_color: str) -> str:
    """hex → POI IndexedColors 名称"""
    known = {
        "000000": "BLACK", "FFFFFF": "WHITE", "FF0000": "RED",
        "0000FF": "BLUE", "00FF00": "GREEN", "FFFF00": "YELLOW",
        "808080": "GREY_50_PERCENT", "C0C0C0": "GREY_25_PERCENT",
        "44546A": "GREY_80_PERCENT", "5B9BD5": "LIGHT_BLUE",
        "ED7D31": "ORANGE", "FFC000": "GOLD", "4472C4": "BLUE_GREY",
        "A5A5A5": "GREY_50_PERCENT", "FF6600": "ORANGE",
    }
    return known.get(hex_color, "BLACK")


def get_style_java_type(styles: list[StyleInfo], style_id: int) -> str:
    """根据样式的 data_format 推测 Java 类型"""
    if style_id >= len(styles):
        return "String"
    fmt = styles[style_id].data_format
    if not fmt:
        return "String"
    fmt_lower = fmt.lower()
    if any(k in fmt_lower for k in ("yyyy", "mm", "dd", "hh", "ss")):
        return "Date"
    if any(k in fmt_lower for k in ("0.00", "#,##")):
        return "BigDecimal"
    return "String"


def _java_escape(s: str) -> str:
    """转义 Java 字符串中的特殊字符"""
    return s.replace("\\", "\\\\").replace("\"", "\\\"").replace("\n", "\\n").replace("\t", "\\t")


# ---------- 便捷函数 ----------

_generator_fmt = None


def generate_format(doc: DocFormat, *,
                    class_name: str = "ExcelTemplate",
                    package_name: str = "com.example",
                    template_rows: int = 1,
                    field_names: list[str] | None = None,
                    ) -> dict[str, str]:
    """便捷接口：一次生成 DTO + Template"""
    global _generator_fmt
    if _generator_fmt is None:
        _generator_fmt = FormatCodeGenerator()

    gen = _generator_fmt

    dto_pkg = f"{package_name}.dto"
    tpl_pkg = f"{package_name}.export"
    data_class = f"{class_name}Data"

    # 从数据区推断列类型
    col_types: dict[int, str] = {}
    data_start_row = template_rows
    for cell in doc.cells:
        if cell.row == data_start_row and cell.value is not None:
            col_types[cell.col] = get_style_java_type(doc.styles, cell.style_id)
    # 补充默认值
    for c in range(doc.max_col):
        col_types.setdefault(c, "String")

    dto_code = gen.generate_dto(
        doc, class_name=class_name, package_name=dto_pkg,
        field_names=field_names, col_types=col_types,
    )
    tpl_code = gen.generate_template(
        doc, class_name=class_name, data_class=data_class,
        package_name=tpl_pkg, template_rows=template_rows, field_names=field_names,
    )

    return {
        "dto": dto_code,
        "template": tpl_code,
        "dto_name": f"{data_class}.java",
        "template_name": f"{class_name}.java",
    }
