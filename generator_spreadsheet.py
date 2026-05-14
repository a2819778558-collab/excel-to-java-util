"""
Java 代码生成模块（电子表格模式）。

接收前端编辑的电子表格数据 + DDL 字段映射，生成 POI 代码。
"""

from datetime import datetime
from typing import Any


class SpreadsheetGenerator:
    """电子表格 → POI 代码生成器"""

    def generate(self, spreadsheet: dict, *,
                 class_name: str = "SpreadsheetExport",
                 package_name: str = "com.example",
                 ) -> dict[str, str]:
        """生成 DTO + 导出代码

        spreadsheet 结构:
        {
            "rows": int,
            "cols": int,
            "cells": [{"row":0,"col":0,"value":"标题","style":{...}}, ...],
            "merges": [{"row":0,"col":0,"rowspan":1,"colspan":4}, ...],
            "col_widths": [14.0, 12.0, ...],
            "mappings": [
                {"col":0, "source":"fixed", "value":"固定文本"},
                {"col":1, "source":"ddl", "table":"t_order", "column":"order_no", "type":"String"},
                ...
            ]
        }

        Returns:
            {"dto": "...", "template": "...", "dto_name": "...", "template_name": "..."}
        """
        data_class = f"{class_name}Data"
        dto_code = self._generate_dto(spreadsheet, data_class, package_name)
        tpl_code = self._generate_template(spreadsheet, class_name, data_class, package_name)
        return {
            "dto": dto_code,
            "template": tpl_code,
            "dto_name": f"{data_class}.java",
            "template_name": f"{class_name}.java",
        }

    def _generate_dto(self, ss: dict, class_name: str, pkg: str) -> str:
        cols = ss.get("mappings", [])
        ddl_cols = [c for c in cols if c.get("source") == "ddl"]

        imports = set()
        lines = [f"package {pkg};", ""]

        for c in ddl_cols:
            t = c.get("type", "String")
            if t == "BigDecimal":
                imports.add("import java.math.BigDecimal;")
            elif t == "Date":
                imports.add("import java.util.Date;")

        for imp in sorted(imports):
            lines.append(imp)
        if imports:
            lines.append("")

        lines.append("/**")
        lines.append(f" * {class_name} — 数据对象")
        lines.append(f" * 由电子表格生成器自动生成")
        lines.append(f" *")
        lines.append(f" * @author excel-to-java-util")
        lines.append(f" * @date {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        lines.append(" */")
        lines.append(f"public class {class_name} {{")
        lines.append("")

        for c in ddl_cols:
            field = self._to_field_name(c.get("column", "col"))
            jtype = c.get("type", "String")
            comment = c.get("comment", "")
            if comment:
                lines.append(f"    /** {comment} */")
            lines.append(f"    private {jtype} {field};")

        lines.append("")
        lines.append(f"    public {class_name}() {{}}")
        lines.append("")

        for c in ddl_cols:
            field = self._to_field_name(c.get("column", "col"))
            jtype = c.get("type", "String")
            getter = f"get{field[0].upper() + field[1:]}"
            setter = f"set{field[0].upper() + field[1:]}"
            lines.append(f"    public {jtype} {getter}() {{")
            lines.append(f"        return {field};")
            lines.append("    }")
            lines.append(f"    public void {setter}({jtype} {field}) {{")
            lines.append(f"        this.{field} = {field};")
            lines.append("    }")
            lines.append("")

        lines.append("}")
        return "\n".join(lines)

    def _generate_template(self, ss: dict, class_name: str, data_class: str, pkg: str) -> str:
        lines = []
        lines.append(f"package {pkg};")
        lines.append("")
        lines.append("import org.apache.poi.ss.usermodel.*;")
        lines.append("import org.apache.poi.ss.util.CellRangeAddress;")
        lines.append("import org.apache.poi.xssf.usermodel.XSSFWorkbook;")
        lines.append("")
        lines.append("import java.util.List;")
        imports_needed = set()
        for c in ss.get("mappings", []):
            t = c.get("type", "String")
            if t == "BigDecimal":
                imports_needed.add("import java.math.BigDecimal;")
            elif t == "Date":
                imports_needed.add("import java.util.Date;")
        for imp in sorted(imports_needed):
            lines.append(imp)
        lines.append("")

        lines.append("/**")
        lines.append(f" * {class_name} — Excel 电子表格生成器")
        lines.append(f" *")
        lines.append(f" * @author excel-to-java-util")
        lines.append(f" * @date {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        lines.append(" */")
        lines.append(f"public class {class_name} {{")
        lines.append("")

        # create() method
        lines.append(f"    public static Workbook create(List<{data_class}> dataList) {{")
        lines.append("        Workbook wb = new XSSFWorkbook();")
        lines.append(f"        Sheet sheet = wb.createSheet(\"Sheet1\");")
        lines.append("")
        lines.append("        // 列宽")
        for i, w in enumerate(ss.get("col_widths", [])):
            if w:
                lines.append(f"        sheet.setColumnWidth({i}, (int)({w} * 256));")
        lines.append("")

        lines.append("        // 样式")
        lines.append("        CellStyle[] styles = createStyles(wb);")
        lines.append("")

        lines.append("        // 标题/固定行")
        static_rows = ss.get("rows", 3) - 1  # 默认最后一行是数据模板
        lines.append(f"        int staticRows = {static_rows};")
        for i in range(static_rows):
            lines.append(f"        Row row{i} = sheet.createRow({i});")
            for cell in ss.get("cells", []):
                if cell.get("row") == i:
                    c = cell.get("col", 0)
                    val = cell.get("value", "")
                    sid = cell.get("style_id", 0)
                    escaped = self._java_escape(str(val)) if val else ""
                    lines.append(f"        {{")
                    lines.append(f"            Cell c = row{i}.createCell({c});")
                    lines.append(f"            c.setCellStyle(styles[{sid}]);")
                    if val:
                        lines.append(f'            c.setCellValue("{escaped}");')
                    lines.append(f"        }}")
            lines.append("")

        lines.append("        // 合并单元格")
        for m in ss.get("merges", []):
            r, c = m.get("row", 0), m.get("col", 0)
            rs, cs = m.get("rowspan", 1), m.get("colspan", 1)
            if r < static_rows:
                lines.append(f"        sheet.addMergedRegion(new CellRangeAddress({r},{r+rs-1},{c},{c+cs-1}));")
        lines.append("")

        lines.append("        // 数据行")
        lines.append("        for (int i = 0; i < dataList.size(); i++) {")
        lines.append(f"            {data_class} data = dataList.get(i);")
        lines.append(f"            int rowIdx = staticRows + i;")
        lines.append(f"            Row row = sheet.createRow(rowIdx);")
        lines.append("")

        for c in ss.get("mappings", []):
            ci = c.get("col", 0)
            src = c.get("source", "fixed")

            if src == "ddl":
                field = self._to_field_name(c.get("column", "col"))
                getter = f"get{field[0].upper() + field[1:]}"
                jtype = c.get("type", "String")
                sid = 0
                for cell in ss.get("cells", []):
                    if cell.get("row") == ss.get("rows", 3) - 1 and cell.get("col") == ci:
                        sid = cell.get("style_id", 0)
                        break
                lines.append(f"            {{")
                lines.append(f"                Cell cell = row.createCell({ci});")
                lines.append(f"                cell.setCellStyle(styles[{sid}]);")
                if jtype == "String":
                    lines.append(f"                if (data.{getter}() != null) cell.setCellValue(data.{getter}());")
                elif jtype == "BigDecimal":
                    lines.append(f"                if (data.{getter}() != null) cell.setCellValue(data.{getter}().doubleValue());")
                elif jtype in ("Integer", "Long"):
                    lines.append(f"                if (data.{getter}() != null) cell.setCellValue(data.{getter}());")
                elif jtype == "Date":
                    lines.append(f"                if (data.{getter}() != null) cell.setCellValue(data.{getter}());")
                else:
                    lines.append(f"                if (data.{getter}() != null) cell.setCellValue(String.valueOf(data.{getter}()));")
                lines.append(f"            }}")
            elif src == "fixed":
                val = c.get("value", "")
                escaped = self._java_escape(str(val)) if val else ""
                sid = 0
                for cell in ss.get("cells", []):
                    if cell.get("row") == ss.get("rows", 3) - 1 and cell.get("col") == ci:
                        sid = cell.get("style_id", 0)
                        break
                lines.append(f"            {{")
                lines.append(f"                Cell cell = row.createCell({ci});")
                lines.append(f"                cell.setCellStyle(styles[{sid}]);")
                lines.append(f'                cell.setCellValue("{escaped}");')
                lines.append(f"            }}")

        lines.append("        }")
        lines.append("")
        lines.append("        return wb;")
        lines.append("    }")
        lines.append("")

        # createStyles stub
        lines.append("    private static CellStyle[] createStyles(Workbook wb) {")
        lines.append("        CellStyle[] styles = new CellStyle[1];")
        lines.append("        styles[0] = wb.createCellStyle();")
        lines.append("        return styles;")
        lines.append("    }")
        lines.append("")

        lines.append("}")
        return "\n".join(lines)

    def _to_field_name(self, name: str) -> str:
        """列名 → Java 字段名（snake_case → camelCase）"""
        if not name:
            return "field"
        if "_" in name:
            parts = name.lower().split("_")
            return parts[0] + "".join(p[0].upper() + p[1:] for p in parts[1:])
        return name.lower()

    def _java_escape(self, s: str) -> str:
        return s.replace("\\", "\\\\").replace("\"", "\\\"")
