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
        sql = ss.get("sql", "")
        cell_sqls = ss.get("cell_sqls", {})
        has_sql = bool(sql)
        has_cell_sqls = bool(cell_sqls)

        lines = []
        lines.append(f"package {pkg};")
        lines.append("")
        lines.append("import org.apache.poi.ss.usermodel.*;")
        lines.append("import org.apache.poi.ss.util.CellRangeAddress;")
        lines.append("import org.apache.poi.xssf.usermodel.XSSFWorkbook;")
        lines.append("")
        lines.append("import java.util.List;")
        lines.append("import java.util.Map;")
        lines.append("import java.util.HashMap;")
        if has_sql or has_cell_sqls:
            lines.append("import java.sql.*;")
            lines.append("import javax.sql.DataSource;")
        lines.append("")

        lines.append("/**")
        lines.append(f" * {class_name} — Excel 电子表格生成器")
        lines.append(f" * 数据来源：{'SQL 查询' if has_sql else '手动填入'}")
        lines.append(" */")
        lines.append(f"public class {class_name} {{")
        lines.append("")

        # create(DataSource) method
        params = "DataSource ds" if has_sql or has_cell_sqls else ""
        lines.append(f"    public static Workbook create({params}) throws Exception {{")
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

        # Title/header rows
        static_rows = ss.get("rows", 3) - 1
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

        # Merge regions
        for m in ss.get("merges", []):
            r, c = m.get("row", 0), m.get("col", 0)
            rs, cs = m.get("rowspan", 1), m.get("colspan", 1)
            if r < static_rows:
                lines.append(f"        sheet.addMergedRegion(new CellRangeAddress({r},{r+rs-1},{c},{c+cs-1}));")

        # SQL data execution
        if has_sql:
            escaped_sql = self._java_escape(sql)
            lines.append("")
            lines.append("        // 执行统一 SQL 查询")
            lines.append(f'        String masterSql = "{escaped_sql}";')
            lines.append("        java.util.List<Map<String, Object>> dataRows = new java.util.ArrayList<>();")
            lines.append("        try (Connection conn = ds.getConnection();")
            lines.append("             PreparedStatement ps = conn.prepareStatement(masterSql);")
            lines.append("             ResultSet rs = ps.executeQuery()) {")
            lines.append("            ResultSetMetaData meta = rs.getMetaData();")
            lines.append("            while (rs.next()) {")
            lines.append("                Map<String, Object> row = new HashMap<>();")
            lines.append("                for (int i = 1; i <= meta.getColumnCount(); i++) {")
            lines.append("                    row.put(meta.getColumnLabel(i), rs.getObject(i));")
            lines.append("                }")
            lines.append("                dataRows.add(row);")
            lines.append("            }")
            lines.append("        }")
            lines.append("")

            lines.append("        // 数据行")
            lines.append("        for (int i = 0; i < dataRows.size(); i++) {")
            lines.append("            Map<String, Object> rowMap = dataRows.get(i);")
            lines.append(f"            int rowIdx = staticRows + i;")
            lines.append(f"            Row row = sheet.createRow(rowIdx);")

            for mc in ss.get("mappings", []):
                ci = mc.get("col", 0)
                src = mc.get("source", "fixed")
                if src == "sql":
                    col = mc.get("column", "col")
                    lines.append(f"            {{")
                    lines.append(f"                Object val = rowMap.get(\"{col}\");")
                    lines.append(f"                Cell cell = row.createCell({ci});")
                    lines.append(f"                cell.setCellStyle(styles[0]);")
                    lines.append(f"                if (val != null) cell.setCellValue(String.valueOf(val));")
                    lines.append(f"            }}")
                elif src == "fixed":
                    val = mc.get("value", "")
                    escaped = self._java_escape(str(val)) if val else ""
                    lines.append(f"            {{")
                    lines.append(f"                Cell cell = row.createCell({ci});")
                    lines.append(f"                cell.setCellStyle(styles[0]);")
                    lines.append(f'                cell.setCellValue("{escaped}");')
                    lines.append(f"            }}")
            lines.append("        }")
            lines.append("")

            # Cell-level SQLs
            if has_cell_sqls:
                lines.append("        // 单元格独立 SQL 填充")
                for key, cell_sql in cell_sqls.items():
                    parts = key.split(",")
                    if len(parts) == 2:
                        r, c = int(parts[0]), int(parts[1])
                        escaped = self._java_escape(cell_sql)
                        lines.append(f"        try (Connection conn = ds.getConnection();")
                        lines.append(f"             PreparedStatement ps = conn.prepareStatement(\"{escaped}\");")
                        lines.append(f"             ResultSet rs = ps.executeQuery()) {{")
                        lines.append(f"            if (rs.next()) {{")
                        lines.append(f"                Row cellRow = sheet.getRow(staticRows + {r - static_rows});")
                        lines.append(f"                if (cellRow == null) cellRow = sheet.createRow(staticRows + {r - static_rows});")
                        lines.append(f"                Cell cell = cellRow.getCell({c});")
                        lines.append(f"                if (cell == null) cell = cellRow.createCell({c});")
                        lines.append(f"                Object val = rs.getObject(1);")
                        lines.append(f"                if (val != null) cell.setCellValue(String.valueOf(val));")
                        lines.append(f"            }}")
                        lines.append(f"        }}")
        else:
            # No SQL - manual data fill placeholder
            lines.append("")
            lines.append("        // 无 SQL — 请在此处填入数据逻辑")
            lines.append("")

        lines.append("        return wb;")
        lines.append("    }")
        lines.append("")

        # createStyles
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
