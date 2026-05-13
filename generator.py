"""
Java 代码生成模块。

接收解析后的 Sheet 数据，使用 Jinja2 模板渲染生成：
- Entity.java  — MyBatis-Plus 实体类（手写 getter/setter）
- ExcelUtil.java — 基于 Apache POI 的解析工具类（支持合并单元格）
"""

import re
from datetime import datetime
from pathlib import Path
from jinja2 import Environment, FileSystemLoader

from parser import SheetResult, ColumnInfo


# ---------- 字段名转换 ----------

def _to_camel_case(text: str) -> str:
    """把中文/英文标题转成驼峰命名的字段名

    Examples:
        姓名     → xingMing
        员工编号 → yuanGongBianHao
        name     → name
        user_id  → user_id (保持)
    """
    text = text.strip()
    if not text:
        return "field"

    # 如果全是 ASCII，尝试处理 user_name → userName
    if text.isascii():
        # 已经是 camelCase
        if re.match(r'^[a-z][a-zA-Z0-9]*$', text):
            return text
        # snake_case → camelCase
        if '_' in text:
            parts = text.split('_')
            return parts[0].lower() + ''.join(p.capitalize() for p in parts[1:])
        return text.lower()

    # 中文 → 拼音首字母 + 首字全拼（简单折中方案）
    # 实际场景建议接入 pypinyin 库，这里先用简化版
    return _cn_to_field(text)


def _cn_to_field(text: str) -> str:
    """中文字段名 → 拼音驼峰命名

    使用 pypinyin 库转换，如 "姓名" → "xingMing"。
    无 pypinyin 时降级为 col_ 前缀 + hash。
    """
    if not text:
        return "field"

    try:
        from pypinyin import lazy_pinyin, Style
        # 首字母大写风格：xingMing
        py = lazy_pinyin(text, style=Style.NORMAL, errors='ignore')
        if not py:
            return "field"
        # 首字全小写，后续首字母大写
        result = py[0].lower()
        for p in py[1:]:
            if p:
                result += p[0].upper() + p[1:]
        # 清理非字母数字
        import re
        result = re.sub(r'[^a-zA-Z0-9]', '', result)
        if not result or result[0].isdigit():
            result = 'f' + result
        return result
    except ImportError:
        pass

    # 降级方案
    import hashlib
    h = hashlib.md5(text.encode()).hexdigest()[:6]
    return f"col_{h}"


def _to_getter_name(field_name: str) -> str:
    """fieldName → FieldName (用于 getFieldName)"""
    if not field_name:
        return "Field"
    return field_name[0].upper() + field_name[1:]


def _to_column_name(field_name: str) -> str:
    """fieldName → field_name (数据库列名)"""
    # camelCase → snake_case
    s1 = re.sub(r'([A-Z]+)([A-Z][a-z])', r'\1_\2', field_name)
    s2 = re.sub(r'([a-z0-9])([A-Z])', r'\1_\2', s1)
    return s2.lower()


def _to_table_name(class_name: str) -> str:
    """XxxEntity → xxx (表名去后缀)"""
    name = class_name
    for suffix in ('Entity', 'DO', 'Po', 'PO'):
        if name.endswith(suffix):
            name = name[:-len(suffix)]
            break
    # CamelCase → snake_case
    s1 = re.sub(r'([A-Z]+)([A-Z][a-z])', r'\1_\2', name)
    s2 = re.sub(r'([a-z0-9])([A-Z])', r'\1_\2', s1)
    return s2.lower()


def _to_field_name(col) -> str:
    """获取字段名：优先用用户自定义，否则自动生成"""
    if hasattr(col, 'custom_field_name') and col.custom_field_name:
        return col.custom_field_name
    name = _to_camel_case(col.header_text)
    # 空表头 → 用列号兜底
    if name == "field" or not name:
        name = f"col{col.col_letter.lower()}"
    return name


# ---------- SQL 类型映射 ----------

_JAVA_TO_SQL = {
    "String":     "VARCHAR(255)",
    "Integer":    "INT",
    "BigDecimal": "DECIMAL(20,2)",
    "Boolean":    "TINYINT(1)",
    "Date":       "DATETIME",
}


# ---------- 生成器 ----------

class JavaGenerator:
    """Java 代码生成器"""

    def __init__(self, template_dir: str = None):
        if template_dir is None:
            template_dir = str(Path(__file__).parent / "templates")
        self.env = Environment(
            loader=FileSystemLoader(template_dir),
            trim_blocks=True,
            lstrip_blocks=True,
        )

    def generate_entity(self, sheet: SheetResult, *,
                        class_name: str = "ExcelDataEntity",
                        package_name: str = "com.example.entity",
                        ) -> str:
        """生成 MyBatis-Plus Entity.java"""
        if not sheet.columns:
            return "// 无有效列，请检查 Excel 文件"

        columns = []
        has_date = False
        has_bigdecimal = False

        for col in sheet.columns:
            field_name = _to_field_name(col)
            java_type = col.java_type

            if java_type == "Date":
                has_date = True
            if java_type == "BigDecimal":
                has_bigdecimal = True

            columns.append({
                "field_name": field_name,
                "java_type": java_type,
                "getter_name": _to_getter_name(field_name),
                "setter_name": _to_getter_name(field_name),
                "column_name": _to_column_name(field_name),
                "comment": col.header_text,
            })

        template = self.env.get_template("entity.java.j2")
        return template.render(
            package_name=package_name,
            class_name=class_name,
            table_name=_to_table_name(class_name),
            sheet_name=sheet.name,
            columns=columns,
            has_date=has_date,
            has_bigdecimal=has_bigdecimal,
            generated_date=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )

    def generate_util(self, sheet: SheetResult, *,
                      class_name: str = "ExcelDataUtil",
                      entity_name: str = "ExcelDataEntity",
                      package_name: str = "com.example.util",
                      header_row: int = 1,
                      data_start_row: int = 2,
                      ) -> str:
        """生成 POI 解析工具类 ExcelUtil.java"""
        if not sheet.columns:
            return "// 无有效列，请检查 Excel 文件"

        columns = []
        has_date = False
        has_bigdecimal = False

        for col in sheet.columns:
            field_name = _to_field_name(col)
            java_type = col.java_type

            if java_type == "Date":
                has_date = True
            if java_type == "BigDecimal":
                has_bigdecimal = True

            columns.append({
                "field_name": field_name,
                "java_type": java_type,
                "setter_name": _to_getter_name(field_name),
                "column_index": col.col_index,
                "comment": col.header_text,
            })

        template = self.env.get_template("util.java.j2")
        return template.render(
            package_name=package_name,
            class_name=class_name,
            entity_name=entity_name,
            sheet_name=sheet.name,
            columns=columns,
            header_row_0=header_row - 1,
            data_start_row_0=data_start_row - 1,
            has_date=has_date,
            has_bigdecimal=has_bigdecimal,
            generated_date=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )

    def generate_sql(self, sheet: SheetResult, *,
                     class_name: str = "ExcelDataEntity",
                     ) -> str:
        """生成建表 DDL SQL（MySQL 语法）"""
        if not sheet.columns:
            return "-- 无有效列，请检查 Excel 文件"

        table_name = _to_table_name(class_name)
        lines = [f"-- 建表语句 — 由 Excel 自动生成", f"-- 表: {table_name} (Sheet: {sheet.name})", f""]
        lines.append(f"CREATE TABLE IF NOT EXISTS `{table_name}` (")
        lines.append(f"    `id` BIGINT NOT NULL AUTO_INCREMENT COMMENT '主键 ID',")

        for col in sheet.columns:
            field_name = _to_field_name(col)
            col_name = _to_column_name(field_name)
            sql_type = _JAVA_TO_SQL.get(col.java_type, "VARCHAR(255)")
            comment = col.header_text or ""
            lines.append(f"    `{col_name}` {sql_type} DEFAULT NULL COMMENT '{comment}',")

        lines.append(f"    PRIMARY KEY (`id`)")
        lines.append(f") ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci COMMENT='{sheet.name}';")
        lines.append("")

        return "\n".join(lines)


# ---------- 便捷函数 ----------

_generator = None


def _get_generator():
    global _generator
    if _generator is None:
        _generator = JavaGenerator()
    return _generator


def generate(sheet: SheetResult, *,
             class_name: str = "ExcelDataEntity",
             package_name: str = "com.example",
             header_row: int = 1,
             data_start_row: int = 2,
             ) -> dict[str, str]:
    """便捷接口：一次生成 Entity + Util + DDL SQL

    Returns:
        {"entity": ..., "util": ..., "sql": ..., "entity_name": ..., "util_name": ..., "sql_name": ...}
    """
    gen = _get_generator()

    entity_pkg = f"{package_name}.entity"
    util_pkg = f"{package_name}.util"

    entity_code = gen.generate_entity(
        sheet, class_name=class_name, package_name=entity_pkg,
    )

    util_name = class_name.replace("Entity", "Util")
    if util_name == class_name:
        util_name = f"{class_name}Util"

    util_code = gen.generate_util(
        sheet, class_name=util_name, entity_name=class_name,
        package_name=util_pkg, header_row=header_row, data_start_row=data_start_row,
    )

    sql_code = gen.generate_sql(sheet, class_name=class_name)

    table_name = _to_table_name(class_name)

    return {
        "entity": entity_code,
        "util": util_code,
        "sql": sql_code,
        "entity_name": f"{class_name}.java",
        "util_name": f"{util_name}.java",
        "sql_name": f"{table_name}.sql",
    }
