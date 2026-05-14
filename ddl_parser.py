"""
DDL 解析模块 — 支持 MySQL / PostgreSQL / Oracle。

解析 CREATE TABLE 语句，提取：
- 表名
- 列名、类型、注释
- 主键信息
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field


@dataclass
class ColumnDef:
    """DDL 列定义"""
    name: str
    raw_type: str          # 原始类型, 如 "VARCHAR(32)"
    comment: str = ""
    is_primary: bool = False


@dataclass
class TableDef:
    """DDL 表定义"""
    name: str
    columns: list[ColumnDef] = field(default_factory=list)
    raw_sql: str = ""


# ---------- 类型归一化 ----------

def _normalize_type(raw_type: str) -> str:
    """将 DB 类型归一化为标准名"""
    t = raw_type.upper().strip().split("(")[0]
    mapping = {
        # 字符串
        "VARCHAR": "String", "VARCHAR2": "String", "CHAR": "String",
        "TEXT": "String", "CLOB": "String", "NVARCHAR": "String",
        "NVARCHAR2": "String", "NCHAR": "String",
        # 整数
        "INT": "Integer", "INTEGER": "Integer", "BIGINT": "Integer",
        "SMALLINT": "Integer", "TINYINT": "Integer", "INT2": "Integer",
        "INT4": "Integer", "INT8": "Integer", "SERIAL": "Integer",
        "BIGSERIAL": "Integer", "NUMBER": "Integer",
        # 小数
        "DECIMAL": "BigDecimal", "NUMERIC": "BigDecimal",
        "FLOAT": "BigDecimal", "DOUBLE": "BigDecimal", "REAL": "BigDecimal",
        # 日期
        "DATE": "Date", "DATETIME": "Date", "TIMESTAMP": "Date",
        "TIME": "Date",
        # 布尔
        "BOOL": "Boolean", "BOOLEAN": "Boolean",
    }
    return mapping.get(t, "String")


def _java_type(raw_type: str) -> str:
    """DDL 类型 → Java 类型"""
    t = raw_type.upper().strip().split("(")[0]
    mapping = {
        "VARCHAR": "String", "VARCHAR2": "String", "CHAR": "String",
        "TEXT": "String", "CLOB": "String", "NVARCHAR": "String",
        "INT": "Integer", "INTEGER": "Integer", "BIGINT": "Long",
        "SMALLINT": "Integer", "TINYINT": "Integer", "INT2": "Integer",
        "INT4": "Integer", "INT8": "Long", "SERIAL": "Long",
        "BIGSERIAL": "Long", "NUMBER": "Long",
        "DECIMAL": "BigDecimal", "NUMERIC": "BigDecimal",
        "FLOAT": "BigDecimal", "DOUBLE": "Double", "REAL": "Float",
        "DATE": "Date", "DATETIME": "Date", "TIMESTAMP": "Date",
        "TIME": "Date",
        "BOOL": "Boolean", "BOOLEAN": "Boolean",
    }
    return mapping.get(t, "String")


# ---------- DDL 解析 ----------

def _extract_comment(line: str) -> tuple[str, str]:
    """从一行中提取 COMMENT 部分"""
    # MySQL: `col` INT COMMENT 'xxx'
    m = re.search(r"COMMENT\s+['\"]([^'\"]*)['\"]", line, re.IGNORECASE)
    if m:
        return m.group(1), line[:m.start()] + line[m.end():]
    # PG: `col` INT, -- xxx
    m = re.search(r"--\s*(.+)$", line)
    if m:
        return m.group(1).strip(), line[:m.start()]
    # Oracle: 同样 COMMENT ON COLUMN
    return "", line


def _parse_column_line(line: str) -> ColumnDef | None:
    """解析单列定义行

    支持格式:
        `col_name` TYPE,
        col_name TYPE,
        "col_name" TYPE,
        col_name TYPE NOT NULL,
        col_name TYPE DEFAULT ...,
    """
    line = line.strip().rstrip(",").strip()

    # 跳过约束行
    if re.match(r"^(PRIMARY\s+KEY|UNIQUE|CONSTRAINT|INDEX|FOREIGN|CHECK|\))\s*", line, re.IGNORECASE):
        return None
    # 跳过 CREATE TABLE
    if re.match(r"^CREATE\s+TABLE", line, re.IGNORECASE):
        return None
    # 跳过 ENGINE/CHARSET 等尾部行
    if re.match(r"^(ENGINE|CHARSET|TABLESPACE|PARTITION|STORAGE|USING|WITH)\s", line, re.IGNORECASE):
        return None

    # 提取注释
    comment, line_clean = _extract_comment(line)

    # 匹配列名
    # 三种引号: backtick `, double quote ", 无引号
    patterns = [
        r"`([^`]+)`\s+(\S+)",      # MySQL backtick
        r'"([^"]+)"\s+(\S+)',      # PG/Oracle double quote
        r"^([a-zA-Z_]\w*)\s+(\S+)", # 无引号
    ]
    for pat in patterns:
        m = re.match(pat, line_clean)
        if m:
            col_name = m.group(1)
            raw_type = m.group(2)
            # 处理类型后可能有的括号
            type_match = re.match(r"(\w+(?:\(\d+(?:,\d+)?\))?)", raw_type)
            if type_match:
                raw_type = type_match.group(1)
            return ColumnDef(name=col_name, raw_type=raw_type, comment=comment)

    return None


def parse_ddl(sql: str) -> list[TableDef]:
    """解析 SQL，返回所有 CREATE TABLE 的表定义

    支持多个 CREATE TABLE 语句，自动检测 MySQL/PG/Oracle 方言。

    Args:
        sql: DDL 语句字符串

    Returns:
        list[TableDef]
    """
    tables: list[TableDef] = []

    # 按分号分割多个 CREATE TABLE
    statements = re.split(r";\s*\n?", sql)

    for stmt in statements:
        stmt = stmt.strip()
        if not stmt or not re.match(r"CREATE\s+TABLE", stmt, re.IGNORECASE):
            continue

        # 提取表名: 支持 public.t_order, "schema"."t_order", [dbo].[t_order]
        table_match = re.search(
            r"CREATE\s+TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?"
            r"(?:[\w\[\]\"]+\.)?[`\"\[]?(\w+)[`\"\]]?",
            stmt, re.IGNORECASE
        )
        if not table_match:
            continue
        table_name = table_match.group(1)

        # 提取列定义部分（括号内容）
        paren_start = stmt.find("(")
        if paren_start == -1:
            continue

        # 匹配最后一组括号内的内容
        paren_content = _extract_columns_section(stmt[paren_start + 1:])
        if not paren_content:
            continue

        columns: list[ColumnDef] = []
        lines = paren_content.split("\n")

        for line in lines:
            line = line.strip()
            if not line:
                continue
            col = _parse_column_line(line)
            if col:
                columns.append(col)

        if columns:
            tables.append(TableDef(name=table_name, columns=columns, raw_sql=stmt))

    return tables


def _extract_columns_section(text: str) -> str:
    """提取 CREATE TABLE 括号内的列定义部分"""
    depth = 0
    end = -1
    for i, ch in enumerate(text):
        if ch == "(":
            depth += 1
        elif ch == ")":
            if depth == 0:
                end = i
                break
            depth -= 1
    if end == -1:
        return text  # 没找到闭合括号
    return text[:end]


# ---------- 测试入口 ----------

if __name__ == "__main__":
    test_sql = """
    CREATE TABLE t_order (
      id BIGINT NOT NULL AUTO_INCREMENT,
      order_no VARCHAR(32) COMMENT '订单号',
      customer_name VARCHAR(64) DEFAULT '' COMMENT '客户名称',
      amount DECIMAL(20,2) COMMENT '金额',
      create_time DATETIME COMMENT '创建时间',
      PRIMARY KEY (id)
    ) ENGINE=InnoDB;
    """
    result = parse_ddl(test_sql)
    for t in result:
        print(f"Table: {t.name}")
        for c in t.columns:
            print(f"  {c.name} {c.raw_type} [{_java_type(c.raw_type)}] -- {c.comment}")
