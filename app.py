"""
Excel → Java 代码生成器 — FastAPI 服务 v4.0

功能1 — 解析模式：上传数据 Excel → Entity + Util + DDL SQL
功能2 — 格式模式：上传模板 Excel → Template + DTO（POI 生成代码）
功能3 — 电子表格模式：页面编辑表格 + 导入 DDL → DTO + Template

端点：
  POST /api/upload          → (功能1) 上传 Excel
  POST /api/generate        → (功能1) 生成 Entity + Util + SQL
  POST /api/upload-format   → (功能2) 上传模板 Excel
  POST /api/generate-format → (功能2) 生成 Template + DTO
  POST /api/parse-ddl       → (功能3) 解析 DDL
  POST /api/generate-spreadsheet → (功能3) 生成代码
  GET  /api/download/{sid}/{kind} → 下载
"""

from parser_format import parse_format
from generator_format import generate_format
from ddl_parser import parse_ddl, _java_type as ddl_java_type
from generator_spreadsheet import SpreadsheetGenerator

import os
import shutil
import tempfile
import uuid
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, Request, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, PlainTextResponse

from parser import parse_excel
from generator import generate as generate_code


# ---------- App 初始化 ----------

app = FastAPI(title="Excel To Java Util", version="2.0.0")

STATIC_DIR = Path(__file__).parent / "static"
TEMP_DIR = Path(tempfile.gettempdir()) / "excel2java"
TEMP_DIR.mkdir(parents=True, exist_ok=True)

code_cache: dict[str, dict] = {}

# 启动时清理超过 2 小时的旧文件
import time as _time
_now = _time.time()
for f in TEMP_DIR.glob("*"):
    try:
        if _now - f.stat().st_mtime > 7200:
            f.unlink()
    except OSError:
        pass


# ---------- 静态文件 ----------

@app.get("/", response_class=HTMLResponse)
async def index():
    index_path = STATIC_DIR / "index.html"
    if index_path.exists():
        return HTMLResponse(content=index_path.read_text(encoding="utf-8"))
    return HTMLResponse(content="<h1>index.html not found</h1>", status_code=404)


# ---------- API ----------

@app.post("/api/upload")
async def upload_excel(
    file: UploadFile = File(...),
    header_row: int = Form(default=1),
    data_start_row: int = Form(default=2),
):
    """上传 Excel 文件并返回解析预览（含智能检测结果）

    Returns:
        {
            "session_id", "filename", "sheets": [...],
            "detect": { header_row, header_end_row, data_start_row, is_multi_row, confidence }
        }
    """
    if not file.filename:
        raise HTTPException(400, "请选择文件")

    ext = Path(file.filename).suffix.lower()
    if ext not in ('.xlsx', '.xlsm', '.xls'):
        raise HTTPException(400, f"不支持的文件格式: {ext}，请上传 .xlsx / .xlsm 文件")

    session_id = uuid.uuid4().hex[:12]
    safe_name = f"{session_id}_{file.filename}"
    tmp_path = TEMP_DIR / safe_name

    try:
        with open(tmp_path, "wb") as f:
            shutil.copyfileobj(file.file, f)

        if ext == '.xls':
            raise HTTPException(400, "暂不支持 .xls 旧格式，请先转为 .xlsx")

        sheets, detect = parse_excel(str(tmp_path))
    except Exception as e:
        raise HTTPException(500, f"解析失败: {e}")

    # 序列化 sheets
    sheets_data = []
    for s in sheets:
        sheets_data.append({
            "name": s.name,
            "total_rows": s.total_rows,
            "total_cols": s.total_cols,
            "merge_regions": [
                {
                    "start_row": m.start_row, "end_row": m.end_row,
                    "start_col": m.start_col, "end_col": m.end_col,
                    "start_col_letter": m.start_col_letter,
                    "end_col_letter": m.end_col_letter,
                } for m in s.merge_regions
            ],
            "columns": [
                {
                    "col_index": c.col_index,
                    "col_letter": c.col_letter,
                    "header_text": c.header_text,
                    "java_type": c.java_type,
                    "sample_values": [str(v) if v is not None else None for v in c.sample_values[:5]],
                } for c in s.columns
            ],
            "preview_data": [
                [str(v) if v is not None else "" for v in row]
                for row in s.preview_data
            ],
        })

    detect_data = None
    if detect:
        detect_data = {
            "header_row": detect.header_row,
            "header_end_row": detect.header_end_row,
            "data_start_row": detect.data_start_row,
            "is_multi_row": detect.is_multi_row,
            "confidence": detect.confidence,
        }

    return {
        "session_id": session_id,
        "filename": file.filename,
        "sheets": sheets_data,
        "detect": detect_data,
    }


@app.post("/api/generate")
async def gen_code(request: Request):
    """生成 Java 代码（Entity + Util + DDL SQL）

    Request body:
    {
        "session_id": "xxx",
        "sheet_index": 0,
        "header_row": 1,
        "data_start_row": 2,
        "class_name": "OrderEntity",
        "package_name": "com.example",
        "column_types": ["String", ...],    // 可选
        "field_names": ["orderId", ...],    // 可选，用户自定义字段名
    }

    Returns:
        { entity, util, sql, entity_filename, util_filename, sql_filename }
    """
    try:
        body = await request.json()
    except Exception:
        raise HTTPException(400, "请提供 JSON body")

    session_id = body.get("session_id", "")
    sheet_index = body.get("sheet_index", 0)
    header_row = body.get("header_row", 1)
    data_start_row = body.get("data_start_row", 2)
    class_name = body.get("class_name", "ExcelDataEntity")
    package_name = body.get("package_name", "com.example")
    column_types = body.get("column_types", None)
    field_names = body.get("field_names", None)

    found = list(TEMP_DIR.glob(f"{session_id}_*"))
    if not found:
        raise HTTPException(404, "会话已过期，请重新上传文件")

    tmp_path = found[0]

    # 先自动检测多行表头信息（结构事实，不依赖用户配置）
    _, auto_detect = parse_excel(str(tmp_path), auto_detect=True)

    # 再按用户指定参数解析
    sheets, _ = parse_excel(
        str(tmp_path),
        header_row=header_row,
        data_start_row=data_start_row,
        auto_detect=False,
    )

    # 如果用户没改表头行且检测到多行表头，启用多行解析
    if auto_detect and auto_detect.is_multi_row:
        if header_row == auto_detect.header_row:
            # 重解析，把多行表头信息注入
            sheets, _ = parse_excel(
                str(tmp_path),
                header_row=auto_detect.header_row,
                data_start_row=data_start_row,
                auto_detect=True,
            )
    if sheet_index >= len(sheets):
        raise HTTPException(400, f"Sheet 索引 {sheet_index} 超出范围 (共 {len(sheets)} 个)")

    sheet = sheets[sheet_index]

    # 应用 keep_columns — 只保留用户没删的列
    keep_columns = body.get("keep_columns", None)
    if keep_columns and len(keep_columns) < len(sheet.columns):
        keep_set = set(keep_columns)
        sheet.columns = [c for i, c in enumerate(sheet.columns) if i in keep_set]
        # 更新 col_index
        for i, c in enumerate(sheet.columns):
            c.col_index = i
        # 过滤 preview_data
        sheet.preview_data = [
            [v for j, v in enumerate(row) if j in keep_set]
            for row in sheet.preview_data
        ]

    # 应用用户选择的类型
    if column_types and len(column_types) == len(sheet.columns):
        for col_info, user_type in zip(sheet.columns, column_types):
            col_info.java_type = user_type

    # 应用用户自定义字段名
    if field_names and len(field_names) == len(sheet.columns):
        # 暂存到 column 对象上，传给 generator
        for col_info, fname in zip(sheet.columns, field_names):
            col_info.custom_field_name = fname.strip()

    result = generate_code(
        sheet,
        class_name=class_name,
        package_name=package_name,
        header_row=header_row,
        data_start_row=data_start_row,
    )

    code_cache[session_id] = result

    return {
        "entity": result["entity"],
        "util": result["util"],
        "sql": result.get("sql", ""),
        "entity_filename": result["entity_name"],
        "util_filename": result["util_name"],
        "sql_filename": result.get("sql_name", ""),
    }


@app.get("/api/download/{session_id}/{kind}")
async def download_code(session_id: str, kind: str):
    """下载生成的代码文件 (kind: entity / util / sql / dto / template)"""
    cached = code_cache.get(session_id)
    if not cached:
        raise HTTPException(404, "未找到生成的代码，请先生成")

    kind_map = {
        "entity":   ("entity", "entity_name"),
        "util":     ("util", "util_name"),
        "sql":      ("sql",   "sql_name"),
        "dto":      ("dto",   "dto_name"),
        "template": ("template", "template_name"),
    }
    if kind not in kind_map:
        raise HTTPException(400, "kind 必须是 entity / util / sql / dto / template")

    content_key, name_key = kind_map[kind]
    content = cached.get(content_key, "")
    filename = cached.get(name_key, "")
    if not content:
        raise HTTPException(404, f"未生成 {kind}")

    return PlainTextResponse(
        content=content,
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ==================== 功能2：格式模式 ====================

@app.post("/api/upload-format")
async def upload_format(
    file: UploadFile = File(...),
    template_rows: int = Form(default=1),
):
    """上传格式模板 Excel，返回格式解析预览

    Returns:
        { session_id, filename, sheet_name, max_col, max_row,
          col_widths, merges, styles, cells_preview }
    """
    if not file.filename:
        raise HTTPException(400, "请选择文件")

    ext = Path(file.filename).suffix.lower()
    if ext not in ('.xlsx', '.xlsm'):
        raise HTTPException(400, "不支持的文件格式")

    session_id = uuid.uuid4().hex[:12]
    tmp_path = TEMP_DIR / f"{session_id}_{file.filename}"

    try:
        with open(tmp_path, "wb") as f:
            shutil.copyfileobj(file.file, f)

        doc = parse_format(str(tmp_path), data_start_row=template_rows + 1)
    except Exception as e:
        raise HTTPException(500, f"解析失败: {e}")

    # 预览：只展示模板行（非数据行）
    preview_cells = []
    for cell in doc.cells:
        if cell.row < template_rows and cell.value is not None:
            preview_cells.append({
                "row": cell.row, "col": cell.col,
                "value": str(cell.value),
                "style_id": cell.style_id,
            })

    # 样式摘要
    styles_summary = []
    for s in doc.styles:
        parts = []
        if s.font_bold: parts.append("加粗")
        if s.font_size != 11: parts.append(f"{s.font_size}pt")
        if s.fill_fg_color: parts.append(f"背景色#{s.fill_fg_color}")
        if s.font_color != "000000": parts.append(f"字体#{s.font_color}")
        parts.append(f"字体{s.font_name}")
        styles_summary.append({
            "style_id": s.style_id,
            "summary": ", ".join(parts) if parts else "默认",
        })

    return {
        "session_id": session_id,
        "filename": file.filename,
        "sheet_name": doc.sheet_name,
        "max_col": doc.max_col,
        "max_row": doc.max_row,
        "template_rows": template_rows,
        "col_widths": [{"col": c, "col_letter": _col_letter(c), "width": w} for c, w in doc.col_widths.items()],
        "row_heights": [{"row": r, "height": h} for r, h in doc.row_heights.items()],
        "merges": [
            {
                "start_row": m.start_row, "end_row": m.end_row,
                "start_col": m.start_col, "end_col": m.end_col,
                "label": f"{m.start_col_letter}{m.start_row+1}:{m.end_col_letter}{m.end_row+1}",
            } for m in doc.merges
        ],
        "styles": styles_summary,
        "cells_preview": preview_cells,
    }


@app.post("/api/generate-format")
async def gen_format(request: Request):
    """根据格式解析结果生成 POI 模板代码

    Request body:
    {
        "session_id": "xxx",
        "template_rows": 1,
        "class_name": "OrderExport",
        "package_name": "com.example"
    }

    Returns:
        { dto, template, dto_name, template_name }
    """
    try:
        body = await request.json()
    except Exception:
        raise HTTPException(400, "请提供 JSON body")

    session_id = body.get("session_id", "")
    template_rows = body.get("template_rows", 1)
    class_name = body.get("class_name", "ExcelExport")
    package_name = body.get("package_name", "com.example")
    field_names = body.get("field_names", None)
    keep_columns = body.get("keep_columns", None)

    found = list(TEMP_DIR.glob(f"{session_id}_*"))
    if not found:
        raise HTTPException(404, "会话已过期，请重新上传")

    doc = parse_format(str(found[0]), data_start_row=template_rows + 1)

    # 过滤 keep_columns
    if keep_columns and len(keep_columns) < doc.max_col:
        keep_set = set(keep_columns)
        doc.cells = [c for c in doc.cells if c.col in keep_set]
        # 重新编号
        col_map = {old: new for new, old in enumerate(sorted(keep_set))}
        for c in doc.cells:
            c.col = col_map[c.col]
        doc.max_col = len(keep_set)
        doc.col_widths = {col_map.get(k, k): v for k, v in doc.col_widths.items() if k in keep_set}
        doc.merges = [m for m in doc.merges if m.start_col in keep_set and m.end_col in keep_set]
        for m in doc.merges:
            m.start_col = col_map[m.start_col]
            m.end_col = col_map[m.end_col]

    result = generate_format(
        doc, class_name=class_name, package_name=package_name,
        template_rows=template_rows, field_names=field_names,
    )

    code_cache[session_id] = result

    return {
        "dto": result["dto"],
        "template": result["template"],
        "dto_name": result["dto_name"],
        "template_name": result["template_name"],
    }


def _col_letter(idx: int) -> str:
    """0-based → Excel 列字母（支持 AA, AB...）"""
    result = ""
    n = idx
    while n >= 0:
        result = chr(ord('A') + n % 26) + result
        n = n // 26 - 1
    return result


# ==================== 功能3：电子表格模式 ====================

_spreadsheet_gen = SpreadsheetGenerator()


@app.post("/api/parse-ddl")
async def api_parse_ddl(request: Request):
    """解析 DDL，返回表结构"""
    try:
        body = await request.json()
    except Exception:
        raise HTTPException(400, "请提供 JSON body")

    sql = body.get("sql", "")
    if not sql.strip():
        raise HTTPException(400, "DDL 不能为空")

    tables = parse_ddl(sql)
    tables_data = []
    for t in tables:
        cols = []
        for c in t.columns:
            cols.append({
                "name": c.name,
                "raw_type": c.raw_type,
                "java_type": ddl_java_type(c.raw_type),
                "comment": c.comment,
            })
        tables_data.append({"name": t.name, "columns": cols})

    return {"tables": tables_data}


@app.post("/api/generate-spreadsheet")
async def api_generate_spreadsheet(request: Request):
    """根据电子表格 + DDL 映射生成 Java 代码"""
    try:
        body = await request.json()
    except Exception:
        raise HTTPException(400, "请提供 JSON body")

    class_name = body.get("class_name", "SpreadsheetExport")
    package_name = body.get("package_name", "com.example")
    spreadsheet = body.get("spreadsheet", {})

    result = _spreadsheet_gen.generate(
        spreadsheet, class_name=class_name, package_name=package_name,
    )

    sid = uuid.uuid4().hex[:12]
    code_cache[sid] = result

    return {
        "dto": result["dto"],
        "template": result["template"],
        "dto_name": result["dto_name"],
        "template_name": result["template_name"],
        "session_id": sid,
    }


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=8001, reload=True)
