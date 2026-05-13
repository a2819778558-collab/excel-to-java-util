"""
Excel → Java 代码生成器 — FastAPI 服务 v2.0

端点：
  GET  /                    → 前端上传页面
  POST /api/upload          → 上传 Excel，自动检测表头 + 解析预览
  POST /api/generate        → 生成 Java 代码（Entity + Util + DDL SQL）
  GET  /api/download/{sid}/{kind} → 下载 .java / .sql 文件
"""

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
    """下载生成的代码文件 (kind: entity / util / sql)"""
    cached = code_cache.get(session_id)
    if not cached:
        raise HTTPException(404, "未找到生成的代码，请先生成")

    if kind == "entity":
        content, filename = cached["entity"], cached["entity_name"]
    elif kind == "util":
        content, filename = cached["util"], cached["util_name"]
    elif kind == "sql":
        content, filename = cached.get("sql", ""), cached.get("sql_name", "")
        if not content:
            raise HTTPException(404, "未生成 SQL")
    else:
        raise HTTPException(400, "kind 必须是 entity / util / sql")

    return PlainTextResponse(
        content=content,
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=8001, reload=True)
