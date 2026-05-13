"""
Excel → Java 代码生成器 — FastAPI 服务

端点：
  GET  /                    → 前端上传页面
  POST /api/upload          → 上传 Excel 并预览解析结果
  POST /api/generate        → 生成 Java 代码（Entity + Util）
  GET  /api/download/{kind} → 下载生成的 .java 文件
"""

import os
import shutil
import tempfile
import uuid
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, Request, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, PlainTextResponse
from fastapi.staticfiles import StaticFiles

from parser import parse_excel
from generator import generate as generate_code

# ---------- App 初始化 ----------

app = FastAPI(title="Excel To Java Util", version="1.0.0")

STATIC_DIR = Path(__file__).parent / "static"
TEMP_DIR = Path(tempfile.gettempdir()) / "excel2java"
TEMP_DIR.mkdir(parents=True, exist_ok=True)

# 内存中的生成结果缓存
code_cache: dict[str, dict] = {}


# ---------- 静态文件 ----------

@app.get("/", response_class=HTMLResponse)
async def index():
    """返回前端页面"""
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
    """上传 Excel 文件并返回解析预览

    Returns:
        {
            "session_id": "xxx",
            "sheets": [ { name, total_rows, total_cols, merge_regions, columns, preview_data } ]
        }
    """
    if not file.filename:
        raise HTTPException(400, "请选择文件")

    ext = Path(file.filename).suffix.lower()
    if ext not in ('.xlsx', '.xlsm', '.xls'):
        raise HTTPException(400, f"不支持的文件格式: {ext}，请上传 .xlsx / .xlsm 文件")

    # 保存到临时目录
    session_id = uuid.uuid4().hex[:12]
    safe_name = f"{session_id}_{file.filename}"
    tmp_path = TEMP_DIR / safe_name

    try:
        with open(tmp_path, "wb") as f:
            shutil.copyfileobj(file.file, f)

        # 解析
        if ext == '.xls':
            raise HTTPException(400, "暂不支持 .xls 旧格式，请先转为 .xlsx")

        sheets = parse_excel(
            str(tmp_path),
            header_row=header_row,
            data_start_row=data_start_row,
        )
    except Exception as e:
        raise HTTPException(500, f"解析失败: {e}")

    # 序列化结果
    sheets_data = []
    for s in sheets:
        sheets_data.append({
            "name": s.name,
            "total_rows": s.total_rows,
            "total_cols": s.total_cols,
            "merge_regions": [
                {
                    "start_row": m.start_row,
                    "end_row": m.end_row,
                    "start_col": m.start_col,
                    "end_col": m.end_col,
                    "start_col_letter": m.start_col_letter,
                    "end_col_letter": m.end_col_letter,
                }
                for m in s.merge_regions
            ],
            "columns": [
                {
                    "col_index": c.col_index,
                    "col_letter": c.col_letter,
                    "header_text": c.header_text,
                    "java_type": c.java_type,
                    "sample_values": [str(v) if v is not None else None for v in c.sample_values[:5]],
                }
                for c in s.columns
            ],
            "preview_data": [
                [str(v) if v is not None else "" for v in row]
                for row in s.preview_data
            ],
        })

    return {
        "session_id": session_id,
        "filename": file.filename,
        "header_row": header_row,
        "data_start_row": data_start_row,
        "sheets": sheets_data,
    }


@app.post("/api/generate")
async def gen_code(request: Request):
    """根据解析结果生成 Java 代码

    Request body:
    {
        "session_id": "xxx",
        "sheet_index": 0,
        "header_row": 1,
        "data_start_row": 2,
        "class_name": "OrderEntity",
        "package_name": "com.example",
        "column_types": ["String", "Integer", ...]   // 可选，覆盖推测类型
    }

    Returns:
        {
            "entity": "// Java code",
            "util": "// Java code",
            "entity_filename": "OrderEntity.java",
            "util_filename": "OrderUtil.java"
        }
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
    column_types = body.get("column_types", None)  # 可选：用户手动选择的类型

    # 找到对应的临时文件
    found = list(TEMP_DIR.glob(f"{session_id}_*"))
    if not found:
        raise HTTPException(404, "会话已过期，请重新上传文件")

    tmp_path = found[0]

    # 重新解析（因为用户可能调整了 header_row / data_start_row）
    sheets = parse_excel(
        str(tmp_path),
        header_row=header_row,
        data_start_row=data_start_row,
    )
    if sheet_index >= len(sheets):
        raise HTTPException(400, f"Sheet 索引 {sheet_index} 超出范围 (共 {len(sheets)} 个)")

    sheet = sheets[sheet_index]

    # 应用用户选择的类型
    if column_types and len(column_types) == len(sheet.columns):
        for col_info, user_type in zip(sheet.columns, column_types):
            col_info.java_type = user_type

    # 生成
    result = generate_code(
        sheet,
        class_name=class_name,
        package_name=package_name,
        header_row=header_row,
        data_start_row=data_start_row,
    )

    # 缓存供下载
    code_cache[session_id] = result

    return {
        "entity": result["entity"],
        "util": result["util"],
        "entity_filename": result["entity_name"],
        "util_filename": result["util_name"],
    }


@app.get("/api/download/{session_id}/{kind}")
async def download_code(session_id: str, kind: str):
    """下载生成的 Java 文件

    kind: "entity" 或 "util"
    """
    cached = code_cache.get(session_id)
    if not cached:
        raise HTTPException(404, "未找到生成的代码，请先生成")

    if kind == "entity":
        content = cached["entity"]
        filename = cached["entity_name"]
    elif kind == "util":
        content = cached["util"]
        filename = cached["util_name"]
    else:
        raise HTTPException(400, "kind 必须是 entity 或 util")

    return PlainTextResponse(
        content=content,
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ---------- 启动入口 ----------

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=8001, reload=True)
