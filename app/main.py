from __future__ import annotations

from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from .services.excel_diff import CompareError, compare_workbooks, write_diff_report

BASE_DIR = Path(__file__).resolve().parent.parent
STORAGE_DIR = BASE_DIR / "storage"
REPORT_DIR = STORAGE_DIR / "reports"
UPLOAD_DIR = STORAGE_DIR / "uploads"

for directory in (REPORT_DIR, UPLOAD_DIR):
    directory.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Excel 新旧表对比系统")
app.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")
templates = Jinja2Templates(directory=BASE_DIR / "templates")


@app.get("/")
async def index(request: Request):
    return templates.TemplateResponse(
        "index.html",
        {"request": request, "result": None, "error": None},
    )


@app.post("/compare")
async def compare(request: Request, old_file: UploadFile = File(...), new_file: UploadFile = File(...)):
    try:
        old_path = await _save_upload(old_file, "old")
        new_path = await _save_upload(new_file, "new")
        result = compare_workbooks(old_path, new_path)

        job_id = uuid4().hex
        report_path = REPORT_DIR / f"{job_id}.xlsx"
        write_diff_report(old_path, new_path, result, report_path)
        result["job_id"] = job_id

        return templates.TemplateResponse(
            "index.html",
            {"request": request, "result": result, "error": None},
        )
    except CompareError as exc:
        return templates.TemplateResponse(
            "index.html",
            {"request": request, "result": None, "error": str(exc)},
            status_code=400,
        )


@app.get("/download/{job_id}")
async def download(job_id: str):
    if not job_id.isalnum():
        raise HTTPException(status_code=404, detail="报告不存在")

    report_path = REPORT_DIR / f"{job_id}.xlsx"
    if not report_path.exists():
        raise HTTPException(status_code=404, detail="报告不存在")

    return FileResponse(
        report_path,
        filename=f"excel-diff-{job_id}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


async def _save_upload(upload: UploadFile, prefix: str) -> Path:
    filename = upload.filename or ""
    if not filename.lower().endswith(".xlsx"):
        raise CompareError("请上传 .xlsx 格式的 Excel 文件")

    target = UPLOAD_DIR / f"{prefix}-{uuid4().hex}.xlsx"
    content = await upload.read()
    if not content:
        raise CompareError("上传的 Excel 文件为空")

    target.write_bytes(content)
    return target
