"""FastAPI backend for Walmart Protocol Excel Diff Workbench (port 8001)."""
from __future__ import annotations

from contextlib import asynccontextmanager
import json
import os
from pathlib import Path
import re
import shutil
import threading
import time
from typing import Any
from urllib.parse import quote
import uuid
import webbrowser
import xml.etree.ElementTree as ET
from zipfile import BadZipFile
import zlib

try:
    from lxml.etree import XMLSyntaxError as LxmlSyntaxError
except ImportError:  # pragma: no cover
    LxmlSyntaxError = ET.ParseError

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl.utils.exceptions import InvalidFileException
from pydantic import BaseModel, Field

from app.ai_jobs import cancel_job, stream_triage
from app.db import (
    BASE_DIR,
    UPLOADS_DIR,
    delete_comparison,
    get_api_config,
    get_comparison,
    init_db,
    list_comparisons,
    save_api_config,
    save_comparison,
    update_comparison_result,
    upsert_row_review,
)
from app.diff_engine import run_workbook_diff
from app.doc_diff_engine import run_standard_doc_diff
from app.doc_parser import inspect_standard_document
from app.excel_exporter import export_diff_report_bytes, export_doc_diff_report_bytes
from app.excel_parser import inspect_workbook, match_sheets, parse_sheet_table
from app.library_routes import router as library_router
from app.llm import DEEPSEEK_PRESET, LLMConfigError, fetch_models, stream_interpret_diff
from app import updater
from app.word_report import build_word_report_bytes

STATIC_DIR = BASE_DIR / "static"
ALLOWED_EXTS = {".xlsx", ".xlsm"}
ALLOWED_DOC_EXTS = {".pdf", ".docx"}
SESSION_ID_RE = re.compile(r"^[a-f0-9]{12}$")
EXCEL_READ_ERRORS = (BadZipFile, InvalidFileException, ET.ParseError, LxmlSyntaxError, EOFError, zlib.error, KeyError, ValueError)
DOC_READ_ERRORS = (BadZipFile, ET.ParseError, LxmlSyntaxError, EOFError, zlib.error, KeyError, ValueError, OSError, RuntimeError)


def _open_browser_later(url: str) -> None:
    def _worker() -> None:
        time.sleep(1.1)
        try:
            webbrowser.open(url)
        except Exception:
            pass

    threading.Thread(target=_worker, daemon=True).start()


def _silent_update_check() -> None:
    time.sleep(2)
    try:
        if updater.get_config().get("auto_check", True):
            updater.check_update()
    except Exception:
        return


@asynccontextmanager
async def lifespan(_app: FastAPI):
    init_db()
    threading.Thread(target=_silent_update_check, daemon=True).start()
    open_url = os.environ.get("OPEN_BROWSER", "").strip()
    if open_url:
        _open_browser_later(open_url)
    yield


app = FastAPI(
    title="SGS 标准与协议管理系统",
    version="2.3.0",
    lifespan=lifespan,
)
app.include_router(library_router)


@app.exception_handler(Exception)
async def unhandled_exception_handler(_request: Request, exc: Exception):
    return JSONResponse(
        status_code=500,
        content={"detail": f"服务器内部处理异常，请稍后重试或检查 Excel 文件格式（{type(exc).__name__}: {str(exc)[:180]}）"},
    )


if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def _validate_excel_filename(filename: str | None, side_label: str) -> str:
    name = Path(filename or "").name.strip()
    if not name:
        raise HTTPException(status_code=400, detail=f"请上传{side_label} Excel 文件（支持 .xlsx / .xlsm）")
    ext = Path(name).suffix.lower()
    if ext == ".xls":
        raise HTTPException(
            status_code=400,
            detail=f"{side_label}文件“{name}”为旧版 .xls 格式，请先在 Excel 中另存为 .xlsx 或 .xlsm 后再上传",
        )
    if ext not in ALLOWED_EXTS:
        raise HTTPException(
            status_code=400,
            detail=f"{side_label}文件“{name}”格式不受支持，仅支持 .xlsx 或 .xlsm 文件",
        )
    return name


def _validate_doc_filename(filename: str | None, side_label: str) -> str:
    name = Path(filename or "").name.strip()
    if not name:
        raise HTTPException(status_code=400, detail=f"请上传{side_label}标准文档（支持 .pdf / .docx）")
    ext = Path(name).suffix.lower()
    if ext == ".doc":
        raise HTTPException(
            status_code=400,
            detail=f"{side_label}文件“{name}”为旧版 .doc 格式，请先在 Word 中另存为 .docx 或导出为 .pdf 后上传",
        )
    if ext not in ALLOWED_DOC_EXTS:
        raise HTTPException(
            status_code=400,
            detail=f"{side_label}文件“{name}”格式不受支持，仅支持 .pdf 或 .docx 标准文档",
        )
    return name


def _load_session_meta(session_id: str) -> dict[str, Any]:
    if not SESSION_ID_RE.fullmatch(str(session_id or "")):
        raise HTTPException(status_code=400, detail="无效的上传会话编号，请重新拖入新旧两份 Excel 文件")
    uploads_root = UPLOADS_DIR.resolve()
    meta_path = (uploads_root / session_id / "session.json").resolve()
    if meta_path.parent.parent != uploads_root or not meta_path.exists():
        raise HTTPException(status_code=404, detail="上传会话已失效或不存在，请重新拖入新旧两份 Excel 文件")
    return json.loads(meta_path.read_text(encoding="utf-8"))


# ---------------- Pydantic Request Schemas ----------------

class PreviewHeaderRequest(BaseModel):
    session_id: str
    side: str = Field(..., pattern="^(old|new)$")
    sheet_name: str
    header_row: int = Field(..., ge=1, le=200)
    ignore_hidden: bool = True


class SheetConfigItem(BaseModel):
    old_sheet: str | None = None
    new_sheet: str | None = None
    old_header_row: int | None = None
    new_header_row: int | None = None
    key_columns: list[str] = Field(default_factory=list)
    category_col: str | None = None
    enabled: bool = True


class CompareRequest(BaseModel):
    session_id: str
    sheet_configs: list[SheetConfigItem]
    ignore_whitespace: bool = True
    ignore_newlines: bool = True
    ignore_hidden: bool = True
    fuzzy_threshold: float = Field(default=0.72, ge=0.45, le=0.98)


class DocCompareRequest(BaseModel):
    session_id: str
    crop_header_footer: bool = True
    header_ratio: float = Field(default=0.08, ge=0.0, le=0.25)
    footer_ratio: float = Field(default=0.08, ge=0.0, le=0.25)
    skip_toc: bool = True
    ignore_whitespace: bool = True
    ignore_newlines: bool = True
    renumber_threshold: float = Field(default=0.68, ge=0.40, le=0.95)
    ignore_standard_years: bool = True
    ignore_layout_noise: bool = True
    frequency_filter: bool = True


class RecompareRequest(BaseModel):
    sheet_configs: list[SheetConfigItem] | None = None
    ignore_whitespace: bool = True
    ignore_newlines: bool = True
    ignore_hidden: bool = True
    fuzzy_threshold: float = Field(default=0.72, ge=0.45, le=0.98)
    # Standard doc mode options
    crop_header_footer: bool | None = None
    header_ratio: float | None = Field(default=None, ge=0.0, le=0.25)
    footer_ratio: float | None = Field(default=None, ge=0.0, le=0.25)
    skip_toc: bool | None = None
    renumber_threshold: float | None = Field(default=None, ge=0.40, le=0.95)
    ignore_standard_years: bool | None = None
    ignore_layout_noise: bool | None = None
    frequency_filter: bool | None = None


class ReviewUpdateRequest(BaseModel):
    tag: str | None = Field(default=None, pattern="^(|starred|reviewed)$")
    note: str | None = None


class ApiSettingsRequest(BaseModel):
    base_url: str = ""
    api_key: str = ""
    model: str = ""
    models: list[str] | None = None


class FetchModelsRequest(BaseModel):
    base_url: str
    api_key: str = ""


class TriageRequest(BaseModel):
    retry_failed_only: bool = False


class UpdateConfigRequest(BaseModel):
    repo: str | None = None
    branch: str | None = None
    auto_check: bool | None = None


# ---------------- Core Routes ----------------

@app.get("/")
def serve_index():
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        return JSONResponse({"ok": True, "message": "前端页面正在准备中"})
    return FileResponse(str(index_file))


@app.get("/api/health")
def health_check():
    return {"ok": True, "port": 8001, "version": updater.get_version()}


@app.post("/api/inspect")
async def inspect_uploaded_files(
    old_file: UploadFile = File(...),
    new_file: UploadFile = File(...),
    ignore_hidden: bool = True,
):
    old_name = _validate_excel_filename(old_file.filename, "旧版本（Baseline）")
    new_name = _validate_excel_filename(new_file.filename, "新版本（Target）")

    session_id = uuid.uuid4().hex[:12]
    session_dir = UPLOADS_DIR / session_id
    session_dir.mkdir(parents=True, exist_ok=True)

    old_ext = Path(old_name).suffix.lower()
    new_ext = Path(new_name).suffix.lower()
    old_path = session_dir / f"old{old_ext}"
    new_path = session_dir / f"new{new_ext}"

    try:
        old_bytes = await old_file.read()
        new_bytes = await new_file.read()
        if not old_bytes:
            raise HTTPException(status_code=400, detail="旧版本文件为空，请重新选择有效 Excel 文件")
        if not new_bytes:
            raise HTTPException(status_code=400, detail="新版本文件为空，请重新选择有效 Excel 文件")
        old_path.write_bytes(old_bytes)
        new_path.write_bytes(new_bytes)

        old_info = inspect_workbook(old_path, ignore_hidden=ignore_hidden)
        new_info = inspect_workbook(new_path, ignore_hidden=ignore_hidden)
        old_info["filename"] = old_name
        new_info["filename"] = new_name
        sheet_matches = match_sheets(old_info["sheets"], new_info["sheets"])
    except HTTPException:
        shutil.rmtree(session_dir, ignore_errors=True)
        raise
    except EXCEL_READ_ERRORS as exc:
        shutil.rmtree(session_dir, ignore_errors=True)
        raise HTTPException(
            status_code=400,
            detail=f"Excel 文件无法读取，请确认文件未损坏且未设置打开密码（详情：{str(exc)[:140]}）",
        ) from exc

    meta = {
        "session_id": session_id,
        "old_filename": old_name,
        "new_filename": new_name,
        "old_file_path": str(old_path),
        "new_file_path": str(new_path),
        "old_size": len(old_bytes),
        "new_size": len(new_bytes),
    }
    (session_dir / "session.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

    return {
        "session_id": session_id,
        "old": {**old_info, "size": len(old_bytes)},
        "new": {**new_info, "size": len(new_bytes)},
        "sheet_matches": sheet_matches,
    }


@app.post("/api/preview-header")
def preview_sheet_header(req: PreviewHeaderRequest):
    meta = _load_session_meta(req.session_id)
    file_path = meta["old_file_path"] if req.side == "old" else meta["new_file_path"]
    try:
        table = parse_sheet_table(
            file_path,
            req.sheet_name,
            header_row=req.header_row,
            ignore_hidden=req.ignore_hidden,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    return {
        "sheet_name": table["sheet_name"],
        "header_row": table["header_row"],
        "headers": table["headers"],
        "row_count": len(table["rows"]),
        "recommended_keys": table["recommended_keys"],
        "recommended_category_col": table["recommended_category_col"],
        "preview_rows": table["rows"][:5],
    }


@app.post("/api/compare")
def compare_workbooks(req: CompareRequest):
    meta = _load_session_meta(req.session_id)
    configs = [c.model_dump() for c in req.sheet_configs if c.enabled and (c.old_sheet or c.new_sheet)]
    if not configs:
        raise HTTPException(status_code=400, detail="请至少勾选一组需要对比的工作表（Sheet）")

    try:
        summary, result = run_workbook_diff(
            old_file_path=meta["old_file_path"],
            new_file_path=meta["new_file_path"],
            sheet_configs=configs,
            ignore_whitespace=req.ignore_whitespace,
            ignore_newlines=req.ignore_newlines,
            fuzzy_threshold=req.fuzzy_threshold,
            ignore_hidden=req.ignore_hidden,
        )
    except EXCEL_READ_ERRORS as exc:
        raise HTTPException(status_code=400, detail=f"解析比对失败：{str(exc)[:140]}") from exc

    # Copy uploaded files into an isolated per-comparison archive folder so deleting one record
    # never removes files referenced by another comparison created from the same inspect session.
    cid = uuid.uuid4().hex[:12]
    cmp_dir = UPLOADS_DIR / f"cmp_{cid}"
    cmp_dir.mkdir(parents=True, exist_ok=True)
    src_old = Path(meta["old_file_path"])
    src_new = Path(meta["new_file_path"])
    dst_old = cmp_dir / src_old.name
    dst_new = cmp_dir / src_new.name
    shutil.copy2(src_old, dst_old)
    shutil.copy2(src_new, dst_new)

    options = {
        "sheet_configs": configs,
        "ignore_whitespace": req.ignore_whitespace,
        "ignore_newlines": req.ignore_newlines,
        "ignore_hidden": req.ignore_hidden,
        "fuzzy_threshold": req.fuzzy_threshold,
    }
    save_comparison(
        old_filename=meta["old_filename"],
        new_filename=meta["new_filename"],
        old_file_path=str(dst_old),
        new_file_path=str(dst_new),
        options=options,
        summary=summary,
        result=result,
        comparison_id=cid,
    )
    return get_comparison(cid)


@app.post("/api/doc/inspect")
async def inspect_standard_docs(
    old_file: UploadFile = File(...),
    new_file: UploadFile = File(...),
    crop_header_footer: bool = True,
    header_ratio: float = 0.08,
    footer_ratio: float = 0.08,
    skip_toc: bool = True,
    frequency_filter: bool = True,
):
    old_name = _validate_doc_filename(old_file.filename, "旧版标准（Baseline）")
    new_name = _validate_doc_filename(new_file.filename, "新版标准（Target）")

    session_id = uuid.uuid4().hex[:12]
    session_dir = UPLOADS_DIR / session_id
    session_dir.mkdir(parents=True, exist_ok=True)

    old_ext = Path(old_name).suffix.lower()
    new_ext = Path(new_name).suffix.lower()
    old_path = session_dir / f"old{old_ext}"
    new_path = session_dir / f"new{new_ext}"

    try:
        old_bytes = await old_file.read()
        new_bytes = await new_file.read()
        if not old_bytes:
            raise HTTPException(status_code=400, detail="旧版标准文档为空，请重新选择有效文件")
        if not new_bytes:
            raise HTTPException(status_code=400, detail="新版标准文档为空，请重新选择有效文件")
        old_path.write_bytes(old_bytes)
        new_path.write_bytes(new_bytes)

        old_info = inspect_standard_document(
            old_path,
            crop_header_footer=crop_header_footer,
            header_ratio=header_ratio,
            footer_ratio=footer_ratio,
            skip_toc=skip_toc,
            frequency_filter=frequency_filter,
        )
        new_info = inspect_standard_document(
            new_path,
            crop_header_footer=crop_header_footer,
            header_ratio=header_ratio,
            footer_ratio=footer_ratio,
            skip_toc=skip_toc,
            frequency_filter=frequency_filter,
        )
        old_info["filename"] = old_name
        new_info["filename"] = new_name
    except HTTPException:
        shutil.rmtree(session_dir, ignore_errors=True)
        raise
    except DOC_READ_ERRORS as exc:
        shutil.rmtree(session_dir, ignore_errors=True)
        raise HTTPException(
            status_code=400,
            detail=f"标准文档解析失败：{str(exc)[:160]}",
        ) from exc

    meta = {
        "session_id": session_id,
        "mode": "doc",
        "old_filename": old_name,
        "new_filename": new_name,
        "old_file_path": str(old_path),
        "new_file_path": str(new_path),
        "old_size": len(old_bytes),
        "new_size": len(new_bytes),
    }
    (session_dir / "session.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

    return {
        "session_id": session_id,
        "old": {**old_info, "size": len(old_bytes)},
        "new": {**new_info, "size": len(new_bytes)},
    }


@app.post("/api/doc/compare")
def compare_standard_docs(req: DocCompareRequest):
    meta = _load_session_meta(req.session_id)
    try:
        summary, result = run_standard_doc_diff(
            old_file_path=meta["old_file_path"],
            new_file_path=meta["new_file_path"],
            crop_header_footer=req.crop_header_footer,
            header_ratio=req.header_ratio,
            footer_ratio=req.footer_ratio,
            skip_toc=req.skip_toc,
            ignore_whitespace=req.ignore_whitespace,
            ignore_newlines=req.ignore_newlines,
            renumber_threshold=req.renumber_threshold,
            ignore_standard_years=req.ignore_standard_years,
            ignore_layout_noise=req.ignore_layout_noise,
            frequency_filter=req.frequency_filter,
        )
    except DOC_READ_ERRORS as exc:
        raise HTTPException(status_code=400, detail=f"标准文档条款比对失败：{str(exc)[:160]}") from exc

    cid = uuid.uuid4().hex[:12]
    cmp_dir = UPLOADS_DIR / f"cmp_{cid}"
    cmp_dir.mkdir(parents=True, exist_ok=True)
    src_old = Path(meta["old_file_path"])
    src_new = Path(meta["new_file_path"])
    dst_old = cmp_dir / src_old.name
    dst_new = cmp_dir / src_new.name
    shutil.copy2(src_old, dst_old)
    shutil.copy2(src_new, dst_new)

    options = {
        "crop_header_footer": req.crop_header_footer,
        "header_ratio": req.header_ratio,
        "footer_ratio": req.footer_ratio,
        "skip_toc": req.skip_toc,
        "ignore_whitespace": req.ignore_whitespace,
        "ignore_newlines": req.ignore_newlines,
        "renumber_threshold": req.renumber_threshold,
        "ignore_standard_years": req.ignore_standard_years,
        "ignore_layout_noise": req.ignore_layout_noise,
        "frequency_filter": req.frequency_filter,
    }
    save_comparison(
        old_filename=meta["old_filename"],
        new_filename=meta["new_filename"],
        old_file_path=str(dst_old),
        new_file_path=str(dst_new),
        options=options,
        summary=summary,
        result=result,
        comparison_id=cid,
        mode="doc",
    )
    return get_comparison(cid)


@app.post("/api/comparisons/{comparison_id}/recompare")
def recompare_saved(comparison_id: str, req: RecompareRequest):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到该历史对比记录")

    old_path_str = comp.get("old_file_path") or ""
    new_path_str = comp.get("new_file_path") or ""
    old_path = Path(old_path_str) if old_path_str else None
    new_path = Path(new_path_str) if new_path_str else None
    if not old_path or not new_path or not old_path.is_file() or not new_path.is_file():
        raise HTTPException(status_code=400, detail="原始上传文件已被清理，无法重新解析，请重新上传文件进行对比")

    old_opts = comp.get("options") or {}
    if comp.get("mode") == "doc":
        crop = req.crop_header_footer if req.crop_header_footer is not None else old_opts.get("crop_header_footer", True)
        h_r = req.header_ratio if req.header_ratio is not None else old_opts.get("header_ratio", 0.08)
        f_r = req.footer_ratio if req.footer_ratio is not None else old_opts.get("footer_ratio", 0.08)
        s_toc = req.skip_toc if req.skip_toc is not None else old_opts.get("skip_toc", True)
        r_thr = req.renumber_threshold if req.renumber_threshold is not None else old_opts.get("renumber_threshold", 0.68)
        ignore_years = req.ignore_standard_years if req.ignore_standard_years is not None else old_opts.get("ignore_standard_years", True)
        ignore_layout = req.ignore_layout_noise if req.ignore_layout_noise is not None else old_opts.get("ignore_layout_noise", True)
        freq_filter = req.frequency_filter if req.frequency_filter is not None else old_opts.get("frequency_filter", True)
        try:
            summary, result = run_standard_doc_diff(
                old_file_path=old_path,
                new_file_path=new_path,
                crop_header_footer=crop,
                header_ratio=h_r,
                footer_ratio=f_r,
                skip_toc=s_toc,
                ignore_whitespace=req.ignore_whitespace,
                ignore_newlines=req.ignore_newlines,
                renumber_threshold=r_thr,
                ignore_standard_years=ignore_years,
                ignore_layout_noise=ignore_layout,
                frequency_filter=freq_filter,
            )
        except DOC_READ_ERRORS as exc:
            raise HTTPException(status_code=400, detail=f"标准文档重新比对失败：{str(exc)[:160]}") from exc
        options = {
            "crop_header_footer": crop,
            "header_ratio": h_r,
            "footer_ratio": f_r,
            "skip_toc": s_toc,
            "ignore_whitespace": req.ignore_whitespace,
            "ignore_newlines": req.ignore_newlines,
            "renumber_threshold": r_thr,
            "ignore_standard_years": ignore_years,
            "ignore_layout_noise": ignore_layout,
            "frequency_filter": freq_filter,
        }
        preserved = (comp.get("result") or {}).get("ai_assessment")
        if preserved:
            result["ai_assessment"] = preserved
        update_comparison_result(comparison_id, options=options, summary=summary, result=result)
        return get_comparison(comparison_id)

    configs = (
        [c.model_dump() for c in req.sheet_configs]
        if req.sheet_configs is not None
        else old_opts.get("sheet_configs") or []
    )
    if not configs:
        raise HTTPException(status_code=400, detail="缺少有效的工作表对比配置")

    try:
        summary, result = run_workbook_diff(
            old_file_path=old_path,
            new_file_path=new_path,
            sheet_configs=configs,
            ignore_whitespace=req.ignore_whitespace,
            ignore_newlines=req.ignore_newlines,
            fuzzy_threshold=req.fuzzy_threshold,
            ignore_hidden=req.ignore_hidden,
        )
    except EXCEL_READ_ERRORS as exc:
        raise HTTPException(status_code=400, detail=f"重新比对失败，请检查工作表或表头行设置（{str(exc)[:140]}）") from exc
    options = {
        "sheet_configs": configs,
        "ignore_whitespace": req.ignore_whitespace,
        "ignore_newlines": req.ignore_newlines,
        "ignore_hidden": req.ignore_hidden,
        "fuzzy_threshold": req.fuzzy_threshold,
    }
    update_comparison_result(comparison_id, options=options, summary=summary, result=result)
    return get_comparison(comparison_id)


@app.get("/api/comparisons")
def get_comparison_history(limit: int = 50):
    return {"items": list_comparisons(limit=limit)}


@app.get("/api/comparisons/{comparison_id}")
def get_comparison_detail(comparison_id: str):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到该对比记录，可能已被删除")
    return comp


@app.delete("/api/comparisons/{comparison_id}")
def remove_comparison(comparison_id: str):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到要删除的历史记录")
    delete_comparison(comparison_id)
    # Strictly remove only immediate child comparison/session directory inside UPLOADS_DIR
    uploads_root = UPLOADS_DIR.resolve()
    for key in ("old_file_path", "new_file_path"):
        p_str = comp.get(key) or ""
        if p_str:
            p = Path(p_str)
            try:
                target_dir = p.resolve().parent
                if target_dir.parent == uploads_root and target_dir != uploads_root:
                    shutil.rmtree(target_dir, ignore_errors=True)
                    break
            except Exception:
                pass
    return {"ok": True, "id": comparison_id}


@app.put("/api/comparisons/{comparison_id}/reviews/{row_uid:path}")
def save_row_review(comparison_id: str, row_uid: str, req: ReviewUpdateRequest):
    if get_comparison(comparison_id) is None:
        raise HTTPException(status_code=404, detail="对比记录不存在")
    return upsert_row_review(
        comparison_id=comparison_id,
        row_uid=row_uid,
        tag=req.tag,
        note=req.note,
    )


@app.get("/api/comparisons/{comparison_id}/export")
def export_comparison_excel(comparison_id: str):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到对比记录，无法导出报告")
    if comp.get("mode") == "doc":
        xlsx_bytes, filename = export_doc_diff_report_bytes(comp)
        fallback_ascii = "standard_doc_diff_report.xlsx"
    else:
        xlsx_bytes, filename = export_diff_report_bytes(comp)
        fallback_ascii = "protocol_diff_report.xlsx"
    quoted = quote(filename, safe="")
    headers = {
        "Content-Disposition": f"attachment; filename=\"{fallback_ascii}\"; filename*=UTF-8''{quoted}"
    }
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=headers,
    )


# ---------------- Optional AI Settings & Streaming Interpretation ----------------

@app.get("/api/settings/api")
def read_api_settings():
    cfg = get_api_config()
    return {
        "base_url": cfg["base_url"],
        "api_key": cfg["api_key"],
        "model": cfg["model"],
        "models": cfg["models"],
        "configured": bool(cfg["base_url"] and cfg["model"]),
        "updated_at": cfg["updated_at"],
    }


@app.put("/api/settings/api")
def write_api_settings(req: ApiSettingsRequest):
    saved = save_api_config(
        base_url=req.base_url,
        api_key=req.api_key,
        model=req.model,
        models=req.models,
    )
    return {**saved, "configured": bool(saved["base_url"] and saved["model"])}


@app.post("/api/settings/api/models")
async def refresh_api_models(req: FetchModelsRequest):
    try:
        models = await fetch_models(req.base_url, req.api_key)
    except LLMConfigError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    cfg = get_api_config()
    if cfg["base_url"] == req.base_url.strip():
        save_api_config(
            base_url=req.base_url,
            api_key=req.api_key or cfg["api_key"],
            model=cfg["model"] or (models[0] if models else ""),
            models=models,
        )
    return {"models": models}


def _find_row_context(comp: dict[str, Any], row_uid: str) -> dict[str, Any] | None:
    if comp.get("mode") == "doc":
        for cl in (comp.get("result") or {}).get("clauses") or []:
            if cl.get("row_uid") == row_uid:
                return {
                    "old_clause_id": cl.get("old_clause_id"),
                    "new_clause_id": cl.get("new_clause_id"),
                    "title": cl.get("title", ""),
                    "old_title": cl.get("old_title", ""),
                    "new_title": cl.get("new_title", ""),
                    "status": cl.get("status", ""),
                    "content_changed": cl.get("content_changed", False),
                    "old_content": cl.get("old_content", ""),
                    "new_content": cl.get("new_content", ""),
                    "old_page": cl.get("old_page", "—"),
                    "new_page": cl.get("new_page", "—"),
                }
        return None
    for sh in (comp.get("result") or {}).get("sheets") or []:
        for row in sh.get("rows") or []:
            if row.get("row_uid") == row_uid:
                return {
                    "sheet": sh.get("label") or sh.get("new_sheet") or sh.get("old_sheet") or "",
                    "category": row.get("category", ""),
                    "key_display": row.get("key_display", ""),
                    "status": row.get("status", ""),
                    "changed_columns": row.get("changed_columns") or [],
                    "old_cells": row.get("old_cells") or {},
                    "new_cells": row.get("new_cells") or {},
                }
    return None


@app.post("/api/comparisons/{comparison_id}/rows/{row_uid:path}/ai-interpret")
async def interpret_diff_row_stream(comparison_id: str, row_uid: str):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到对比记录")

    row_ctx = _find_row_context(comp, row_uid)
    if row_ctx is None:
        raise HTTPException(status_code=404, detail="未找到指定的差异条目")

    cfg = get_api_config()
    if not cfg.get("base_url") or not cfg.get("model"):
        raise HTTPException(
            status_code=400,
            detail="尚未配置 AI 接口：请先点击右上角【API 设置】填写 Base URL 与模型名称（不配置完全不影响核心对比与导出功能）",
        )

    comp_mode = comp.get("mode") or "excel"

    async def event_generator():
        accumulated: list[str] = []
        try:
            async for chunk in stream_interpret_diff(
                base_url=cfg["base_url"],
                api_key=cfg["api_key"],
                model=cfg["model"],
                row_context=row_ctx,
                mode=comp_mode,
            ):
                accumulated.append(chunk)
                yield f"data: {json.dumps({'type': 'chunk', 'text': chunk}, ensure_ascii=False)}\n\n"
            full_text = "".join(accumulated).strip()
            if full_text:
                upsert_row_review(comparison_id, row_uid, ai_summary=full_text)
            yield f"data: {json.dumps({'type': 'done', 'text': full_text}, ensure_ascii=False)}\n\n"
        except LLMConfigError as exc:
            yield f"data: {json.dumps({'type': 'error', 'message': str(exc)}, ensure_ascii=False)}\n\n"
        except Exception as exc:
            yield f"data: {json.dumps({'type': 'error', 'message': f'AI 解读中断：{str(exc)[:140]}'}, ensure_ascii=False)}\n\n"

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "X-Accel-Buffering": "no",
        },
    )


def _require_ai_config() -> dict[str, Any]:
    cfg = get_api_config()
    if not cfg.get("base_url") or not cfg.get("model"):
        raise HTTPException(
            status_code=400,
            detail="尚未配置 AI 接口：请先点击右上角【API 设置】填写 Base URL 与模型名称（不配置完全不影响核心对比与导出功能）",
        )
    return cfg


@app.get("/api/settings/api/presets")
def api_presets():
    return {"presets": [DEEPSEEK_PRESET]}


@app.post("/api/comparisons/{comparison_id}/ai-triage")
async def triage_comparison(comparison_id: str, req: TriageRequest):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到对比记录")
    cfg = _require_ai_config()

    async def event_generator():
        try:
            async for frame in stream_triage(
                comp,
                base_url=cfg["base_url"],
                api_key=cfg["api_key"],
                model=cfg["model"],
                retry_failed_only=req.retry_failed_only,
            ):
                yield frame
        except Exception as exc:
            yield f"data: {json.dumps({'type': 'error', 'message': f'AI 分级中断：{str(exc)[:160]}'}, ensure_ascii=False)}\n\n"

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.post("/api/comparisons/{comparison_id}/ai-triage/cancel")
def cancel_triage(comparison_id: str, job_id: str):
    if get_comparison(comparison_id) is None:
        raise HTTPException(status_code=404, detail="未找到对比记录")
    return {"ok": cancel_job(job_id), "job_id": job_id}


@app.get("/api/comparisons/{comparison_id}/export-docx")
def export_comparison_word(comparison_id: str):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到对比记录，无法导出 Word 报告")
    try:
        payload, filename = build_word_report_bytes(comp)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Word 报告生成失败：{str(exc)[:160]}") from exc
    quoted = quote(filename, safe="")
    return Response(
        content=payload,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f"attachment; filename=\"revision_ai_report.docx\"; filename*=UTF-8''{quoted}"},
    )


@app.get("/api/comparisons/{comparison_id}/pdf-page")
def render_pdf_page(comparison_id: str, side: str, page: int, zoom: float = 1.6):
    if side not in {"old", "new"}:
        raise HTTPException(status_code=400, detail="side 只能是 old 或 new")
    if page < 1 or page > 5000:
        raise HTTPException(status_code=400, detail="页码超出范围")
    zoom = min(3.0, max(0.6, float(zoom)))
    comp = get_comparison(comparison_id)
    if comp is None or (comp.get("mode") or "") != "doc":
        raise HTTPException(status_code=404, detail="未找到标准文档对比记录")
    path = Path(comp.get("old_file_path") if side == "old" else comp.get("new_file_path") or "")
    if path.suffix.lower() != ".pdf" or not path.is_file():
        raise HTTPException(status_code=400, detail="该侧不是可预览的 PDF 原件")
    import pymupdf

    document = pymupdf.open(str(path))
    try:
        if page > len(document):
            raise HTTPException(status_code=400, detail=f"PDF 只有 {len(document)} 页")
        pixmap = document[page - 1].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        image = pixmap.tobytes("jpeg")
    finally:
        document.close()
    return Response(content=image, media_type="image/jpeg", headers={"Cache-Control": "private, max-age=300"})


@app.get("/api/update/status")
def update_status():
    return updater.get_status()


@app.post("/api/update/check")
def update_check():
    return updater.check_update()


@app.put("/api/update/config")
def update_config(req: UpdateConfigRequest):
    try:
        saved = updater.save_config(req.model_dump(exclude_none=True))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    return saved


@app.post("/api/update/apply")
def update_apply():
    try:
        return updater.apply_update(spawn_restart=True)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)[:200]) from exc
