"""HTTP routes for the standard and protocol library."""
from __future__ import annotations

from pathlib import Path
import json
import shutil
import uuid

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import Response, StreamingResponse
from pydantic import BaseModel, Field

from app.db import LIBRARY_DIR, get_api_config, get_comparison
from app.library_service import (
    apply_strictness_payload,
    build_aggregate_card,
    compare_documents,
    delete_clause_note,
    export_snapshot,
    import_snapshot,
    save_clause_note,
    suggest_revision_comparison,
    version_chain,
    delete_document,
    get_document,
    ingest_file,
    list_clauses,
    list_documents,
    penetrate_question,
    reextract_references,
    search_library,
    set_latest,
    update_document,
)
from app.llm import LLMConfigError, complete_chat, parse_json_object, stream_chat

router = APIRouter(prefix="/api/library", tags=["library"])


class LibraryUpdate(BaseModel):
    doc_type: str | None = None
    family_code: str | None = None
    standard_code: str | None = None
    version_label: str | None = None
    version_year: int | None = None
    title: str | None = None
    status: str | None = None
    tags: list[str] | None = None
    datasheet_ref: str | None = None
    report_template_status: str | None = None
    sop_ref: str | None = None
    last_checked_at: str | None = None
    revision_comparison_id: str | None = None
    supersedes_doc_id: str | None = None


class ClauseNoteBody(BaseModel):
    clause_id: int
    equipment_code: str = ""
    fixture_tip: str = ""
    fail_points: str = ""
    audit_note: str = ""


class AskRequest(BaseModel):
    question: str = Field(min_length=1)
    history: list[dict[str, str]] = Field(default_factory=list)
    aggregate: bool = True


class CompareRequest(BaseModel):
    doc_ids: list[str] = Field(min_length=2, max_length=4)
    query: str = Field(min_length=1)


def _sse(payload: dict) -> str:
    return f"data: {json.dumps(payload, ensure_ascii=False)}\n\n"


@router.get("/documents")
def library_documents():
    return {"items": list_documents()}


@router.post("/upload")
async def library_upload(
    files: list[UploadFile] = File(...),
    metadata_json: str = Form(default=""),
):
    overrides = {}
    if metadata_json.strip():
        try:
            loaded = json.loads(metadata_json)
        except json.JSONDecodeError as exc:
            raise HTTPException(status_code=400, detail="metadata_json 不是有效 JSON") from exc
        if isinstance(loaded, dict):
            overrides = loaded
    if not files:
        raise HTTPException(status_code=400, detail="请至少上传一份标准或协议文件")
    LIBRARY_DIR.mkdir(parents=True, exist_ok=True)
    saved = []
    for upload in files:
        name = upload.filename or "unnamed"
        ext = Path(name).suffix.lower()
        if ext not in {".pdf", ".docx", ".xlsx", ".xlsm"}:
            raise HTTPException(status_code=400, detail=f"不支持的文件类型：{name}")
        blob = await upload.read()
        if not blob:
            raise HTTPException(status_code=400, detail=f"文件为空：{name}")
        temp = LIBRARY_DIR / f"incoming_{uuid.uuid4().hex[:8]}{ext}"
        temp.write_bytes(blob)
        try:
            saved.append(ingest_file(temp, source_filename=name, overrides=overrides if len(files) == 1 else None))
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        finally:
            if temp.is_file():
                temp.unlink(missing_ok=True)
    return {"items": saved}


@router.patch("/documents/{doc_id}")
def library_update(doc_id: str, body: LibraryUpdate):
    try:
        return update_document(doc_id, body.model_dump(exclude_unset=True))
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None


@router.post("/documents/{doc_id}/reextract")
def library_reextract(doc_id: str):
    try:
        count = reextract_references(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None
    return {"ok": True, "clauses": count}


@router.post("/documents/{doc_id}/make-latest")
def library_make_latest(doc_id: str):
    try:
        return set_latest(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None


@router.delete("/documents/{doc_id}")
def library_delete(doc_id: str):
    try:
        delete_document(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None
    return {"ok": True, "id": doc_id}


@router.get("/documents/{doc_id}/chain")
def library_chain(doc_id: str):
    try:
        doc = get_document(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None
    linked = doc.get("revision_comparison_id") or suggest_revision_comparison(doc["standard_code"])
    return {"items": version_chain(doc_id), "revision_comparison_id": linked}


@router.post("/documents/{doc_id}/notes")
def library_save_note(doc_id: str, body: ClauseNoteBody):
    try:
        return save_clause_note(doc_id, body.clause_id, body.model_dump())
    except KeyError:
        raise HTTPException(status_code=404, detail="没有这条条款") from None


@router.delete("/documents/{doc_id}/notes/{clause_id}")
def library_delete_note(doc_id: str, clause_id: int):
    return {"ok": delete_clause_note(doc_id, clause_id)}


@router.post("/snapshot/export")
def library_export_snapshot(full: bool = False):
    payload = export_snapshot(full=full)
    name = "library-full.zip" if full else "library-light.zip"
    return Response(
        content=payload,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{name}"'},
    )


@router.post("/snapshot/import")
async def library_import_snapshot(file: UploadFile = File(...)):
    blob = await file.read()
    try:
        return import_snapshot(blob)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"快照无法导入：{str(exc)[:160]}") from exc


@router.get("/documents/{doc_id}/clauses")
def library_clauses(doc_id: str):
    try:
        get_document(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None
    return {"items": list_clauses(doc_id)}


@router.get("/search")
def library_search(q: str = "", latest_only: bool = True, family: str = ""):
    return {"items": search_library(q, latest_only=latest_only, family=family)}


@router.get("/documents/{doc_id}/pdf-page")
def library_pdf_page(doc_id: str, page: int, zoom: float = 1.6):
    try:
        doc = get_document(doc_id)
    except KeyError:
        raise HTTPException(status_code=404, detail="标准库中没有这份文档") from None
    if doc["file_ext"] != "pdf":
        raise HTTPException(status_code=400, detail="只有 PDF 可以按页预览")
    if page < 1:
        raise HTTPException(status_code=400, detail="页码超出范围")
    path = Path(doc["file_path"])
    if not path.is_file():
        raise HTTPException(status_code=404, detail="原始 PDF 已不在本地库中")
    zoom = min(3.0, max(0.6, float(zoom)))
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


@router.post("/archive/{comparison_id}")
def archive_comparison(comparison_id: str, side: str = "both"):
    comp = get_comparison(comparison_id)
    if comp is None:
        raise HTTPException(status_code=404, detail="未找到比对记录")
    sides = ["old", "new"] if side == "both" else [side]
    if any(item not in {"old", "new"} for item in sides):
        raise HTTPException(status_code=400, detail="side 只能是 old、new 或 both")
    saved = []
    for item in sides:
        path = Path(comp.get(f"{item}_file_path") or "")
        name = comp.get(f"{item}_filename") or path.name
        if not path.is_file():
            continue
        saved.append(ingest_file(path, source_filename=name))
    if not saved:
        raise HTTPException(status_code=400, detail="比对原件已不在本地，无法归档")
    return {"items": saved}


@router.post("/compare")
async def library_compare(body: CompareRequest):
    try:
        matrix = compare_documents(body.doc_ids, body.query)
    except KeyError:
        raise HTTPException(status_code=404, detail="有选中的文档不在标准库中") from None
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    cfg = get_api_config()
    if cfg.get("base_url") and cfg.get("model"):
        try:
            raw = await complete_chat(
                cfg["base_url"],
                cfg["api_key"],
                cfg["model"],
                [
                    {
                        "role": "system",
                        "content": (
                            "你只输出 JSON。字段 strictness_direction 只能是 "
                            "higher_is_stricter、lower_is_stricter 或 non_comparable。"
                            "制动距离、变形、间隙、偏差是越小越严；载荷、力值、循环次数、扭矩是越大越严。"
                            "方向不明时必须用 non_comparable，并在 reason 中说明需要核对上下限。"
                            "另给 reason 字符串。不要编造材料里没有的数值。"
                        ),
                    },
                    {"role": "user", "content": json.dumps(matrix, ensure_ascii=False)[:6000]},
                ],
            )
            matrix = apply_strictness_payload(matrix, parse_json_object(raw))
        except Exception:
            pass
    return matrix


@router.post("/compare/export")
def library_compare_export(body: CompareRequest):
    try:
        matrix = compare_documents(body.doc_ids, body.query)
    except KeyError:
        raise HTTPException(status_code=404, detail="有选中的文档不在标准库中") from None
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    from openpyxl import Workbook

    book = Workbook()
    sheet = book.active
    sheet.title = "横向对比"
    headers = ["维度"] + [f"{col['standard_code']} {col['version_label']}".strip() for col in matrix["columns"]]
    sheet.append(headers)
    for row in matrix["rows"]:
        sheet.append([row["dimension"]] + [row["cells"].get(col["doc_id"], "") for col in matrix["columns"]])
    if matrix.get("worst_case"):
        sheet.append(["最严苛", matrix["worst_case"].get("reason") or ""])
    from io import BytesIO

    buffer = BytesIO()
    book.save(buffer)
    return Response(
        content=buffer.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=\"library_compare.xlsx\""},
    )


def _ask_messages(question: str, history: list[dict[str, str]], bundle: dict) -> list[dict[str, str]]:
    evidence = []
    for hit in bundle["hits"]:
        evidence.append(
            "\n".join(
                [
                    f"引用标记：[{hit['citation']}]",
                    f"标准：{hit['standard_code']} {hit['version_label']} 状态：{hit['status']}",
                    f"条款：{hit['clause_no']} {hit['clause_title']}",
                    f"页码：{hit['page_start'] or '—'}",
                    hit["content"][:1800],
                ]
            )
        )
    system = (
        "你是 SGS 实验室的标准与协议问答助手。只根据给定条款原文回答，用严谨中文。"
        "每个事实句后必须使用给定的引用标记，格式如 [EN ISO 20957-1:2024 · 5.7.2 · P.14]。"
        "不得编造原文没有的限值、方法或条款。若材料不足，直接说明当前标准库中未检索到对应内容。"
    )
    if bundle["used_obsolete"]:
        system += " 材料含已作废版本。回答第一句必须写：注意：以下内容包含已作废版本，不能直接当作现行要求。"
    if bundle["latest_only"]:
        system += " 用户没有指定年份，材料只来自各标准的默认最新版。"
    missing = bundle.get("missing_standards") or []
    if missing:
        joined = "、".join(missing)
        system += (
            f" 本地标准库缺失这些被引用的标准号：{joined}。"
            "对它们只能写“本地标准库缺失该标准号”，禁止凭记忆编造力值、循环次数或判定限值。"
        )
    messages = [{"role": "system", "content": system}]
    for turn in history[-6:]:
        role = turn.get("role")
        content = str(turn.get("content") or "").strip()
        if role in {"user", "assistant"} and content:
            messages.append({"role": role, "content": content[:2000]})
    messages.append(
        {
            "role": "user",
            "content": f"问题：{question}\n\n条款材料：\n\n" + "\n\n---\n\n".join(evidence),
        }
    )
    return messages


@router.post("/ask")
async def library_ask(body: AskRequest):
    bundle = penetrate_question(body.question)
    card = build_aggregate_card(bundle) if body.aggregate else None

    async def events():
        notes = [hit.get("lab_note") for hit in bundle["hits"] if hit.get("lab_note")]
        yield _sse({
            "type": "meta",
            "missing_standards": bundle.get("missing_standards") or [],
            "aggregate": card,
            "lab_notes": notes,
            "latest_only": bundle["latest_only"],
        })
        citations = [
            {
                "token": hit["citation"],
                "doc_id": hit["doc_id"],
                "page": hit["page_start"] or hit["page_end"],
                "clause_no": hit["clause_no"],
                "file_ext": hit["file_ext"],
                "standard_code": hit["standard_code"],
                "version_label": hit["version_label"],
            }
            for hit in bundle["hits"]
        ]
        yield _sse({"type": "citations", "items": citations, "latest_only": bundle["latest_only"]})
        if not bundle["hits"]:
            text = "当前标准库中未检索到对应内容。"
            yield _sse({"type": "chunk", "text": text})
            yield _sse({"type": "done", "text": text})
            return
        cfg = get_api_config()
        if not cfg.get("base_url") or not cfg.get("model"):
            yield _sse({"type": "error", "message": "尚未配置 AI 接口。检索结果已返回，可先查看引用条款。"})
            return
        parts: list[str] = []
        if bundle["used_obsolete"]:
            warn = "注意：以下内容包含已作废版本，不能直接当作现行要求。\n\n"
            parts.append(warn)
            yield _sse({"type": "chunk", "text": warn})
        try:
            async for chunk in stream_chat(
                cfg["base_url"],
                cfg["api_key"],
                cfg["model"],
                _ask_messages(body.question, body.history, bundle),
            ):
                parts.append(chunk)
                yield _sse({"type": "chunk", "text": chunk})
        except LLMConfigError as exc:
            yield _sse({"type": "error", "message": str(exc)})
            return
        yield _sse({"type": "done", "text": "".join(parts)})

    return StreamingResponse(events(), media_type="text/event-stream", headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})
