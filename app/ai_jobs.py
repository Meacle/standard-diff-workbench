"""Batch semantic triage with cancel and failed-batch retry."""
from __future__ import annotations

from collections.abc import AsyncIterator
import asyncio
import threading
import uuid
from typing import Any

from app.db import merge_ai_assessment, upsert_row_review
from app.llm import (
    LLMConfigError,
    OVERVIEW_SYSTEM_PROMPT,
    TRIAGE_SYSTEM_PROMPT,
    complete_chat,
    format_triage_batch,
    parse_overview,
    parse_triage_items,
)

BATCH_SIZE = 10

_jobs: dict[str, threading.Event] = {}
_lock = threading.Lock()


def create_job() -> tuple[str, threading.Event]:
    job_id = uuid.uuid4().hex[:12]
    flag = threading.Event()
    with _lock:
        _jobs[job_id] = flag
    return job_id, flag


def cancel_job(job_id: str) -> bool:
    with _lock:
        flag = _jobs.get(job_id)
    if flag is None:
        return False
    flag.set()
    return True


def _excel_context(sheet: dict[str, Any], row: dict[str, Any]) -> dict[str, Any]:
    return {
        "sheet": sheet.get("label") or sheet.get("new_sheet") or sheet.get("old_sheet") or "",
        "category": row.get("category", ""),
        "key_display": row.get("key_display", ""),
        "status": row.get("status", ""),
        "changed_columns": row.get("changed_columns") or [],
        "old_cells": row.get("old_cells") or {},
        "new_cells": row.get("new_cells") or {},
    }


def _doc_context(clause: dict[str, Any]) -> dict[str, Any]:
    return {
        "old_clause_id": clause.get("old_clause_id"),
        "new_clause_id": clause.get("new_clause_id"),
        "title": clause.get("title", ""),
        "old_title": clause.get("old_title", ""),
        "new_title": clause.get("new_title", ""),
        "status": clause.get("status", ""),
        "old_content": clause.get("old_content", ""),
        "new_content": clause.get("new_content", ""),
        "old_page": clause.get("old_page", "—"),
        "new_page": clause.get("new_page", "—"),
    }


def collect_changed_items(comparison: dict[str, Any]) -> list[dict[str, Any]]:
    result = comparison.get("result") or {}
    mode = comparison.get("mode") or "excel"
    items: list[dict[str, Any]] = []
    if mode == "doc":
        for clause in result.get("clauses") or []:
            if clause.get("status") == "unchanged":
                continue
            items.append({"row_uid": clause.get("row_uid") or "", "context": _doc_context(clause)})
        return [item for item in items if item["row_uid"]]
    for sheet in result.get("sheets") or []:
        for row in sheet.get("rows") or []:
            if row.get("status") == "unchanged":
                continue
            uid = row.get("row_uid") or ""
            if not uid:
                continue
            items.append({"row_uid": uid, "context": _excel_context(sheet, row)})
    return items


def _chunk(items: list[dict[str, Any]], size: int) -> list[list[dict[str, Any]]]:
    return [items[index : index + size] for index in range(0, len(items), size)]


def _sse(payload: dict[str, Any]) -> str:
    import json

    return f"data: {json.dumps(payload, ensure_ascii=False)}\n\n"


async def stream_triage(
    comparison: dict[str, Any],
    base_url: str,
    api_key: str,
    model: str,
    retry_failed_only: bool = False,
) -> AsyncIterator[str]:
    comparison_id = comparison["id"]
    mode = comparison.get("mode") or "excel"
    stored = (comparison.get("result") or {}).get("ai_assessment") or {}
    stored_items = dict(stored.get("items") or {})
    failed_batches = {int(value) for value in (stored.get("failed_batches") or [])}
    all_items = collect_changed_items(comparison)
    batches = _chunk(all_items, BATCH_SIZE) or [[]]
    selected = []
    for index, batch in enumerate(batches, start=1):
        if retry_failed_only and failed_batches and index not in failed_batches:
            continue
        if batch:
            selected.append((index, batch))
    total = len(selected) or 1
    job_id, cancel_flag = create_job()
    yield _sse({"type": "job", "job_id": job_id, "batches": len(batches), "selected": len(selected)})

    new_failed: list[int] = [] if retry_failed_only else []
    if retry_failed_only:
        new_failed = [index for index in failed_batches if index not in {item[0] for item in selected}]

    try:
        for step, (batch_index, batch) in enumerate(selected, start=1):
            if cancel_flag.is_set():
                yield _sse({"type": "aborted", "message": "已中止，已完成的批次已保留"})
                break
            yield _sse({
                "type": "progress",
                "phase": "triage",
                "current": step,
                "total": total,
                "batch": batch_index,
                "message": f"正在分批分析差异 (第 {step}/{total} 批)",
            })
            prompt = format_triage_batch(mode, batch)
            try:
                raw = await complete_chat(
                    base_url,
                    api_key,
                    model,
                    [
                        {"role": "system", "content": TRIAGE_SYSTEM_PROMPT},
                        {"role": "user", "content": prompt},
                    ],
                )
                parsed = parse_triage_items(raw)
            except (LLMConfigError, Exception) as exc:
                message = str(exc)[:180]
                new_failed.append(batch_index)
                yield _sse({"type": "batch_error", "batch": batch_index, "message": message})
                continue
            by_uid = {item["row_uid"]: item for item in parsed if item.get("row_uid")}
            for source in batch:
                graded = by_uid.get(source["row_uid"])
                if not graded:
                    continue
                stored_items[source["row_uid"]] = {
                    "level": graded["level"],
                    "summary_cn": graded["summary_cn"],
                    "batch": batch_index,
                }
                if graded["summary_cn"]:
                    upsert_row_review(comparison_id, source["row_uid"], ai_summary=graded["summary_cn"])
            yield _sse({"type": "batch_done", "batch": batch_index, "count": len(by_uid)})
            await asyncio.sleep(0)
        else:
            if cancel_flag.is_set():
                yield _sse({"type": "aborted", "message": "已中止，已完成的批次已保留"})
            else:
                yield _sse({
                    "type": "progress",
                    "phase": "overview",
                    "current": total,
                    "total": total,
                    "message": "正在生成实验室四维评估总览...",
                })
                overview = await _build_overview(comparison, stored_items, base_url, api_key, model)
                assessment = _assessment(model, stored_items, new_failed, overview)
                merge_ai_assessment(comparison_id, assessment)
                yield _sse({"type": "done", "assessment": assessment})
                return
        assessment = _assessment(model, stored_items, sorted(set(new_failed)), stored.get("overview") or {})
        merge_ai_assessment(comparison_id, assessment)
        yield _sse({"type": "partial", "assessment": assessment, "failed_batches": assessment["failed_batches"]})
    finally:
        with _lock:
            _jobs.pop(job_id, None)


def _assessment(model: str, items: dict[str, Any], failed: list[int], overview: dict[str, Any]) -> dict[str, Any]:
    counts = {"SUBSTANTIVE": 0, "MINOR": 0, "NOISE": 0}
    for item in items.values():
        level = str(item.get("level") or "")
        if level in counts:
            counts[level] += 1
    return {
        "model": model,
        "items": items,
        "failed_batches": failed,
        "overview": overview,
        "stats": {
            "substantive": counts["SUBSTANTIVE"],
            "minor": counts["MINOR"],
            "noise": counts["NOISE"],
        },
    }


async def _build_overview(comparison, items, base_url, api_key, model) -> dict[str, str]:
    useful = [
        f"{uid} [{item.get('level')}] {item.get('summary_cn')}"
        for uid, item in items.items()
        if item.get("level") in {"SUBSTANTIVE", "MINOR"} and item.get("summary_cn")
    ]
    result = comparison.get("result") or {}
    foreword = (result.get("new_foreword") or {}).get("text") or (result.get("new_foreword") or {}).get("main_changes") or ""
    if not useful and not foreword:
        return {
            "conclusion": "本次差异未形成可评估的实质或一般性变更。",
            "scale": "仅编辑性修订",
            "direction": "未发现需要实验室调整方法的变更。",
            "equipment": "现有差异未显示需要新增设备或夹具。",
            "method": "现有差异未显示测试方法或限值变化。",
            "datasheet": "现有差异未显示条款号顺延。",
            "labeling": "现有差异未显示说明书或标签变化。",
            "foreword_crosscheck": "未提取到可对照的前言声明。",
        }
    prompt = "已分级变更：\n" + "\n".join(useful[:80])
    if foreword:
        prompt += "\n\n新版前言：\n" + foreword[:2500]
    try:
        raw = await complete_chat(
            base_url,
            api_key,
            model,
            [
                {"role": "system", "content": OVERVIEW_SYSTEM_PROMPT},
                {"role": "user", "content": prompt},
            ],
        )
        return parse_overview(raw)
    except LLMConfigError as exc:
        return {
            "conclusion": f"总览生成失败：{exc}",
            "scale": "局部加严",
            "direction": "",
            "equipment": "",
            "method": "",
            "datasheet": "",
            "labeling": "",
            "foreword_crosscheck": "",
        }
