"""Optional OpenAI-compatible streaming AI change interpreter with Chinese error translation."""
from __future__ import annotations

from collections.abc import AsyncIterator
import json
import re
from typing import Any

import httpx


class LLMConfigError(Exception):
    """Raised when API configuration is missing or upstream returns a user-actionable error."""


SYSTEM_PROMPT = """你是一位资深的轻工产品第三方检测实验室（如 SGS）技术专家，熟悉沃尔玛（Walmart）各类产品测试协议（Protocol）换版评估。
请仅基于用户提供的这一条新旧版本差异原文，用简明、专业、无废话的中文输出以下两部分（总字数控制在 220 字以内）：

1. **实质改了什么**：先明确给出定性结论（【加严】/【放宽】/【新增要求】/【取消要求】/【仅措辞或引用更新】），再用 1-2 句话点出关键数值、方法标准号或适用范围的具体变化。
2. **测试执行注意点**：列出 1-3 条对实验室实际测试操作、样机数量、判定限值、标签核对或客户沟通的具体注意事项。

严禁编造原文中不存在的条款或数值。"""

DOC_SYSTEM_PROMPT = """你是一位资深的 ISO / GB / ASTM 轻工产品检测标准专家，负责第三方实验室（如 SGS / CNAS 认可实验室）的标准换版方法验证与技术评审。
请仅基于用户提供的这一条新旧标准条款原文，用专业、克制、无废话的中文输出以下两部分（总字数控制在 260 字以内）：

1. **变更性质定性**：明确指出属于【实质性技术变更（加严 / 放宽 / 新增测试要求 / 取消要求）】还是【仅编辑性修改 / 条款编号顺延】，并精准列明力值、测试次数、尺寸公差、温湿度或引用标准号等具体数值变动。
2. **实验室测试执行与设备影响**：简明评估对现有测试设备量程、工装夹具、判定方法、作业指导书（SOP）或实验室换版方法验证（CNAS 变更确认）有无实际影响及应对建议。

严禁编造原文中不存在的条款号或数值。"""


def normalize_base_url(base_url: str) -> str:
    return str(base_url or "").strip().rstrip("/")


def translate_http_error(exc_or_status: Any, body: str = "") -> str:
    """Translate HTTP status codes or httpx exceptions into plain Chinese instructions."""
    if isinstance(exc_or_status, int):
        code = exc_or_status
        detail = ""
        if body:
            try:
                parsed = json.loads(body)
                msg = (parsed.get("error") or {}).get("message") or parsed.get("message") or ""
                if msg:
                    detail = f"（{str(msg)[:120]}）"
            except Exception:
                pass
        if code in (401, 403):
            return f"API Key 无效或无权访问该模型，请在右上角【API 设置】检查密钥{detail}"
        if code == 404:
            return f"接口地址或所选模型不存在，请检查 Base URL（通常以 /v1 结尾）与模型名称{detail}"
        if code == 429:
            return f"API 请求频率超限或账户余额不足，请稍后重试或检查配额{detail}"
        if code >= 500:
            return f"上游大模型服务暂时不可用（HTTP {code}），请稍后重试{detail}"
        return f"API 请求被拒绝（HTTP {code}）{detail}"

    if isinstance(exc_or_status, httpx.TimeoutException):
        return "AI 响应超时，请检查网络连接或换用响应更快的模型后重试"
    if isinstance(exc_or_status, httpx.ConnectError):
        return "无法连接到 API 服务器，请检查 Base URL 是否正确、本地服务是否启动或网络代理设置"
    return f"调用 AI 接口失败：{str(exc_or_status)[:160]}"


def _build_headers(api_key: str) -> dict[str, str]:
    headers = {"Content-Type": "application/json"}
    key = str(api_key or "").strip()
    if key:
        headers["Authorization"] = f"Bearer {key}"
    return headers


async def fetch_models(
    base_url: str,
    api_key: str,
    transport: httpx.AsyncBaseTransport | None = None,
) -> list[str]:
    """Fetch available model IDs from an OpenAI-compatible /models endpoint."""
    url_base = normalize_base_url(base_url)
    if not url_base:
        raise LLMConfigError("请先填写有效的 Base URL（例如 https://api.openai.com/v1）")

    url = f"{url_base}/models"
    client_kwargs: dict[str, Any] = {"timeout": httpx.Timeout(20.0)}
    if transport is not None:
        client_kwargs["transport"] = transport

    try:
        async with httpx.AsyncClient(**client_kwargs) as client:
            resp = await client.get(url, headers=_build_headers(api_key))
    except httpx.HTTPError as exc:
        raise LLMConfigError(translate_http_error(exc)) from exc

    if resp.status_code >= 400:
        raise LLMConfigError(translate_http_error(resp.status_code, resp.text))

    try:
        payload = resp.json()
    except Exception as exc:
        raise LLMConfigError("模型列表返回格式不是有效 JSON，请检查 Base URL 是否指向兼容 OpenAI 的接口") from exc

    raw_list = payload.get("data") if isinstance(payload, dict) else payload
    if not isinstance(raw_list, list):
        raise LLMConfigError("未能从接口响应中解析出模型列表，请手动输入模型 ID")

    ids = sorted({str(item["id"]).strip() for item in raw_list if isinstance(item, dict) and item.get("id")})
    return ids


def _format_user_prompt(row_context: dict[str, Any]) -> str:
    status_map = {"modified": "修改项", "added": "新增项", "deleted": "删除项"}
    status_label = status_map.get(row_context.get("status", ""), row_context.get("status", ""))
    lines = [
        f"工作表：{row_context.get('sheet', '')}",
        f"所属大类：{row_context.get('category', '') or '无'}",
        f"测试项 / 主键：{row_context.get('key_display', '')}",
        f"变更类型：{status_label}",
    ]
    changed_cols = row_context.get("changed_columns") or []
    old_cells = row_context.get("old_cells") or {}
    new_cells = row_context.get("new_cells") or {}

    if row_context.get("status") == "modified" and changed_cols:
        lines.append("\n【发生变化的列对照】")
        for col in changed_cols:
            lines.append(f"- 列名：{col}")
            lines.append(f"  旧版：{old_cells.get(col, '（空）') or '（空）'}")
            lines.append(f"  新版：{new_cells.get(col, '（空）') or '（空）'}")
    elif row_context.get("status") == "added":
        lines.append("\n【新版完整条目内容】")
        for col, val in new_cells.items():
            if str(val or "").strip():
                lines.append(f"- {col}：{val}")
    else:
        lines.append("\n【旧版被删条目内容】")
        for col, val in old_cells.items():
            if str(val or "").strip():
                lines.append(f"- {col}：{val}")

    return "\n".join(lines)


def _format_doc_user_prompt(row_context: dict[str, Any]) -> str:
    status_map = {
        "modified": "条款内容修改",
        "added": "新增条款",
        "deleted": "删除条款",
        "renumbered": "条款编号顺延/改号（含微调）" if row_context.get("content_changed") else "条款编号顺延/改号",
    }
    status_label = status_map.get(row_context.get("status", ""), row_context.get("status", ""))
    old_title = row_context.get("old_title") or ""
    new_title = row_context.get("new_title") or ""
    title_line = (
        f"条款标题：{old_title} → {new_title}"
        if (old_title and new_title and old_title != new_title)
        else f"条款标题：{row_context.get('title') or '（无）'}"
    )
    old_c = str(row_context.get("old_content") or "（无）")
    new_c = str(row_context.get("new_content") or "（无）")
    if len(old_c) > 3500:
        old_c = old_c[:3500] + "\n…[正文过长已截断]"
    if len(new_c) > 3500:
        new_c = new_c[:3500] + "\n…[正文过长已截断]"

    lines = [
        f"旧版条款号：{row_context.get('old_clause_id') or '（无）'}（页码：{row_context.get('old_page') or '—'}）",
        f"新版条款号：{row_context.get('new_clause_id') or '（无）'}（页码：{row_context.get('new_page') or '—'}）",
        title_line,
        f"变更类型：{status_label}",
        "",
        "【旧版原文】",
        old_c,
        "",
        "【新版原文】",
        new_c,
    ]
    return "\n".join(lines)


async def stream_interpret_diff(
    base_url: str,
    api_key: str,
    model: str,
    row_context: dict[str, Any],
    mode: str = "excel",
    transport: httpx.AsyncBaseTransport | None = None,
) -> AsyncIterator[str]:
    """Stream AI change interpretation text chunks for a single Protocol row or Standard clause."""
    url_base = normalize_base_url(base_url)
    model_id = str(model or "").strip()
    if not url_base or not model_id:
        raise LLMConfigError("尚未完成 API 配置：请先点击右上角【API 设置】填写 Base URL 并选择模型（核心对比功能不受影响）")

    sys_prompt = DOC_SYSTEM_PROMPT if mode == "doc" else SYSTEM_PROMPT
    user_prompt = _format_doc_user_prompt(row_context) if mode == "doc" else _format_user_prompt(row_context)

    url = f"{url_base}/chat/completions"
    body = build_chat_body(
        model_id,
        [
            {"role": "system", "content": sys_prompt},
            {"role": "user", "content": user_prompt},
        ],
        stream=True,
        temperature=0.2,
    )

    client_kwargs: dict[str, Any] = {"timeout": httpx.Timeout(connect=15.0, read=120.0, write=15.0, pool=15.0)}
    if transport is not None:
        client_kwargs["transport"] = transport

    try:
        async with httpx.AsyncClient(**client_kwargs) as client:
            async with client.stream("POST", url, headers=_build_headers(api_key), json=body) as resp:
                if resp.status_code >= 400:
                    err_text = (await resp.aread()).decode("utf-8", errors="ignore")
                    raise LLMConfigError(translate_http_error(resp.status_code, err_text))

                ctype = (resp.headers.get("content-type") or "").lower()
                if "application/json" in ctype:
                    raw = (await resp.aread()).decode("utf-8", errors="ignore")
                    data = json.loads(raw)
                    if isinstance(data, dict) and data.get("error"):
                        raise LLMConfigError(translate_http_error(400, raw))
                    message = ((data.get("choices") or [{}])[0]).get("message") or {}
                    content = message_visible_text(message)
                    if content:
                        yield content
                    return

                async for line in resp.aiter_lines():
                    line = line.strip()
                    if not line or not line.startswith("data:"):
                        continue
                    data_str = line[5:].strip()
                    if data_str == "[DONE]":
                        break
                    try:
                        chunk_obj = json.loads(data_str)
                    except json.JSONDecodeError:
                        continue
                    if isinstance(chunk_obj, dict) and chunk_obj.get("error"):
                        raise LLMConfigError(translate_http_error(400, data_str))
                    choices = chunk_obj.get("choices") or []
                    if not choices:
                        continue
                    delta = choices[0].get("delta") or choices[0].get("message") or {}
                    text_part = message_visible_text(delta)
                    if text_part:
                        yield text_part
    except LLMConfigError:
        raise
    except httpx.HTTPError as exc:
        raise LLMConfigError(translate_http_error(exc)) from exc


DEEPSEEK_PRESET = {
    "id": "deepseek",
    "label": "DeepSeek 官方",
    "base_url": "https://api.deepseek.com",
    "models": ["deepseek-chat", "deepseek-reasoner"],
}

TRIAGE_LEVELS = ("SUBSTANTIVE", "MINOR", "NOISE")

TRIAGE_SYSTEM_PROMPT = """你是第三方检测实验室的标准换版技术负责人。请只根据用户给出的差异批次，为每一条差异输出严格 JSON，不要 Markdown。
JSON 结构：{"items":[{"row_uid":"原样返回","level":"SUBSTANTIVE|MINOR|NOISE","summary_cn":"一句中文"}]}
level 只能是：
- SUBSTANTIVE：测试方法、力值/尺寸/周期限值、样品配置、合格判定，或新增/删除测试项。
- MINOR：补充解释或范围说明微调，不改变核心测试严苛度。
- NOISE：页眉页脚残留、标准年代号更新、拼写/语法/编号格式微调。
summary_cn 必须说清旧版要求 vs 新版要求，以及加严、放宽或新增。不得编造原文没有的数值。"""

OVERVIEW_SYSTEM_PROMPT = """你是第三方检测实验室的标准换版技术负责人。根据已经分级的变更摘要和官方前言，输出严格 JSON，不要 Markdown。
JSON 结构：
{"conclusion":"一句话定性","scale":"大改|局部加严|仅编辑性修订","direction":"核心变化方向",
 "equipment":"设备与工装夹具影响","method":"测试方法与判定限值变化",
 "datasheet":"原始记录与报告模板影响","labeling":"说明书与标签要求变化",
 "foreword_crosscheck":"前言官方声明与正文实质修改是否一致，指出前言未提及的隐蔽变更"}
不得编造输入中不存在的条款或数值。若信息不足，明确写“现有差异未显示”。"""


def is_reasoner_model(model: str) -> bool:
    name = str(model or "").strip().lower()
    return "reasoner" in name or name.endswith("-r1") or "/r1" in name


def message_visible_text(message: dict[str, Any] | None) -> str:
    """Use the answer text. Ignore DeepSeek R1 reasoning_content so it is not parsed as the answer."""
    if not isinstance(message, dict):
        return ""
    content = message.get("content")
    if isinstance(content, list):
        parts = []
        for block in content:
            if isinstance(block, dict):
                parts.append(str(block.get("text") or ""))
            else:
                parts.append(str(block or ""))
        content = "".join(parts)
    text = str(content or "").strip()
    if text:
        return text
    return ""


def build_chat_body(
    model: str,
    messages: list[dict[str, str]],
    stream: bool = False,
    temperature: float | None = 0.1,
) -> dict[str, Any]:
    """Reasoner models reject temperature and response_format. Chat models keep a low temperature."""
    body: dict[str, Any] = {
        "model": str(model or "").strip(),
        "stream": bool(stream),
        "messages": messages,
    }
    if not is_reasoner_model(model) and temperature is not None:
        body["temperature"] = temperature
    return body


def parse_json_object(text: str) -> dict[str, Any]:
    raw = str(text or "").strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.IGNORECASE)
    raw = re.sub(r"\s*```$", "", raw)
    start = raw.find("{")
    end = raw.rfind("}")
    if start < 0 or end <= start:
        raise LLMConfigError("模型没有返回可解析的 JSON")
    try:
        data = json.loads(raw[start : end + 1])
    except json.JSONDecodeError as exc:
        raise LLMConfigError("模型返回的 JSON 无法解析") from exc
    if not isinstance(data, dict):
        raise LLMConfigError("模型返回的 JSON 不是对象")
    return data


def parse_triage_items(text: str) -> list[dict[str, str]]:
    data = parse_json_object(text)
    raw_items = data.get("items") or data.get("results") or []
    if not isinstance(raw_items, list):
        raise LLMConfigError("分级结果缺少 items 数组")
    parsed: list[dict[str, str]] = []
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        level = str(item.get("level") or "").strip().upper()
        if level not in TRIAGE_LEVELS:
            level = "MINOR"
        parsed.append(
            {
                "row_uid": str(item.get("row_uid") or "").strip(),
                "level": level,
                "summary_cn": str(item.get("summary_cn") or "").strip(),
            }
        )
    return parsed


def parse_overview(text: str) -> dict[str, str]:
    data = parse_json_object(text)
    keys = (
        "conclusion",
        "scale",
        "direction",
        "equipment",
        "method",
        "datasheet",
        "labeling",
        "foreword_crosscheck",
    )
    overview = {key: str(data.get(key) or "").strip() for key in keys}
    if overview["scale"] not in {"大改", "局部加严", "仅编辑性修订"}:
        overview["scale"] = "局部加严" if overview["conclusion"] else "仅编辑性修订"
    return overview


def _clip(text: str, limit: int = 1200) -> str:
    value = str(text or "").strip()
    if len(value) <= limit:
        return value or "（空）"
    return value[:limit] + "…[已截断]"


def format_triage_batch(mode: str, batch: list[dict[str, Any]]) -> str:
    blocks = [f"比对模式：{'标准文档' if mode == 'doc' else 'Excel Protocol'}", ""]
    for item in batch:
        ctx = item.get("context") or {}
        blocks.append(f"row_uid: {item.get('row_uid')}")
        if mode == "doc":
            blocks.append(
                f"条款：旧 {ctx.get('old_clause_id') or '无'} / 新 {ctx.get('new_clause_id') or '无'} / {ctx.get('status')}"
            )
            blocks.append(f"旧标题：{_clip(ctx.get('old_title') or ctx.get('title') or '', 180)}")
            blocks.append(f"新标题：{_clip(ctx.get('new_title') or ctx.get('title') or '', 180)}")
            blocks.append(f"旧文：{_clip(ctx.get('old_content') or '')}")
            blocks.append(f"新文：{_clip(ctx.get('new_content') or '')}")
        else:
            blocks.append(f"条目：{ctx.get('key_display') or ''} / {ctx.get('status')} / 表 {ctx.get('sheet') or ''}")
            old_cells = ctx.get("old_cells") or {}
            new_cells = ctx.get("new_cells") or {}
            cols = ctx.get("changed_columns") or list(dict.fromkeys([*old_cells.keys(), *new_cells.keys()]))
            for col in cols[:8]:
                blocks.append(f"- {col} 旧：{_clip(old_cells.get(col, ''), 300)} 新：{_clip(new_cells.get(col, ''), 300)}")
        blocks.append("")
    return "\n".join(blocks)


async def complete_chat(
    base_url: str,
    api_key: str,
    model: str,
    messages: list[dict[str, str]],
    transport: httpx.AsyncBaseTransport | None = None,
    temperature: float | None = 0.1,
) -> str:
    url_base = normalize_base_url(base_url)
    model_id = str(model or "").strip()
    if not url_base or not model_id:
        raise LLMConfigError("尚未完成 API 配置：请先点击右上角【API 设置】填写 Base URL 并选择模型（核心对比功能不受影响）")
    url = f"{url_base}/chat/completions"
    body = build_chat_body(model_id, messages, stream=False, temperature=temperature)
    client_kwargs: dict[str, Any] = {"timeout": httpx.Timeout(connect=15.0, read=180.0, write=20.0, pool=15.0)}
    if transport is not None:
        client_kwargs["transport"] = transport
    try:
        async with httpx.AsyncClient(**client_kwargs) as client:
            resp = await client.post(url, headers=_build_headers(api_key), json=body)
    except httpx.HTTPError as exc:
        raise LLMConfigError(translate_http_error(exc)) from exc
    if resp.status_code >= 400:
        raise LLMConfigError(translate_http_error(resp.status_code, resp.text))
    try:
        data = resp.json()
    except Exception as exc:
        raise LLMConfigError("AI 返回的不是 JSON") from exc
    if isinstance(data, dict) and data.get("error"):
        raise LLMConfigError(translate_http_error(400, resp.text))
    message = ((data.get("choices") or [{}])[0]).get("message") or {}
    text = message_visible_text(message)
    if not text:
        # Reasoner may place the only JSON in reasoning_content when content is empty.
        text = str(message.get("reasoning_content") or "").strip()
    if not text:
        raise LLMConfigError("AI 没有返回正文")
    return text


async def stream_chat(
    base_url: str,
    api_key: str,
    model: str,
    messages: list[dict[str, str]],
    transport: httpx.AsyncBaseTransport | None = None,
) -> AsyncIterator[str]:
    """Stream a chat completion. Reasoner reasoning_content is not yielded as the answer."""
    url_base = normalize_base_url(base_url)
    model_id = str(model or "").strip()
    if not url_base or not model_id:
        raise LLMConfigError("尚未完成 API 配置：请先在【API 设置】填写 Base URL 并选择模型")
    url = f"{url_base}/chat/completions"
    body = build_chat_body(model_id, messages, stream=True, temperature=0.2)
    client_kwargs: dict[str, Any] = {"timeout": httpx.Timeout(connect=15.0, read=180.0, write=20.0, pool=15.0)}
    if transport is not None:
        client_kwargs["transport"] = transport
    try:
        async with httpx.AsyncClient(**client_kwargs) as client:
            async with client.stream("POST", url, headers=_build_headers(api_key), json=body) as resp:
                if resp.status_code >= 400:
                    err_text = (await resp.aread()).decode("utf-8", errors="ignore")
                    raise LLMConfigError(translate_http_error(resp.status_code, err_text))
                ctype = (resp.headers.get("content-type") or "").lower()
                if "application/json" in ctype:
                    raw = (await resp.aread()).decode("utf-8", errors="ignore")
                    data = json.loads(raw)
                    if isinstance(data, dict) and data.get("error"):
                        raise LLMConfigError(translate_http_error(400, raw))
                    message = ((data.get("choices") or [{}])[0]).get("message") or {}
                    content = message_visible_text(message)
                    if content:
                        yield content
                    return
                async for line in resp.aiter_lines():
                    line = line.strip()
                    if not line or not line.startswith("data:"):
                        continue
                    data_str = line[5:].strip()
                    if data_str == "[DONE]":
                        break
                    try:
                        chunk_obj = json.loads(data_str)
                    except json.JSONDecodeError:
                        continue
                    if isinstance(chunk_obj, dict) and chunk_obj.get("error"):
                        raise LLMConfigError(translate_http_error(400, data_str))
                    choices = chunk_obj.get("choices") or []
                    if not choices:
                        continue
                    delta = choices[0].get("delta") or choices[0].get("message") or {}
                    text_part = message_visible_text(delta)
                    if text_part:
                        yield text_part
    except LLMConfigError:
        raise
    except httpx.HTTPError as exc:
        raise LLMConfigError(translate_http_error(exc)) from exc
