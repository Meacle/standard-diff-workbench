"""Tests for optional OpenAI-compatible streaming AI interpreter (app/llm.py)."""
from __future__ import annotations

import asyncio
import httpx
import pytest

from app.llm import (
    LLMConfigError,
    fetch_models,
    normalize_base_url,
    stream_interpret_diff,
    translate_http_error,
)


def test_unconfigured_raises_chinese_error():
    assert normalize_base_url("https://api.example.com/v1/") == "https://api.example.com/v1"
    with pytest.raises(LLMConfigError) as exc_info:
        asyncio.run(fetch_models("", ""))
    assert "Base URL" in str(exc_info.value)

    async def _run_empty():
        chunks = []
        async for chunk in stream_interpret_diff("", "", "", {"status": "modified"}):
            chunks.append(chunk)
        return chunks

    with pytest.raises(LLMConfigError) as exc_info2:
        asyncio.run(_run_empty())
    assert "API" in str(exc_info2.value)


def test_fetch_models_parses_openai_list():
    def handler(request: httpx.Request) -> httpx.Response:
        assert request.url.path.endswith("/models")
        assert request.headers.get("Authorization") == "Bearer sk-abc"
        return httpx.Response(
            200,
            json={"data": [{"id": "gpt-4o"}, {"id": "deepseek-chat"}, {"id": "gpt-4o-mini"}]},
        )

    transport = httpx.MockTransport(handler)
    models = asyncio.run(fetch_models("https://api.example.com/v1", "sk-abc", transport=transport))
    assert models == ["deepseek-chat", "gpt-4o", "gpt-4o-mini"]


def test_stream_interpret_yields_chunks_and_maps_401_to_chinese():
    sse_payload = (
        'data: {"choices":[{"delta":{"content":"**实质变更**：加严。"}}]}\n\n'
        'data: {"choices":[{"delta":{"content":"制动距离由 4.0m 缩减至 3.5m。"}}]}\n\n'
        "data: [DONE]\n\n"
    )

    def ok_handler(request: httpx.Request) -> httpx.Response:
        assert request.url.path.endswith("/chat/completions")
        return httpx.Response(
            200,
            headers={"content-type": "text/event-stream"},
            content=sse_payload.encode("utf-8"),
        )

    async def _collect(transport):
        out = []
        async for chunk in stream_interpret_diff(
            "https://api.example.com/v1",
            "sk-ok",
            "gpt-4o-mini",
            {
                "sheet": "Mechanical",
                "category": "Braking",
                "key_display": "Dry Stop",
                "status": "modified",
                "changed_columns": ["Requirement"],
                "old_cells": {"Requirement": "<= 4.0m"},
                "new_cells": {"Requirement": "<= 3.5m"},
            },
            transport=transport,
        ):
            out.append(chunk)
        return "".join(out)

    text = asyncio.run(_collect(httpx.MockTransport(ok_handler)))
    assert "加严" in text
    assert "3.5m" in text

    def err_401_handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(401, json={"error": {"message": "Invalid API key"}})

    with pytest.raises(LLMConfigError) as exc_info:
        asyncio.run(_collect(httpx.MockTransport(err_401_handler)))
    assert "API Key" in str(exc_info.value)
    assert "模型" in translate_http_error(404)
