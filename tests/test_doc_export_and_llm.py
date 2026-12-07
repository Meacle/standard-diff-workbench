"""Tests for 《标准换版差异确认表》 Excel export and Standard-Expert AI prompt."""
from __future__ import annotations

import asyncio
from io import BytesIO
import json

import httpx
from openpyxl import load_workbook

from app.excel_exporter import export_doc_diff_report_bytes
from app.llm import stream_interpret_diff


def test_export_doc_diff_report_bytes_columns_and_styles():
    comparison = {
        "id": "doc001",
        "mode": "doc",
        "created_at": "2026-12-06T02:00:00+08:00",
        "old_filename": "ISO_4210_2014.pdf",
        "new_filename": "ISO_4210_2023.pdf",
        "options": {"crop_header_footer": True, "skip_toc": True, "ignore_whitespace": True},
        "summary": {"total": 5, "added": 1, "deleted": 1, "modified": 1, "renumbered": 1, "unchanged": 1, "changed_total": 4},
        "result": {
            "mode": "doc",
            "old_meta": {"page_count": 12, "skipped_toc_pages": [1]},
            "new_meta": {"page_count": 14, "skipped_toc_pages": [1, 2]},
            "clauses": [
                {
                    "row_uid": "c:o1:n1",
                    "status": "unchanged",
                    "old_clause_id": "4.1",
                    "new_clause_id": "4.1",
                    "title": "General",
                    "old_content": "Same.",
                    "new_content": "Same.",
                    "old_page": "P.2",
                    "new_page": "P.3",
                    "content_changed": False,
                },
                {
                    "row_uid": "c:o2:n2",
                    "status": "modified",
                    "old_clause_id": "4.2",
                    "new_clause_id": "4.2",
                    "title": "Static Load",
                    "old_content": "=1000 N\x0b",
                    "new_content": "=1200 N",
                    "old_page": "P.3",
                    "new_page": "P.4",
                    "content_changed": True,
                },
                {
                    "row_uid": "c:o0:n3",
                    "status": "added",
                    "old_clause_id": None,
                    "new_clause_id": "4.3",
                    "title": "Thermal Cut-off",
                    "old_content": "",
                    "new_content": "Cut off above 60 °C.",
                    "old_page": "—",
                    "new_page": "P.5",
                    "content_changed": True,
                },
                {
                    "row_uid": "c:o3:n4",
                    "status": "renumbered",
                    "old_clause_id": "4.3",
                    "new_clause_id": "4.4",
                    "title": "Fatigue Test",
                    "old_content": "50000 cycles.",
                    "new_content": "50000 cycles.",
                    "old_page": "P.4",
                    "new_page": "P.6",
                    "content_changed": False,
                },
                {
                    "row_uid": "c:o4:n0",
                    "status": "deleted",
                    "old_clause_id": "4.5",
                    "new_clause_id": None,
                    "title": "Legacy Reflector",
                    "old_content": "20 deg visibility.",
                    "new_content": "",
                    "old_page": "P.5",
                    "new_page": "—",
                    "content_changed": True,
                },
            ],
        },
        "reviews": {
            "c:o2:n2": {"tag": "starred", "note": "需核查加载夹具量程", "ai_summary": "实质加严，需升级 1500 N 传感器。"}
        },
    }

    xlsx_bytes, filename = export_doc_diff_report_bytes(comparison)
    assert filename.startswith("标准换版差异确认表_ISO_4210_2014_vs_ISO_4210_2023_")
    assert filename.endswith(".xlsx")

    wb = load_workbook(BytesIO(xlsx_bytes), data_only=False)
    try:
        assert wb.sheetnames == ["变更汇总", "标准换版差异确认表"]
        ws = wb["标准换版差异确认表"]
        assert ws.freeze_panes == "A2"
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        for col in ("旧版条款号", "新版条款号", "条款标题", "变更类型", "旧版原文", "新版原文", "页码定位", "工程师备注"):
            assert col in headers

        # 4 non-unchanged clauses + 1 header = 5 rows
        assert ws.max_row == 5
        type_col = headers.index("变更类型") + 1
        old_col = headers.index("旧版原文") + 1
        note_col = headers.index("工程师备注") + 1

        fills = {}
        for r in range(2, ws.max_row + 1):
            t = ws.cell(r, type_col).value
            fills[t] = (ws.cell(r, type_col).fill.fgColor.rgb or "")[-6:].upper()
            assert ws.cell(r, old_col).data_type in ("s", "inlineStr")

        assert fills["新增"] == "D5F5E3"
        assert fills["删除"] == "FADBD8"
        assert fills["修改"] == "FCF3CF"
        assert fills["改号（正文无变化）"] == "E0F2FE"

        notes = [ws.cell(r, note_col).value for r in range(2, ws.max_row + 1)]
        assert "需核查加载夹具量程" in notes
    finally:
        wb.close()


def test_stream_interpret_diff_doc_mode_uses_standard_expert_prompt():
    captured_body = {}

    def handler(request: httpx.Request) -> httpx.Response:
        captured_body.update(json.loads(request.content.decode("utf-8")))
        sse = 'data: {"choices":[{"delta":{"content":"【实质性技术变更-加严】需核查加载设备量程。"}}]}\n\ndata: [DONE]\n\n'
        return httpx.Response(200, headers={"content-type": "text/event-stream"}, content=sse.encode("utf-8"))

    async def _run():
        out = []
        async for chunk in stream_interpret_diff(
            "https://api.example.com/v1",
            "sk-test",
            "gpt-4o",
            {
                "old_clause_id": "4.2",
                "new_clause_id": "4.2",
                "title": "Static Load",
                "status": "modified",
                "old_content": "Apply 1000 N.",
                "new_content": "Apply 1200 N.",
                "old_page": "P.3",
                "new_page": "P.4",
            },
            mode="doc",
            transport=httpx.MockTransport(handler),
        ):
            out.append(chunk)
        return "".join(out)

    text = asyncio.run(_run())
    assert "实质性技术变更" in text
    sys_msg = captured_body["messages"][0]["content"]
    user_msg = captured_body["messages"][1]["content"]
    assert "设备" in sys_msg and "夹具" in sys_msg and "编辑性修改" in sys_msg
    assert "4.2" in user_msg and "1000 N" in user_msg and "1200 N" in user_msg
