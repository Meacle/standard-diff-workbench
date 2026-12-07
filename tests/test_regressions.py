"""Regression tests pinning every Critical & Important finding from Final Code Review."""
from __future__ import annotations

import asyncio
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from fastapi.testclient import TestClient
import httpx
from openpyxl import Workbook, load_workbook
import pytest

import app.db as db_mod
from app.diff_engine import build_token_diff, diff_sheet_tables
from app.excel_exporter import export_diff_report_bytes
from app.excel_parser import parse_sheet_table
from app.llm import LLMConfigError, stream_interpret_diff
import app.main as main_mod


def test_token_diff_preserves_underscores_greek_units_and_accents():
    """Critical #1: TOKEN_RE must never drop _, μ, Ω, accented letters, or any Unicode char."""
    old_txt = "WM_LAB_08: thickness >= 50 μm, Español, 100 Ω"
    new_txt = "WM_LAB_09: thickness >= 60 μm, Français, 120 Ω"
    segs = build_token_diff(old_txt, new_txt)

    reconstructed_old = "".join(s["text"] for s in segs if s["op"] in ("equal", "delete"))
    reconstructed_new = "".join(s["text"] for s in segs if s["op"] in ("equal", "insert"))
    assert reconstructed_old == old_txt
    assert reconstructed_new == new_txt


def test_sparse_parser_handles_oversized_merge_and_ghost_dimensions(tmp_path: Path):
    """Critical #3: Sparse extraction avoids OOM on ghost blank dimensions and never IndexErrors on merges."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ghost"
    ws.append(["Category", "Test Property", "Requirement"])
    ws.append(["Mechanical", "Sharp Edges", "No sharp edges"])
    # Merged range extending past the last populated row
    ws.merge_cells("A2:A5")
    # Formatted-but-empty cell far away to bloat ws.max_row / ws.max_column
    far_cell = ws.cell(row=200000, column=50, value=None)
    far_cell.number_format = "@"

    fp = tmp_path / "ghost.xlsx"
    wb.save(fp)
    wb.close()

    table = parse_sheet_table(fp, "Ghost")
    assert table["headers"] == ["Category", "Test Property", "Requirement"]
    assert len(table["rows"]) == 4
    assert [r["cells"]["Category"] for r in table["rows"]] == ["Mechanical"] * 4


def test_db_closes_connections_cleanly_on_windows(tmp_path: Path):
    """Important #1: Closing connections in context manager prevents Windows file lock leaks."""
    db_path = tmp_path / "lock_test.db"
    db_mod.init_db(db_path)
    cid = db_mod.save_comparison("a.xlsx", "b.xlsx", "", "", {}, {}, {}, db_path=db_path)
    assert db_mod.get_comparison(cid, db_path=db_path) is not None
    db_mod.delete_comparison(cid, db_path=db_path)
    db_path.unlink()
    assert not db_path.exists()


def test_start_bat_has_windows_crlf_line_endings():
    """Important #2: start.bat must use Windows CRLF (\r\n) with no UTF-8 BOM."""
    bat = Path(__file__).resolve().parent.parent / "start.bat"
    raw = bat.read_bytes()
    assert not raw.startswith(b"\xef\xbb\xbf"), "start.bat must not start with UTF-8 BOM"
    assert b"\r\n" in raw, "start.bat must use CRLF line endings"
    assert b"\n" not in raw.replace(b"\r\n", b""), "start.bat must not contain bare LF line endings"


def test_exporter_strips_illegal_xml_chars_and_neutralizes_leading_equals():
    """Important #3: Export handles XML illegal control chars and does not turn '=...' into live formulas."""
    comparison = {
        "id": "cmp_ctrl",
        "created_at": "2026-12-06T01:40:00+08:00",
        "old_filename": "old.xlsx",
        "new_filename": "new.xlsx",
        "options": {},
        "summary": {"total": 1, "added": 0, "deleted": 0, "modified": 1, "unchanged": 0},
        "result": {
            "sheets": [
                {
                    "sheet_index": 0,
                    "label": "Sheet1",
                    "key_columns": ["Test Property"],
                    "all_columns": ["Test Property", "Requirement"],
                    "stats": {"total": 1, "added": 0, "deleted": 0, "modified": 1, "unchanged": 0},
                    "rows": [
                        {
                            "row_uid": "s0:o2:n2",
                            "status": "modified",
                            "old_row": 2,
                            "new_row": 2,
                            "category": "Chem\x0bical",
                            "key_display": "Lead\x00 Limit",
                            "changed_columns": ["Requirement"],
                            "cell_diffs": {
                                "Requirement": {
                                    "old": "=100 ppm\x0b",
                                    "new": "=90 ppm\x07",
                                }
                            },
                            "old_cells": {},
                            "new_cells": {},
                        }
                    ],
                }
            ]
        },
        "reviews": {
            "s0:o2:n2": {"tag": "starred", "note": "=HYPERLINK(\"http://bad\")\x0c", "ai_summary": ""}
        },
    }

    xlsx_bytes, _ = export_diff_report_bytes(comparison)
    wb = load_workbook(BytesIO(xlsx_bytes), data_only=False)
    try:
        ws = wb["全量差异明细表"]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        old_cell = ws.cell(2, headers.index("旧版内容") + 1)
        new_cell = ws.cell(2, headers.index("新版内容") + 1)
        note_cell = ws.cell(2, headers.index("工程师备注") + 1)
        assert old_cell.data_type == "s"
        assert new_cell.data_type == "s"
        assert note_cell.data_type == "s"
        assert "100 ppm" in str(old_cell.value)
        assert "\x0b" not in str(old_cell.value)
    finally:
        wb.close()


def test_api_rejects_session_path_traversal_and_isolates_comparison_files(tmp_path: Path, monkeypatch):
    """Important #4 & #7: Reject '..' session traversal, isolate comparison uploads, and handle corrupt XML."""
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()
    client = TestClient(main_mod.app)

    r_trav = client.post(
        "/api/preview-header",
        json={"session_id": "..", "side": "old", "sheet_name": "Sheet1", "header_row": 1},
    )
    assert r_trav.status_code == 400

    bad_zip = BytesIO()
    with ZipFile(bad_zip, "w") as zf:
        zf.writestr("[Content_Types].xml", "<broken><xml")
    r_corrupt = client.post(
        "/api/inspect",
        files={
            "old_file": ("corrupt.xlsx", bad_zip.getvalue(), "application/octet-stream"),
            "new_file": ("corrupt2.xlsx", bad_zip.getvalue(), "application/octet-stream"),
        },
    )
    assert r_corrupt.status_code == 400

    wb = Workbook()
    ws = wb.active
    ws.title = "S1"
    ws.append(["Test Property", "Requirement"])
    ws.append(["Drop", "1.0m"])
    b1 = BytesIO()
    wb.save(b1)
    wb.close()

    r_i = client.post(
        "/api/inspect",
        files={
            "old_file": ("a.xlsx", b1.getvalue(), "application/octet-stream"),
            "new_file": ("b.xlsx", b1.getvalue(), "application/octet-stream"),
        },
    )
    sid = r_i.json()["session_id"]
    payload = {
        "session_id": sid,
        "sheet_configs": [{"old_sheet": "S1", "new_sheet": "S1", "key_columns": ["Test Property"], "enabled": True}],
    }
    c1 = client.post("/api/compare", json=payload).json()["id"]
    c2 = client.post("/api/compare", json=payload).json()["id"]
    assert client.delete(f"/api/comparisons/{c1}").status_code == 200
    assert client.post(f"/api/comparisons/{c2}/recompare", json={"ignore_whitespace": False}).status_code == 200


def test_llm_raises_on_http_200_error_payload():
    """Important #5: Upstream HTTP 200 containing JSON error body must raise LLMConfigError."""
    def err200_handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={"error": {"message": "insufficient_quota"}})

    async def _run():
        out = []
        async for chunk in stream_interpret_diff(
            "https://api.example.com/v1",
            "sk-test",
            "gpt-4o",
            {"status": "modified", "key_display": "X"},
            transport=httpx.MockTransport(err200_handler),
        ):
            out.append(chunk)
        return out

    with pytest.raises(LLMConfigError) as exc_info:
        asyncio.run(_run())
    assert "insufficient_quota" in str(exc_info.value)


def test_diff_engine_no_spurious_match_on_empty_key_and_body_plus_remapped_deleted_cols():
    """Important #6: Empty key + empty body must NOT fuzzy-match at 1.0; deleted rows use unified col names."""
    old_t = {
        "sheet_name": "S",
        "header_row": 1,
        "headers": ["OldColA", "OldColB"],
        "merged_count": 0,
        "recommended_keys": ["OldColA"],
        "recommended_category_col": None,
        "rows": [{"excel_row": 2, "cells": {"OldColA": "", "OldColB": "Alpha"}}],
    }
    new_t = {
        "sheet_name": "S",
        "header_row": 1,
        "headers": ["NewColX", "NewColY"],
        "merged_count": 0,
        "recommended_keys": ["NewColX"],
        "recommended_category_col": None,
        "rows": [{"excel_row": 2, "cells": {"NewColX": "", "NewColY": "Beta"}}],
    }
    res = diff_sheet_tables(old_t, new_t, key_columns=["OldColA"])
    assert res["stats"]["deleted"] == 1
    assert res["stats"]["added"] == 1
    assert res["stats"]["modified"] == 0

    old_case = {
        "sheet_name": "S",
        "header_row": 1,
        "headers": ["test property", "requirement"],
        "merged_count": 0,
        "recommended_keys": ["test property"],
        "recommended_category_col": None,
        "rows": [{"excel_row": 2, "cells": {"test property": "Gone", "requirement": "Old text"}}],
    }
    new_case = {
        "sheet_name": "S",
        "header_row": 1,
        "headers": ["Test Property", "Requirement"],
        "merged_count": 0,
        "recommended_keys": ["Test Property"],
        "recommended_category_col": None,
        "rows": [{"excel_row": 2, "cells": {"Test Property": "Stay", "Requirement": "New text"}}],
    }
    res_case = diff_sheet_tables(old_case, new_case, key_columns=["Test Property"])
    del_row = [r for r in res_case["rows"] if r["status"] == "deleted"][0]
    assert "Requirement" in del_row["changed_columns"]
