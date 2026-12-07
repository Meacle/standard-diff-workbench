"""API integration tests for FastAPI routes (app/main.py)."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

import app.db as db_mod
import app.main as main_mod


def _xlsx_bytes(rows: list[list], sheet_name: str = "Mechanical", merges: list[str] | None = None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    for r in rows:
        ws.append(r)
    for m in (merges or []):
        ws.merge_cells(m)
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_full_api_lifecycle_and_error_handling(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()

    client = TestClient(main_mod.app)

    # 1. Health & root HTML
    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["ok"] is True

    # 2. Reject invalid extension with plain Chinese error
    r_bad = client.post(
        "/api/inspect",
        files={
            "old_file": ("bad.txt", b"hello", "text/plain"),
            "new_file": ("new.xlsx", _xlsx_bytes([["Test Property", "Req"]]), "application/octet-stream"),
        },
    )
    assert r_bad.status_code == 400
    assert "xlsx" in r_bad.json()["detail"].lower()

    # 3. Inspect valid Old + New workbooks
    old_bytes = _xlsx_bytes(
        [
            ["Category", "Test Property", "Requirement"],
            ["Mechanical", "Sharp Edges", "No sharp edges"],
            [None, "Drop Test", "1.0m drop"],
            [None, "Old Item", "Legacy check"],
        ],
        merges=["A2:A4"],
    )
    new_bytes = _xlsx_bytes(
        [
            ["Category", "Test Property", "Requirement"],
            ["Mechanical", "Sharp Edges", "No sharp edges"],
            [None, "Thermal Cut-off", "60C limit"],
            [None, "Drop Test", "1.2m drop"],
        ],
        merges=["A2:A4"],
    )
    r_insp = client.post(
        "/api/inspect",
        files={
            "old_file": ("WM_2025.xlsx", old_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            "new_file": ("WM_2026.xlsm", new_bytes, "application/vnd.ms-excel.sheet.macroEnabled.12"),
        },
    )
    assert r_insp.status_code == 200
    insp = r_insp.json()
    session_id = insp["session_id"]
    assert insp["sheet_matches"][0]["old_sheet"] == "Mechanical"
    assert insp["sheet_matches"][0]["new_sheet"] == "Mechanical"

    # 4. Preview header re-parse
    r_prev = client.post(
        "/api/preview-header",
        json={"session_id": session_id, "side": "old", "sheet_name": "Mechanical", "header_row": 1},
    )
    assert r_prev.status_code == 200
    assert "Test Property" in r_prev.json()["headers"]

    # 5. Run comparison
    r_cmp = client.post(
        "/api/compare",
        json={
            "session_id": session_id,
            "sheet_configs": [
                {
                    "old_sheet": "Mechanical",
                    "new_sheet": "Mechanical",
                    "old_header_row": 1,
                    "new_header_row": 1,
                    "key_columns": ["Test Property"],
                    "category_col": "Category",
                    "enabled": True,
                }
            ],
            "ignore_whitespace": True,
            "ignore_newlines": True,
            "ignore_hidden": True,
        },
    )
    assert r_cmp.status_code == 200
    comp = r_cmp.json()
    cid = comp["id"]
    assert comp["summary"]["added"] == 1
    assert comp["summary"]["deleted"] == 1
    assert comp["summary"]["modified"] == 1
    assert comp["summary"]["unchanged"] == 1

    # 6. Save review tag + note on modified row
    mod_row = [r for r in comp["result"]["sheets"][0]["rows"] if r["status"] == "modified"][0]
    r_rev = client.put(
        f"/api/comparisons/{cid}/reviews/{mod_row['row_uid']}",
        json={"tag": "starred", "note": "跌落高度提高至 1.2m"},
    )
    assert r_rev.status_code == 200
    assert r_rev.json()["tag"] == "starred"

    # 7. Unconfigured AI returns Chinese 400 without affecting core flow
    r_ai = client.post(f"/api/comparisons/{cid}/rows/{mod_row['row_uid']}/ai-interpret")
    assert r_ai.status_code == 400
    assert "API" in r_ai.json()["detail"]

    # 8. History list + reload preserves review
    r_list = client.get("/api/comparisons")
    assert r_list.status_code == 200
    assert len(r_list.json()["items"]) == 1

    r_get = client.get(f"/api/comparisons/{cid}")
    assert r_get.status_code == 200
    assert r_get.json()["reviews"][mod_row["row_uid"]]["note"] == "跌落高度提高至 1.2m"

    # 9. Export Excel report
    r_exp = client.get(f"/api/comparisons/{cid}/export")
    assert r_exp.status_code == 200
    assert "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" in r_exp.headers["content-type"]
    wb = load_workbook(BytesIO(r_exp.content))
    assert wb.sheetnames == ["变更汇总", "全量差异明细表"]
    wb.close()

    # 10. Delete comparison
    r_del = client.delete(f"/api/comparisons/{cid}")
    assert r_del.status_code == 200
    assert client.get(f"/api/comparisons/{cid}").status_code == 404
