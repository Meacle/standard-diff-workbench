"""API integration tests for Standard Document Diff endpoints (/api/doc/*)."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import docx
from fastapi.testclient import TestClient
from openpyxl import load_workbook
import pymupdf

import app.db as db_mod
import app.main as main_mod


def _make_docx_bytes(paragraphs: list[str]) -> bytes:
    d = docx.Document()
    for p in paragraphs:
        d.add_paragraph(p)
    buf = BytesIO()
    d.save(buf)
    return buf.getvalue()


def _make_scanned_pdf_bytes() -> bytes:
    doc = pymupdf.open()
    for _ in range(2):
        doc.new_page(width=595, height=842)
    data = doc.tobytes()
    doc.close()
    return data


def test_doc_api_full_lifecycle_and_scan_warning(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()
    client = TestClient(main_mod.app)

    # 1. Reject unsupported file format (.txt)
    r_bad = client.post(
        "/api/doc/inspect",
        files={
            "old_file": ("std.txt", b"hello", "text/plain"),
            "new_file": ("std.docx", _make_docx_bytes(["1 Scope", "Text"]), "application/octet-stream"),
        },
    )
    assert r_bad.status_code == 400
    assert "pdf" in r_bad.json()["detail"].lower()

    # 2. Scanned PDF triggers clear Chinese scan_warning
    r_scan = client.post(
        "/api/doc/inspect",
        files={
            "old_file": ("scan_old.pdf", _make_scanned_pdf_bytes(), "application/pdf"),
            "new_file": ("new.docx", _make_docx_bytes(["1 Scope", "Text"]), "application/octet-stream"),
        },
    )
    assert r_scan.status_code == 200
    assert r_scan.json()["old"]["is_scanned_suspect"] is True
    assert "扫描件" in r_scan.json()["old"]["scan_warning"]

    # 3. Full DOCX standard diff lifecycle
    old_doc = _make_docx_bytes([
        "1 Scope",
        "Bicycle safety testing.",
        "4.2 Static Load",
        "Apply 1000 N force.",
        "4.3 Fatigue Test",
        "Run 50000 cycles.",
        "4.4 Legacy Reflector",
        "Rear visibility 20 deg.",
    ])
    new_doc = _make_docx_bytes([
        "1 Scope",
        "Bicycle safety testing.",
        "4.2 Static Load",
        "Apply 1200 N force.",
        "4.3 Thermal Cut-off",
        "Cut off at 60 C.",
        "4.4 Fatigue Test",
        "Run 50000 cycles.",
    ])

    r_insp = client.post(
        "/api/doc/inspect",
        files={
            "old_file": ("ISO_4210_2014.docx", old_doc, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "new_file": ("ISO_4210_2023.docx", new_doc, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
        },
    )
    assert r_insp.status_code == 200
    sid = r_insp.json()["session_id"]

    r_cmp = client.post(
        "/api/doc/compare",
        json={
            "session_id": sid,
            "crop_header_footer": True,
            "skip_toc": True,
            "ignore_whitespace": True,
            "ignore_newlines": True,
        },
    )
    assert r_cmp.status_code == 200
    comp = r_cmp.json()
    cid = comp["id"]
    assert comp["mode"] == "doc"
    assert comp["summary"]["added"] == 1
    assert comp["summary"]["deleted"] == 1
    assert comp["summary"]["modified"] == 1
    assert comp["summary"]["renumbered"] == 1
    assert comp["summary"]["unchanged"] == 1

    # Save engineer note on 4.2
    mod_clause = [c for c in comp["result"]["clauses"] if c["status"] == "modified"][0]
    r_rev = client.put(
        f"/api/comparisons/{cid}/reviews/{mod_clause['row_uid']}",
        json={"tag": "starred", "note": "需核查设备量程是否满足 1200 N"},
    )
    assert r_rev.status_code == 200

    # Unconfigured AI returns Chinese 400
    r_ai = client.post(f"/api/comparisons/{cid}/rows/{mod_clause['row_uid']}/ai-interpret")
    assert r_ai.status_code == 400
    assert "API" in r_ai.json()["detail"]

    # Export dispatches to 《标准换版差异确认表》
    r_exp = client.get(f"/api/comparisons/{cid}/export")
    assert r_exp.status_code == 200
    wb = load_workbook(BytesIO(r_exp.content))
    assert wb.sheetnames == ["变更汇总", "标准换版差异确认表"]
    wb.close()

    # Recompare mode='doc' works smoothly
    r_recmp = client.post(
        f"/api/comparisons/{cid}/recompare",
        json={"crop_header_footer": False, "skip_toc": True, "ignore_whitespace": True, "ignore_newlines": True},
    )
    assert r_recmp.status_code == 200
    assert r_recmp.json()["mode"] == "doc"
