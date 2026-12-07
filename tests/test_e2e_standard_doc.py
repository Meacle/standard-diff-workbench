"""End-to-end synthetic ISO/GB standard PDF & DOCX verification tests."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

import docx
from fastapi.testclient import TestClient
from openpyxl import load_workbook
import pymupdf

import app.db as db_mod
import app.main as main_mod


def build_synthetic_iso_pdfs() -> tuple[bytes, bytes]:
    """Generate Old (2014) and New (2023) synthetic ISO standard PDFs with headers/footers, TOC, tightening, shift & delete."""
    def _render_pdf(pages: list[dict]) -> bytes:
        doc = pymupdf.open()
        for p in pages:
            page = doc.new_page(width=595, height=842)
            page.insert_text((50, 28), p["header"], fontsize=9)  # top 8%
            page.insert_text((50, 815), p["footer"], fontsize=9)  # bottom 8%
            y = 110
            for ln in p["lines"]:
                page.insert_text((50, y), ln, fontsize=11)
                y += 20
        data = doc.tobytes()
        doc.close()
        return data

    old_pdf = _render_pdf([
        {
            "header": "ISO 4210-5:2014(E)",
            "footer": "© ISO 2014 – All rights reserved  i",
            "lines": [
                "Contents",
                "1 Scope ........................................ 2",
                "4.1 General .................................... 2",
                "4.2 Handlebar Static Load ...................... 2",
                "4.3 Handlebar Fatigue Test ..................... 3",
                "4.4 Stem Torque Test ........................... 3",
                "4.5 Legacy Bell Mounting ....................... 3",
            ],
        },
        {
            "header": "ISO 4210-5:2014(E)",
            "footer": "© ISO 2014 – All rights reserved  2",
            "lines": [
                "1 Scope",
                "This standard specifies steering test methods for city and trekking bicycles.",
                "4.1 General",
                "All steering fasteners shall be tightened to manufacturer torque before testing.",
                "4.2 Handlebar Static Load",
                "Apply a vertical downward force of 1000 N for 60 s without permanent deformation.",
            ],
        },
        {
            "header": "ISO 4210-5:2014(E)",
            "footer": "© ISO 2014 – All rights reserved  3",
            "lines": [
                "4.3 Handlebar Fatigue Test",
                "Subject the handlebar assembly to 50000 alternating load cycles at 250 N.",
                "4.4 Stem Torque Test",
                "Apply 40 Nm twisting torque to the stem clamp and inspect for slippage.",
                "4.5 Legacy Bell Mounting",
                "Bell bracket shall withstand 15 N pull force.",
            ],
        },
    ])

    new_pdf = _render_pdf([
        {
            "header": "ISO 4210-5:2023(E)",
            "footer": "© ISO 2023 – All rights reserved  i",
            "lines": [
                "Contents",
                "1 Scope ........................................ 2",
                "4.1 General .................................... 2",
                "4.2 Handlebar Static Load ...................... 2",
                "4.3 E-bike Display Thermal Shock ............... 2",
                "4.4 Handlebar Fatigue Test ..................... 3",
                "4.5 Stem Torque Test ........................... 3",
            ],
        },
        {
            "header": "ISO 4210-5:2023(E)",
            "footer": "© ISO 2023 – All rights reserved  2",
            "lines": [
                "1 Scope",
                "This standard specifies steering test methods for city and trekking bicycles.",
                "4.1 General",
                "All steering fasteners shall be tightened to manufacturer torque before testing.",
                "4.2 Handlebar Static Load",
                "Apply a vertical downward force of 1200 N for 60 s without permanent deformation.",
                "4.3 E-bike Display Thermal Shock",
                "Integrated steering display shall survive -20 C to 60 C thermal shock cycles.",
            ],
        },
        {
            "header": "ISO 4210-5:2023(E)",
            "footer": "© ISO 2023 – All rights reserved  3",
            "lines": [
                "4.4 Handlebar Fatigue Test",
                "Subject the handlebar assembly to 50000 alternating load cycles at 250 N.",
                "4.5 Stem Torque Test",
                "Apply 45 Nm twisting torque to the stem clamp and inspect for slippage.",
            ],
        },
    ])
    return old_pdf, new_pdf


def build_synthetic_gb_docx() -> tuple[bytes, bytes]:
    """Generate Old and New Chinese GB/T standard DOCX files with inline table, shift & delete."""
    def _make(rows_spec: list[tuple[str, str | list[list[str]]]]) -> bytes:
        d = docx.Document()
        for kind, val in rows_spec:
            if kind == "p":
                d.add_paragraph(val)  # type: ignore[arg-type]
            elif kind == "t":
                tbl_rows = val  # type: ignore[assignment]
                t = d.add_table(rows=len(tbl_rows), cols=len(tbl_rows[0]))
                for ri, r in enumerate(tbl_rows):
                    for ci, cell_val in enumerate(r):
                        t.rows[ri].cells[ci].text = cell_val
        buf = BytesIO()
        d.save(buf)
        return buf.getvalue()

    old_b = _make([
        ("p", "前言"),
        ("p", "本文件规定了轻工产品机械强度测试方法。"),
        ("p", "4.2 车把静载试验"),
        ("p", "按表1施加载荷："),
        ("t", [["部位", "载荷", "时间"], ["车把", "1000 N", "60 s"]]),
        ("p", "4.3 车把疲劳试验"),
        ("p", "循环加载 50000 次无可见裂纹。"),
        ("p", "4.5 旧款铃铛固定强度"),
        ("p", "施加 15 N 拉力不松动。"),
    ])

    new_b = _make([
        ("p", "前言"),
        ("p", "本文件规定了轻工产品机械强度测试方法。"),
        ("p", "4.2 车把静载试验"),
        ("p", "按表1施加载荷："),
        ("t", [["部位", "载荷", "时间"], ["车把", "1200 N", "60 s"]]),
        ("p", "4.3 电动助力温控保护"),
        ("p", "温度超过 60 °C 时应自动切断输出。"),
        ("p", "4.4 车把疲劳试验"),
        ("p", "循环加载 50000 次无可见裂纹。"),
    ])
    return old_b, new_b


def test_e2e_iso_pdf_diff_and_export(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()
    client = TestClient(main_mod.app)

    old_pdf, new_pdf = build_synthetic_iso_pdfs()
    r_insp = client.post(
        "/api/doc/inspect",
        files={
            "old_file": ("ISO_4210-5_2014.pdf", old_pdf, "application/pdf"),
            "new_file": ("ISO_4210-5_2023.pdf", new_pdf, "application/pdf"),
        },
    )
    assert r_insp.status_code == 200
    insp = r_insp.json()
    assert insp["old"]["skipped_toc_pages"] == [1]
    assert insp["new"]["skipped_toc_pages"] == [1]
    assert insp["old"]["is_scanned_suspect"] is False
    assert insp["new"]["is_scanned_suspect"] is False

    r_cmp = client.post(
        "/api/doc/compare",
        json={"session_id": insp["session_id"], "crop_header_footer": True, "skip_toc": True},
    )
    assert r_cmp.status_code == 200
    comp = r_cmp.json()
    cid = comp["id"]

    # 1 Scope (unchanged), 4.1 General (unchanged), 4.2 Static Load (modified: 1000 N -> 1200 N),
    # 4.3 E-bike Thermal (added), 4.3->4.4 Fatigue (renumbered, unchanged content),
    # 4.4->4.5 Stem Torque (renumbered, 40 Nm -> 45 Nm), 4.5 Legacy Bell (deleted)
    assert comp["summary"] == {
        "total": 7,
        "added": 1,
        "deleted": 1,
        "modified": 1,
        "renumbered": 2,
        "unchanged": 2,
        "changed_total": 5,
    }

    by_pair = {(c["old_clause_id"], c["new_clause_id"]): c for c in comp["result"]["clauses"]}
    assert by_pair[("4.2", "4.2")]["status"] == "modified"
    assert by_pair[(None, "4.3")]["status"] == "added"
    assert by_pair[("4.3", "4.4")]["status"] == "renumbered"
    assert by_pair[("4.3", "4.4")]["content_changed"] is False
    assert by_pair[("4.4", "4.5")]["status"] == "renumbered"
    assert by_pair[("4.4", "4.5")]["content_changed"] is True
    assert by_pair[("4.5", None)]["status"] == "deleted"

    # Verify PDF headers/footers NEVER leaked into unchanged clauses
    assert "ISO 4210-5" not in by_pair[("4.1", "4.1")]["old_content"]
    assert "All rights reserved" not in by_pair[("4.1", "4.1")]["new_content"]

    # Save review + export 《标准换版差异确认表》
    uid_42 = by_pair[("4.2", "4.2")]["row_uid"]
    client.put(f"/api/comparisons/{cid}/reviews/{uid_42}", json={"tag": "starred", "note": "静载加严至 1200 N，需确认传感器量程"})

    r_exp = client.get(f"/api/comparisons/{cid}/export")
    assert r_exp.status_code == 200
    wb = load_workbook(BytesIO(r_exp.content))
    try:
        assert wb.sheetnames == ["变更汇总", "标准换版差异确认表"]
        ws = wb["标准换版差异确认表"]
        assert ws.max_row == 6  # header + 5 changed/renumbered clauses
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        note_col = headers.index("工程师备注") + 1
        assert "静载加严至 1200 N，需确认传感器量程" in [ws.cell(r, note_col).value for r in range(2, ws.max_row + 1)]
    finally:
        wb.close()


def test_e2e_gb_docx_diff_with_inline_table(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()
    client = TestClient(main_mod.app)

    old_b, new_b = build_synthetic_gb_docx()
    r_insp = client.post(
        "/api/doc/inspect",
        files={
            "old_file": ("GB_T_3565_2018.docx", old_b, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
            "new_file": ("GB_T_3565_2025.docx", new_b, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
        },
    )
    assert r_insp.status_code == 200
    r_cmp = client.post("/api/doc/compare", json={"session_id": r_insp.json()["session_id"]})
    assert r_cmp.status_code == 200
    comp = r_cmp.json()

    assert comp["summary"] == {
        "total": 5,
        "added": 1,
        "deleted": 1,
        "modified": 1,
        "renumbered": 1,
        "unchanged": 1,
        "changed_total": 4,
    }
    by_pair = {(c["old_clause_id"], c["new_clause_id"]): c for c in comp["result"]["clauses"]}
    assert "1000 N" in by_pair[("4.2", "4.2")]["old_content"]
    assert "1200 N" in by_pair[("4.2", "4.2")]["new_content"]
    assert by_pair[("4.3", "4.4")]["status"] == "renumbered"
    assert by_pair[("4.3", "4.4")]["content_changed"] is False
    assert by_pair[(None, "4.3")]["status"] == "added"
    assert by_pair[("4.5", None)]["status"] == "deleted"
