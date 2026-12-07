"""End-to-end synthetic Walmart Protocol verification test (merged cells, hidden rows/cols, inserts, deletes, tweaks)."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

import app.db as db_mod
import app.main as main_mod


def build_synthetic_walmart_protocols() -> tuple[bytes, bytes]:
    """Generate realistic Old (.xlsx) and New (.xlsm) Walmart Bicycle Protocol workbooks."""
    # ---------------- Old Version (Baseline 2025) ----------------
    wb_old = Workbook()
    ws_m_old = wb_old.active
    ws_m_old.title = "Mechanical"
    ws_m_old["A1"] = "WALMART HARDLINES PROTOCOL - ADULT BICYCLE (REV 2025.1)"
    ws_m_old.merge_cells("A1:F1")
    ws_m_old.append(["Category", "Test Property", "Requirement", "Test Method", "Sample Size", "HiddenMacroCol"])
    ws_m_old.append(["Mechanical Hazards", "Hidden Obsolete Row", "Ignore me", "Internal", "0", "H0"])
    ws_m_old.append([None, "Sharp Edges", "No accessible sharp edges  \r\n on bicycle frame", "16 CFR 1500.49", "2", "H1"])
    ws_m_old.append([None, "Legacy Reflector Angle", "Rear reflector visible at 20 deg", "CPSC 1512.16", "2", "H2"])
    ws_m_old.append([None, "Handlebar Load Test", "Apply 50 N static load for 60 s", "ISO 4210-5", "1", "H3"])
    ws_m_old.append(["Braking Performance", "Dry Brake Stop", "Stop within 4.0m from 25 km/h", "ISO 4210-4", "1", "H4"])
    ws_m_old.append([None, "Drop Test (1.0m)", "Drop frame assembly 3 times from 1.0m onto steel", "WM-LAB-08", "1", "H5"])
    ws_m_old.merge_cells("A3:A6")
    ws_m_old.merge_cells("A7:A8")
    ws_m_old.row_dimensions[3].hidden = True
    ws_m_old.column_dimensions["F"].hidden = True

    ws_l_old = wb_old.create_sheet("Labeling & Packaging")
    ws_l_old.append(["Category", "Test Property", "Requirement", "Notes"])
    ws_l_old.append(["Mechanical", "Labeling", "Frame warning label permanent English/Spanish", "Check adhesion"])
    ws_l_old.append(["Packaging", "Labeling", "Master carton barcode UPC-A", "100% scan"])

    old_buf = BytesIO()
    wb_old.save(old_buf)
    wb_old.close()

    # ---------------- New Version (Target 2026) ----------------
    wb_new = Workbook()
    ws_m_new = wb_new.active
    ws_m_new.title = "Mechanical"
    ws_m_new["A1"] = "WALMART HARDLINES PROTOCOL - ADULT BICYCLE (REV 2026.2)"
    ws_m_new.merge_cells("A1:F1")
    ws_m_new["A2"] = "UPDATE NOTICE: Tightened brake stop distance & added E-bike thermal cut-off"
    ws_m_new.merge_cells("A2:F2")
    ws_m_new.append(["Category", "Test Property", "Requirement", "Test Method", "Sample Size", "HiddenMacroCol"])
    ws_m_new.append(["Mechanical Hazards", "Sharp Edges", "No accessible sharp edges on bicycle frame", "16 CFR 1500.49", "2", "DIFF_HIDDEN_1"])
    ws_m_new.append([None, "E-bike Battery Thermal Cut-off", "Battery pack shall cut off above 60 C", "UL 2849", "2", "DIFF_HIDDEN_2"])
    ws_m_new.append([None, "Handlebar Load Test", "Apply 65 N static load for 60 s", "ISO 4210-5", "1", "DIFF_HIDDEN_3"])
    ws_m_new.append(["Braking Performance", "Dry Brake Stop", "Stop within 3.5m from 25 km/h", "ISO 4210-4", "2", "DIFF_HIDDEN_4"])
    ws_m_new.append([None, "Drop Test (1.2m)", "Drop frame assembly 3 times from 1.2m onto concrete", "WM-LAB-08", "1", "DIFF_HIDDEN_5"])
    ws_m_new.merge_cells("A4:A6")
    ws_m_new.merge_cells("A7:A8")
    ws_m_new.column_dimensions["F"].hidden = True

    ws_l_new = wb_new.create_sheet("Labeling & Packaging")
    ws_l_new.append(["Category", "Test Property", "Requirement", "Notes"])
    ws_l_new.append(["Packaging", "Labeling", "Master carton barcode GS1-128 required", "100% scan"])
    ws_l_new.append(["Mechanical", "Labeling", "Frame warning label permanent English/Spanish", "Check adhesion"])

    new_buf = BytesIO()
    wb_new.save(new_buf)
    wb_new.close()

    return old_buf.getvalue(), new_buf.getvalue()


def test_e2e_walmart_protocol_diff_and_export(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "diff_workbench.db")
    monkeypatch.setattr(db_mod, "UPLOADS_DIR", tmp_path / "uploads")
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    db_mod.init_db()

    client = TestClient(main_mod.app)
    old_bytes, new_bytes = build_synthetic_walmart_protocols()

    # 1. Inspect both workbooks
    r_insp = client.post(
        "/api/inspect",
        files={
            "old_file": ("Walmart_Bicycle_Protocol_v2025.xlsx", old_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            "new_file": ("Walmart_Bicycle_Protocol_v2026.xlsm", new_bytes, "application/vnd.ms-excel.sheet.macroEnabled.12"),
        },
    )
    assert r_insp.status_code == 200
    insp = r_insp.json()
    session_id = insp["session_id"]

    # Verify independent shifted header detection & hidden column exclusion
    old_mech = next(s for s in insp["old"]["sheets"] if s["name"] == "Mechanical")
    new_mech = next(s for s in insp["new"]["sheets"] if s["name"] == "Mechanical")
    assert old_mech["detected_header_row"] == 2
    assert new_mech["detected_header_row"] == 3
    assert "HiddenMacroCol" not in old_mech["headers"]
    assert "HiddenMacroCol" not in new_mech["headers"]
    assert old_mech["hidden_rows_skipped"] == 1
    assert old_mech["hidden_cols_skipped"] == 1

    # 2. Compare both auto-matched sheets
    sheet_configs = []
    for m in insp["sheet_matches"]:
        o_s = next((s for s in insp["old"]["sheets"] if s["name"] == m["old_sheet"]), None)
        n_s = next((s for s in insp["new"]["sheets"] if s["name"] == m["new_sheet"]), None)
        sheet_configs.append(
            {
                "old_sheet": m["old_sheet"],
                "new_sheet": m["new_sheet"],
                "old_header_row": o_s["detected_header_row"] if o_s else 1,
                "new_header_row": n_s["detected_header_row"] if n_s else 1,
                "key_columns": (n_s["recommended_keys"] if n_s else []) or (o_s["recommended_keys"] if o_s else []),
                "category_col": (n_s["recommended_category_col"] if n_s else None),
                "enabled": m["enabled"],
            }
        )

    r_cmp = client.post(
        "/api/compare",
        json={
            "session_id": session_id,
            "sheet_configs": sheet_configs,
            "ignore_whitespace": True,
            "ignore_newlines": True,
            "ignore_hidden": True,
        },
    )
    assert r_cmp.status_code == 200
    comp = r_cmp.json()
    cid = comp["id"]

    # Verify Mechanical sheet exact counts:
    # Unchanged: Sharp Edges (whitespace/newline noise ignored, merged Category preserved despite hidden row 3!)
    # Added: E-bike Battery Thermal Cut-off
    # Deleted: Legacy Reflector Angle
    # Modified: Handlebar Load Test (50 N -> 65 N), Dry Brake Stop (4.0m->3.5m & Sample 1->2), Drop Test (fuzzy 1.0m->1.2m)
    mech_res = comp["result"]["sheets"][0]
    assert mech_res["stats"] == {"total": 6, "added": 1, "deleted": 1, "modified": 3, "unchanged": 1}

    by_key = {r["key_display"]: r for r in mech_res["rows"]}
    assert by_key["Sharp Edges"]["status"] == "unchanged"
    assert by_key["Sharp Edges"]["category"] == "Mechanical Hazards"
    assert by_key["E-bike Battery Thermal Cut-off"]["status"] == "added"
    assert by_key["Legacy Reflector Angle"]["status"] == "deleted"
    assert by_key["Handlebar Load Test"]["status"] == "modified"
    assert by_key["Dry Brake Stop"]["status"] == "modified"
    assert sorted(by_key["Dry Brake Stop"]["changed_columns"]) == ["Requirement", "Sample Size"]
    assert by_key["Drop Test (1.2m)"]["status"] == "modified"
    assert by_key["Drop Test (1.2m)"]["match_type"] == "fuzzy"

    # Verify Labeling & Packaging duplicate-key disambiguation:
    # Mechanical/Labeling unchanged, Packaging/Labeling modified
    lbl_res = comp["result"]["sheets"][1]
    assert lbl_res["stats"] == {"total": 2, "added": 0, "deleted": 0, "modified": 1, "unchanged": 1}
    lbl_mod = [r for r in lbl_res["rows"] if r["status"] == "modified"][0]
    assert lbl_mod["category"] == "Packaging"
    assert lbl_mod["changed_columns"] == ["Requirement"]

    # 3. Engineer tag + note
    dry_uid = by_key["Dry Brake Stop"]["row_uid"]
    r_tag = client.put(
        f"/api/comparisons/{cid}/reviews/{dry_uid}",
        json={"tag": "starred", "note": "干态制动要求加严且需 2 台样机"},
    )
    assert r_tag.status_code == 200

    # 4. Export Excel and verify highlights & contents
    r_exp = client.get(f"/api/comparisons/{cid}/export")
    assert r_exp.status_code == 200
    wb = load_workbook(BytesIO(r_exp.content))
    try:
        assert wb.sheetnames == ["变更汇总", "全量差异明细表"]
        ws_det = wb["全量差异明细表"]
        assert ws_det.freeze_panes == "A2"
        headers = [ws_det.cell(1, c).value for c in range(1, ws_det.max_column + 1)]
        type_col = headers.index("变更类型") + 1
        note_col = headers.index("工程师备注") + 1

        rgb_by_type = {}
        notes = []
        for r in range(2, ws_det.max_row + 1):
            t_val = ws_det.cell(r, type_col).value
            rgb_by_type[t_val] = (ws_det.cell(r, type_col).fill.fgColor.rgb or "")[-6:].upper()
            notes.append(ws_det.cell(r, note_col).value or "")

        assert rgb_by_type["新增"] == "D5F5E3"
        assert rgb_by_type["删除"] == "FADBD8"
        assert rgb_by_type["修改"] == "FCF3CF"
        assert "干态制动要求加严且需 2 台样机" in notes
    finally:
        wb.close()

    # 5. History persistence reload
    r_hist = client.get(f"/api/comparisons/{cid}")
    assert r_hist.status_code == 200
    assert r_hist.json()["reviews"][dry_uid]["tag"] == "starred"
