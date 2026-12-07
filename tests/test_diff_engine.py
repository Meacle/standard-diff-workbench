"""Tests for 4-stage anti-misalignment diff engine (app/diff_engine.py)."""
from __future__ import annotations

from pathlib import Path
from openpyxl import Workbook

from app.diff_engine import (
    build_token_diff,
    diff_sheet_tables,
    normalize_cell,
    run_workbook_diff,
)


def _make_table(sheet_name: str, headers: list[str], rows: list[tuple[int, dict[str, str]]]) -> dict:
    return {
        "sheet_name": sheet_name,
        "header_row": 1,
        "headers": headers,
        "merged_count": 0,
        "recommended_keys": [headers[0]] if headers else [],
        "recommended_category_col": "Category" if "Category" in headers else None,
        "rows": [{"excel_row": rnum, "cells": cells} for rnum, cells in rows],
    }


def test_middle_insertion_and_deletion_no_cascade_misalignment():
    headers = ["Category", "Test Property", "Requirement"]
    old_t = _make_table(
        "Mech",
        headers,
        [
            (2, {"Category": "Mechanical", "Test Property": "Sharp Edges", "Requirement": "No sharp edges"}),
            (3, {"Category": "Mechanical", "Test Property": "Old Reflector", "Requirement": "Rear 20 deg"}),
            (4, {"Category": "Mechanical", "Test Property": "Sharp Points", "Requirement": "No sharp points"}),
            (5, {"Category": "Braking", "Test Property": "Dry Stop", "Requirement": "<= 3.5m"}),
        ],
    )
    new_t = _make_table(
        "Mech",
        headers,
        [
            (2, {"Category": "Mechanical", "Test Property": "Sharp Edges", "Requirement": "No sharp edges"}),
            (3, {"Category": "Mechanical", "Test Property": "Battery Thermal", "Requirement": "Cut off at 60C"}),
            (4, {"Category": "Mechanical", "Test Property": "Sharp Points", "Requirement": "No sharp points"}),
            (5, {"Category": "Braking", "Test Property": "Wet Stop", "Requirement": "<= 5.5m"}),
            (6, {"Category": "Braking", "Test Property": "Dry Stop", "Requirement": "<= 3.5m"}),
        ],
    )

    res = diff_sheet_tables(old_t, new_t, key_columns=["Test Property"], category_col="Category")
    assert res["stats"] == {"total": 6, "added": 2, "deleted": 1, "modified": 0, "unchanged": 3}

    by_key = {r["key_display"]: r for r in res["rows"]}
    assert by_key["Sharp Edges"]["status"] == "unchanged"
    assert by_key["Sharp Points"]["old_row"] == 4
    assert by_key["Sharp Points"]["new_row"] == 4
    assert by_key["Dry Stop"]["old_row"] == 5
    assert by_key["Dry Stop"]["new_row"] == 6
    assert by_key["Old Reflector"]["status"] == "deleted"
    assert by_key["Battery Thermal"]["status"] == "added"
    assert by_key["Wet Stop"]["status"] == "added"

    # Reading order: Deleted "Old Reflector" (which followed Sharp Edges in old) sits right after Sharp Edges
    ordered_keys = [r["key_display"] for r in res["rows"]]
    assert ordered_keys.index("Sharp Edges") < ordered_keys.index("Old Reflector") < ordered_keys.index("Sharp Points")


def test_modified_row_token_diff_bilingual():
    segs_en = build_token_diff("Drop from 1.0m onto steel", "Drop from 1.2m onto concrete")
    deleted_en = [s["text"] for s in segs_en if s["op"] == "delete"]
    inserted_en = [s["text"] for s in segs_en if s["op"] == "insert"]
    assert "1.0m" in deleted_en and "steel" in deleted_en
    assert "1.2m" in inserted_en and "concrete" in inserted_en

    segs_zh = build_token_diff("锐利边缘拉力不得超过50N", "锐利边缘拉力不得超过65N")
    deleted_zh = "".join(s["text"] for s in segs_zh if s["op"] == "delete")
    inserted_zh = "".join(s["text"] for s in segs_zh if s["op"] == "insert")
    assert deleted_zh == "50N"
    assert inserted_zh == "65N"


def test_fuzzy_match_tweaked_primary_key_vs_unrelated():
    headers = ["Category", "Test Property", "Requirement"]
    old_t = _make_table(
        "Mech",
        headers,
        [
            (2, {"Category": "Mechanical", "Test Property": "Drop Test (1.0m)", "Requirement": "Drop 3 times from 1.0m onto concrete"}),
            (3, {"Category": "Mechanical", "Test Property": "Torque Test", "Requirement": "Apply 0.45 Nm clockwise"}),
        ],
    )
    new_t = _make_table(
        "Mech",
        headers,
        [
            (2, {"Category": "Mechanical", "Test Property": "Drop Test (1.2m)", "Requirement": "Drop 3 times from 1.2m onto concrete"}),
            (3, {"Category": "Chemical", "Test Property": "PFAS Screening", "Requirement": "Total fluorine < 100 ppm"}),
        ],
    )

    res = diff_sheet_tables(old_t, new_t, key_columns=["Test Property"], category_col="Category")
    assert res["stats"]["modified"] == 1
    assert res["stats"]["deleted"] == 1
    assert res["stats"]["added"] == 1

    mod_rows = [r for r in res["rows"] if r["status"] == "modified"]
    assert mod_rows[0]["match_type"] == "fuzzy"
    assert "Test Property" in mod_rows[0]["changed_columns"]
    assert "Requirement" in mod_rows[0]["changed_columns"]


def test_duplicate_primary_keys_disambiguated_by_category_and_body():
    headers = ["Category", "Test Property", "Requirement"]
    old_t = _make_table(
        "Dup",
        headers,
        [
            (2, {"Category": "Mechanical", "Test Property": "Labeling", "Requirement": "Warning sticker on frame"}),
            (3, {"Category": "Packaging", "Test Property": "Labeling", "Requirement": "Carton barcode UPC-A"}),
        ],
    )
    new_t = _make_table(
        "Dup",
        headers,
        [
            (2, {"Category": "Packaging", "Test Property": "Labeling", "Requirement": "Carton barcode GS1-128"}),
            (3, {"Category": "Mechanical", "Test Property": "Labeling", "Requirement": "Warning sticker on frame"}),
        ],
    )

    res = diff_sheet_tables(old_t, new_t, key_columns=["Test Property"], category_col="Category")
    assert res["stats"] == {"total": 2, "added": 0, "deleted": 0, "modified": 1, "unchanged": 1}

    unchanged = [r for r in res["rows"] if r["status"] == "unchanged"][0]
    modified = [r for r in res["rows"] if r["status"] == "modified"][0]
    assert unchanged["category"] == "Mechanical"
    assert modified["category"] == "Packaging"
    assert modified["changed_columns"] == ["Requirement"]


def test_noise_filter_toggle_and_added_removed_columns():
    assert normalize_cell("  Sharp edges \r\n not permitted  ", True, True) == "Sharp edges not permitted"
    assert normalize_cell("  Sharp edges \r\n not permitted  ", False, False) == "  Sharp edges \n not permitted  "

    old_t = _make_table(
        "Sheet1",
        ["Test Property", "Requirement", "Legacy Code"],
        [
            (2, {"Test Property": "Sharp Edges", "Requirement": "No sharp\r\nedges  ", "Legacy Code": "WM-01"}),
        ],
    )
    new_t = _make_table(
        "Sheet1",
        ["Test Property", "Requirement", "PFAS Limit"],
        [
            (2, {"Test Property": "Sharp Edges", "Requirement": "No sharp edges", "PFAS Limit": "< 100 ppm"}),
        ],
    )

    # First check pure noise row on common columns only
    old_noise = _make_table("S", ["Test Property", "Requirement"], [(2, {"Test Property": "A", "Requirement": "Hello \r\n World "})])
    new_noise = _make_table("S", ["Test Property", "Requirement"], [(2, {"Test Property": "A", "Requirement": "Hello World"})])
    r_ignore = diff_sheet_tables(old_noise, new_noise, key_columns=["Test Property"], ignore_whitespace=True, ignore_newlines=True)
    r_strict = diff_sheet_tables(old_noise, new_noise, key_columns=["Test Property"], ignore_whitespace=False, ignore_newlines=False)
    assert r_ignore["stats"]["unchanged"] == 1
    assert r_strict["stats"]["modified"] == 1

    # Now check added/removed columns
    r_cols = diff_sheet_tables(old_t, new_t, key_columns=["Test Property"], ignore_whitespace=True, ignore_newlines=True)
    assert r_cols["added_columns"] == ["PFAS Limit"]
    assert r_cols["removed_columns"] == ["Legacy Code"]
    assert r_cols["stats"]["modified"] == 1
    changed = r_cols["rows"][0]["changed_columns"]
    assert "PFAS Limit" in changed
    assert "Legacy Code" in changed
    assert "Requirement" not in changed  # whitespace/newline noise ignored!


def test_shifted_header_rows_end_to_end(tmp_path: Path):
    wb_old = Workbook()
    ws1 = wb_old.active
    ws1.title = "Tests"
    ws1["A1"] = "WALMART PROTOCOL 2025"
    ws1.merge_cells("A1:C1")
    ws1.append(["Category", "Test Property", "Requirement"])
    ws1.append(["Mechanical", "Handlebar Load", "500 N for 1 min"])
    old_fp = tmp_path / "old.xlsx"
    wb_old.save(old_fp)

    wb_new = Workbook()
    ws2 = wb_new.active
    ws2.title = "Tests"
    ws2["A1"] = "WALMART PROTOCOL 2026"
    ws2.merge_cells("A1:C1")
    ws2["A2"] = "Revision Notice: Updated brake & load limits"
    ws2.merge_cells("A2:C2")
    ws2.append(["Category", "Test Property", "Requirement"])
    ws2.append(["Mechanical", "Handlebar Load", "600 N for 1 min"])
    new_fp = tmp_path / "new.xlsx"
    wb_new.save(new_fp)

    summary, result = run_workbook_diff(
        old_fp,
        new_fp,
        sheet_configs=[{"old_sheet": "Tests", "new_sheet": "Tests"}],
    )
    assert summary["modified"] == 1
    assert summary["added"] == 0
    assert summary["deleted"] == 0
    sheet_res = result["sheets"][0]
    assert sheet_res["old_header_row"] == 2
    assert sheet_res["new_header_row"] == 3
    assert sheet_res["rows"][0]["old_row"] == 3
    assert sheet_res["rows"][0]["new_row"] == 4
