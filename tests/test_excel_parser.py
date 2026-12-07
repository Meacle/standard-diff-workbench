"""Tests for anti-misalignment Excel parser (app/excel_parser.py)."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
from openpyxl import Workbook

from app.excel_parser import (
    format_cell_value,
    inspect_workbook,
    match_sheets,
    parse_sheet_table,
)


def test_unmerge_vertical_and_horizontal_cells(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mechanical"
    ws.append(["Category", "Test Property", "Requirement", "Test Method"])
    ws.append(["Mechanical Hazards", "Sharp Edges", "No accessible sharp edges", "16 CFR 1500.49"])
    ws.append([None, "Sharp Points", "No accessible sharp points", "16 CFR 1500.48"])
    ws.append([None, "Small Parts", "Shared requirement note", None])
    ws.merge_cells("A2:A4")
    ws.merge_cells("C4:D4")

    fp = tmp_path / "merged.xlsx"
    wb.save(fp)

    table = parse_sheet_table(fp, "Mechanical")
    assert table["header_row"] == 1
    assert table["merged_count"] == 2
    assert len(table["rows"]) == 3
    assert [r["cells"]["Category"] for r in table["rows"]] == [
        "Mechanical Hazards",
        "Mechanical Hazards",
        "Mechanical Hazards",
    ]
    assert table["rows"][2]["cells"]["Requirement"] == "Shared requirement note"
    assert table["rows"][2]["cells"]["Test Method"] == "Shared requirement note"


def test_header_detection_ignores_merged_title_banners(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Protocol"
    ws["A1"] = "WALMART HARDLINES TEST PROTOCOL - BICYCLE REV 2026"
    ws.merge_cells("A1:E1")
    ws["A2"] = "Effective Date: 2026-06-01 | Confidential"
    ws.merge_cells("A2:E2")
    ws.append(["Category", "Test Property", "Requirement", "Test Method", "Sample Size"])
    ws.append(["Braking", "Wet Brake Stop", "Stop within 5.5m", "ISO 4210-4", "2"])
    ws.append(["Braking", "Dry Brake Stop", "Stop within 3.5m", "ISO 4210-4", "2"])
    ws.merge_cells("A4:A5")

    fp = tmp_path / "banner.xlsx"
    wb.save(fp)

    info = inspect_workbook(fp)
    sheet = info["sheets"][0]
    assert sheet["detected_header_row"] == 3
    assert sheet["headers"] == ["Category", "Test Property", "Requirement", "Test Method", "Sample Size"]
    assert "Test Property" in sheet["recommended_keys"]
    assert sheet["recommended_category_col"] == "Category"


def test_xlsm_data_only_and_value_formatting(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Test Property", "Effective Date", "Force (N)", "Tolerance (mm)"])
    ws.append(["Pull Test", datetime(2026, 5, 1, 0, 0), 50.0, 12.5])
    # Add ghost empty rows/columns far below
    ws.cell(row=40, column=12, value=None)

    fp = tmp_path / "protocol_macro.xlsm"
    wb.save(fp)

    table = parse_sheet_table(fp, "Data")
    assert len(table["rows"]) == 1
    assert table["headers"] == ["Test Property", "Effective Date", "Force (N)", "Tolerance (mm)"]
    row = table["rows"][0]["cells"]
    assert row["Effective Date"] == "2026-05-01"
    assert row["Force (N)"] == "50"
    assert row["Tolerance (mm)"] == "12.5"
    assert format_cell_value(None) == ""
    assert format_cell_value(True) == "TRUE"


def test_ignore_hidden_rows_and_hidden_columns_by_default(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Protocol"
    ws.append(["Category", "Test Property", "HelperCol1", "HelperCol2", "Requirement", "InternalFlag"])
    ws.append(["Mechanical", "Hidden Test Item", "X", "Y", "Should be skipped", "H"])
    ws.append([None, "Sharp Edges", "X2", "Y2", "No sharp edges", "V"])
    ws.append([None, "Impact Test", "X3", "Y3", "Pass 1.2m drop", "V"])
    # Vertical merge starts on hidden row 2 and covers visible rows 3-4!
    ws.merge_cells("A2:A4")

    # Hide row 2
    ws.row_dimensions[2].hidden = True
    # Hide columns C..D as a grouped range AND column F individually
    ws.column_dimensions.group("C", "D", hidden=True)
    ws.column_dimensions["F"].hidden = True

    fp = tmp_path / "hidden_cols_rows.xlsx"
    wb.save(fp)

    table = parse_sheet_table(fp, "Protocol")
    assert table["headers"] == ["Category", "Test Property", "Requirement"]
    assert table["hidden_rows_skipped"] == 1
    assert table["hidden_cols_skipped"] == 3
    assert len(table["rows"]) == 2
    # Even though row 2 was hidden, rows 3 and 4 MUST still inherit "Mechanical" from A2:A4!
    assert [r["cells"]["Category"] for r in table["rows"]] == ["Mechanical", "Mechanical"]
    assert [r["cells"]["Test Property"] for r in table["rows"]] == ["Sharp Edges", "Impact Test"]
    assert [r["excel_row"] for r in table["rows"]] == [3, 4]


def test_duplicate_headers_and_composite_key_recommendation(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Dup"
    ws.append(["Category", "Test Property", "Notes", "Notes"])
    ws.append(["Mechanical", "Labeling", "Check frame sticker", "Lab A"])
    ws.append(["Packaging", "Labeling", "Check carton barcode", "Lab B"])
    ws.append(["Electrical", "Labeling", "Check battery warning", "Lab C"])

    fp = tmp_path / "dup.xlsx"
    wb.save(fp)

    table = parse_sheet_table(fp, "Dup")
    assert table["headers"] == ["Category", "Test Property", "Notes", "Notes (2)"]
    # Since "Test Property" alone has low uniqueness (1/3), composite key must include 2 columns
    assert len(table["recommended_keys"]) == 2
    assert "Test Property" in table["recommended_keys"]
    assert "Category" in table["recommended_keys"]


def test_match_sheets_exact_and_case_insensitive():
    old_sheets = [
        {"name": "Mechanical", "hidden": False},
        {"name": "Labeling ", "hidden": False},
        {"name": "Obsolete Tab", "hidden": False},
        {"name": "HiddenHelper", "hidden": True},
    ]
    new_sheets = [
        {"name": "Mechanical", "hidden": False},
        {"name": "labeling", "hidden": False},
        {"name": "PFAS New", "hidden": False},
        {"name": "HiddenHelper", "hidden": True},
    ]
    matches = match_sheets(old_sheets, new_sheets)
    by_pair = {(m["old_sheet"], m["new_sheet"]): m for m in matches}
    assert by_pair[("Mechanical", "Mechanical")]["enabled"] is True
    assert by_pair[("Labeling ", "labeling")]["enabled"] is True
    assert by_pair[("HiddenHelper", "HiddenHelper")]["enabled"] is False
    assert ("Obsolete Tab", None) in by_pair
    assert (None, "PFAS New") in by_pair
