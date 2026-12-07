"""Tests for highlighted Excel report exporter (app/excel_exporter.py)."""
from __future__ import annotations

from io import BytesIO
from openpyxl import load_workbook

from app.excel_exporter import build_export_filename, export_diff_report_bytes


def test_filename_format_and_windows_sanitization():
    name = build_export_filename(
        "Walmart:Bicycle/v2025*.xlsx",
        'Walmart_Bicycle?"v2026".xlsm',
        date_str="20261206",
    )
    assert name.startswith("Protocol差异对比_")
    assert name.endswith("_20261206.xlsx")
    assert ".xlsm" not in name
    for bad in '\\/:*?"<>|':
        assert bad not in name


def test_workbook_sheets_styles_and_highlights():
    comparison = {
        "id": "cmp001",
        "created_at": "2026-12-06T01:30:00+08:00",
        "old_filename": "Walmart_2025.xlsx",
        "new_filename": "Walmart_2026.xlsm",
        "options": {"ignore_whitespace": True, "ignore_newlines": True, "ignore_hidden": True},
        "summary": {
            "total": 4,
            "added": 1,
            "deleted": 1,
            "modified": 1,
            "unchanged": 1,
            "changed_total": 3,
            "sheets_count": 1,
        },
        "result": {
            "sheets": [
                {
                    "sheet_index": 0,
                    "label": "Mechanical",
                    "old_sheet": "Mechanical",
                    "new_sheet": "Mechanical",
                    "key_columns": ["Test Property"],
                    "all_columns": ["Category", "Test Property", "Requirement", "Sample Size"],
                    "stats": {"total": 4, "added": 1, "deleted": 1, "modified": 1, "unchanged": 1},
                    "rows": [
                        {
                            "row_uid": "s0:o2:n2",
                            "status": "unchanged",
                            "category": "Mechanical",
                            "key_display": "Sharp Edges",
                            "changed_columns": [],
                            "cell_diffs": {},
                            "old_cells": {"Category": "Mechanical", "Test Property": "Sharp Edges", "Requirement": "None"},
                            "new_cells": {"Category": "Mechanical", "Test Property": "Sharp Edges", "Requirement": "None"},
                        },
                        {
                            "row_uid": "s0:o0:n3",
                            "status": "added",
                            "category": "Electrical",
                            "key_display": "Battery Cut-off",
                            "changed_columns": ["Category", "Test Property", "Requirement"],
                            "cell_diffs": {},
                            "old_cells": {},
                            "new_cells": {"Category": "Electrical", "Test Property": "Battery Cut-off", "Requirement": "60C max", "Sample Size": "2"},
                        },
                        {
                            "row_uid": "s0:o3:n0",
                            "status": "deleted",
                            "category": "Optics",
                            "key_display": "Old Reflector",
                            "changed_columns": ["Category", "Test Property", "Requirement"],
                            "cell_diffs": {},
                            "old_cells": {"Category": "Optics", "Test Property": "Old Reflector", "Requirement": "20 deg"},
                            "new_cells": {},
                        },
                        {
                            "row_uid": "s0:o4:n4",
                            "status": "modified",
                            "category": "Braking",
                            "key_display": "Dry Stop",
                            "changed_columns": ["Requirement", "Sample Size"],
                            "cell_diffs": {
                                "Requirement": {"old": "<= 4.0m", "new": "<= 3.5m"},
                                "Sample Size": {"old": "1", "new": "2"},
                            },
                            "old_cells": {"Category": "Braking", "Test Property": "Dry Stop", "Requirement": "<= 4.0m", "Sample Size": "1"},
                            "new_cells": {"Category": "Braking", "Test Property": "Dry Stop", "Requirement": "<= 3.5m", "Sample Size": "2"},
                        },
                    ],
                }
            ]
        },
        "reviews": {
            "s0:o4:n4": {
                "tag": "starred",
                "note": "制动距离加严，需通知实验室",
                "ai_summary": "实质加严：干态制动距离由 4.0m 缩减至 3.5m，且样机数量翻倍。",
            },
            "s0:o0:n3": {
                "tag": "reviewed",
                "note": "新增锂电温控项",
                "ai_summary": "",
            },
        },
    }

    xlsx_bytes, filename = export_diff_report_bytes(comparison)
    assert filename.startswith("Protocol差异对比_Walmart_2025_vs_Walmart_2026_")
    assert filename.endswith(".xlsx")

    wb = load_workbook(BytesIO(xlsx_bytes))
    try:
        assert wb.sheetnames == ["变更汇总", "全量差异明细表"]

        ws_sum = wb["变更汇总"]
        assert ws_sum.freeze_panes is not None
        summary_text = "\n".join(
            str(cell.value) for row in ws_sum.iter_rows() for cell in row if cell.value is not None
        )
        assert "Mechanical" in summary_text
        assert "Walmart_2025.xlsx" in summary_text

        ws_det = wb["全量差异明细表"]
        assert ws_det.freeze_panes == "A2"
        headers = [ws_det.cell(1, c).value for c in range(1, ws_det.max_column + 1)]
        for required_col in ("Sheet名", "变更类型", "对齐主键", "变更列名", "旧版内容", "新版内容", "工程师备注"):
            assert required_col in headers

        # Expect 4 detail rows: 1 added + 1 deleted + 2 changed columns from the modified row
        assert ws_det.max_row == 5

        type_col = headers.index("变更类型") + 1
        note_col = headers.index("工程师备注") + 1
        col_name_col = headers.index("变更列名") + 1

        fills_by_type = {}
        for r in range(2, ws_det.max_row + 1):
            c_type = ws_det.cell(r, type_col).value
            rgb = (ws_det.cell(r, type_col).fill.fgColor.rgb or "")[-6:].upper()
            fills_by_type[c_type] = rgb
            assert ws_det.cell(r, col_name_col).alignment.wrap_text is True

        assert fills_by_type["新增"] == "D5F5E3"
        assert fills_by_type["删除"] == "FADBD8"
        assert fills_by_type["修改"] == "FCF3CF"

        notes = [ws_det.cell(r, note_col).value for r in range(2, ws_det.max_row + 1)]
        assert "制动距离加严，需通知实验室" in notes
        assert "新增锂电温控项" in notes
    finally:
        wb.close()
