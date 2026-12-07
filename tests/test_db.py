"""Tests for SQLite persistence layer (app/db.py)."""
from __future__ import annotations

from pathlib import Path
import sqlite3

from app.db import (
    delete_comparison,
    get_api_config,
    get_comparison,
    init_db,
    list_comparisons,
    save_api_config,
    save_comparison,
    update_comparison_result,
    upsert_row_review,
)


def test_comparison_crud_and_cascade_delete(tmp_path: Path):
    db_path = tmp_path / "diff_workbench.db"
    init_db(db_path)

    cid = save_comparison(
        old_filename="Walmart_2025.xlsx",
        new_filename="Walmart_2026.xlsm",
        old_file_path="/tmp/old.xlsx",
        new_file_path="/tmp/new.xlsm",
        options={"ignore_whitespace": True, "ignore_newlines": True},
        summary={"total": 10, "added": 2, "deleted": 1, "modified": 3, "unchanged": 4},
        result={"sheets": [{"sheet_index": 0, "old_sheet": "Mech", "new_sheet": "Mech", "rows": []}]},
        db_path=db_path,
    )

    items = list_comparisons(db_path=db_path)
    assert len(items) == 1
    assert items[0]["id"] == cid
    assert items[0]["summary"]["modified"] == 3

    upsert_row_review(cid, "0:1", tag="starred", note="加严至 60N", ai_summary="测试要求加严", db_path=db_path)

    loaded = get_comparison(cid, db_path=db_path)
    assert loaded is not None
    assert loaded["old_filename"] == "Walmart_2025.xlsx"
    assert loaded["reviews"]["0:1"]["tag"] == "starred"
    assert loaded["reviews"]["0:1"]["note"] == "加严至 60N"
    assert loaded["reviews"]["0:1"]["ai_summary"] == "测试要求加严"

    assert update_comparison_result(
        cid,
        options={"ignore_whitespace": False},
        summary={"total": 10, "added": 2, "deleted": 1, "modified": 4, "unchanged": 3},
        result={"sheets": []},
        db_path=db_path,
    )
    loaded2 = get_comparison(cid, db_path=db_path)
    assert loaded2["summary"]["modified"] == 4
    assert loaded2["options"]["ignore_whitespace"] is False

    assert delete_comparison(cid, db_path=db_path) is True
    assert get_comparison(cid, db_path=db_path) is None

    # Verify foreign-key cascade deleted row_reviews
    with sqlite3.connect(db_path) as conn:
        count = conn.execute("SELECT COUNT(*) FROM row_reviews WHERE comparison_id = ?", (cid,)).fetchone()[0]
    assert count == 0


def test_partial_review_upsert_preserves_existing_fields(tmp_path: Path):
    db_path = tmp_path / "diff_workbench.db"
    init_db(db_path)
    cid = save_comparison(
        old_filename="old.xlsx",
        new_filename="new.xlsx",
        old_file_path="",
        new_file_path="",
        options={},
        summary={},
        result={},
        db_path=db_path,
    )

    upsert_row_review(cid, "0:5", tag="starred", note="重点核对", db_path=db_path)
    upsert_row_review(cid, "0:5", ai_summary="实质加严", db_path=db_path)
    review = upsert_row_review(cid, "0:5", note="已与实验室确认", db_path=db_path)

    assert review["tag"] == "starred"
    assert review["note"] == "已与实验室确认"
    assert review["ai_summary"] == "实质加严"


def test_api_config_roundtrip(tmp_path: Path):
    db_path = tmp_path / "diff_workbench.db"
    init_db(db_path)

    default_cfg = get_api_config(db_path=db_path)
    assert default_cfg["base_url"] == ""
    assert default_cfg["api_key"] == ""
    assert default_cfg["model"] == ""
    assert default_cfg["models"] == []

    saved = save_api_config(
        base_url="https://api.example.com/v1",
        api_key="sk-test-123",
        model="gpt-4o-mini",
        models=["gpt-4o-mini", "gpt-4o"],
        db_path=db_path,
    )
    assert saved["model"] == "gpt-4o-mini"

    loaded = get_api_config(db_path=db_path)
    assert loaded["base_url"] == "https://api.example.com/v1"
    assert loaded["api_key"] == "sk-test-123"
    assert loaded["model"] == "gpt-4o-mini"
    assert loaded["models"] == ["gpt-4o-mini", "gpt-4o"]


def test_legacy_db_mode_migration_and_doc_mode_roundtrip(tmp_path: Path):
    """Existing DB without `mode` column migrates cleanly to 'excel', and new 'doc' records persist."""
    db_path = tmp_path / "legacy.db"
    with sqlite3.connect(db_path) as conn:
        conn.executescript(
            """
            CREATE TABLE comparisons (
                id TEXT PRIMARY KEY,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                old_filename TEXT NOT NULL,
                new_filename TEXT NOT NULL,
                old_file_path TEXT NOT NULL DEFAULT '',
                new_file_path TEXT NOT NULL DEFAULT '',
                options_json TEXT NOT NULL DEFAULT '{}',
                summary_json TEXT NOT NULL DEFAULT '{}',
                result_json TEXT NOT NULL DEFAULT '{}'
            );
            INSERT INTO comparisons (id, created_at, updated_at, old_filename, new_filename)
            VALUES ('legacy01', '2026-12-01T10:00:00', '2026-12-01T10:00:00', 'old.xlsx', 'new.xlsx');
            """
        )

    # Idempotent migration on init_db
    init_db(db_path)
    init_db(db_path)

    legacy = get_comparison("legacy01", db_path=db_path)
    assert legacy is not None
    assert legacy["mode"] == "excel"

    doc_cid = save_comparison(
        old_filename="ISO_4210_2014.pdf",
        new_filename="ISO_4210_2023.pdf",
        old_file_path="/tmp/old.pdf",
        new_file_path="/tmp/new.pdf",
        options={"crop_header_footer": True},
        summary={"total": 20, "added": 2, "deleted": 1, "modified": 4, "renumbered": 3, "unchanged": 10},
        result={"clauses": []},
        mode="doc",
        db_path=db_path,
    )
    loaded_doc = get_comparison(doc_cid, db_path=db_path)
    assert loaded_doc["mode"] == "doc"

    items = list_comparisons(db_path=db_path)
    modes_by_id = {it["id"]: it["mode"] for it in items}
    assert modes_by_id["legacy01"] == "excel"
    assert modes_by_id[doc_cid] == "doc"
