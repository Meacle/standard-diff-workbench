"""SQLite storage layer for Protocol Excel Diff Workbench."""
from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime, timezone
import json
from pathlib import Path
import sqlite3
from typing import Any, Iterator
import uuid

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
UPLOADS_DIR = DATA_DIR / "uploads"
LIBRARY_DIR = DATA_DIR / "library_files"
DEFAULT_DB_PATH = DATA_DIR / "diff_workbench.db"


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _resolve_db_path(db_path: Path | None = None) -> Path:
    path = Path(db_path) if db_path is not None else DEFAULT_DB_PATH
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


@contextmanager
def _connect(db_path: Path | None = None) -> Iterator[sqlite3.Connection]:
    path = _resolve_db_path(db_path)
    conn = sqlite3.connect(str(path), timeout=30.0)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA busy_timeout = 30000")
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db(db_path: Path | None = None) -> Path:
    path = _resolve_db_path(db_path)
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    LIBRARY_DIR.mkdir(parents=True, exist_ok=True)
    with _connect(path) as conn:
        conn.execute("PRAGMA journal_mode = WAL")
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS comparisons (
                id TEXT PRIMARY KEY,
                mode TEXT NOT NULL DEFAULT 'excel',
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

            CREATE TABLE IF NOT EXISTS row_reviews (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                comparison_id TEXT NOT NULL,
                row_uid TEXT NOT NULL,
                tag TEXT NOT NULL DEFAULT '',
                note TEXT NOT NULL DEFAULT '',
                ai_summary TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL,
                UNIQUE(comparison_id, row_uid),
                FOREIGN KEY (comparison_id) REFERENCES comparisons(id) ON DELETE CASCADE
            );

            CREATE INDEX IF NOT EXISTS idx_row_reviews_comp
                ON row_reviews(comparison_id);

            CREATE TABLE IF NOT EXISTS api_configs (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                base_url TEXT NOT NULL DEFAULT '',
                api_key TEXT NOT NULL DEFAULT '',
                model TEXT NOT NULL DEFAULT '',
                models_json TEXT NOT NULL DEFAULT '[]',
                updated_at TEXT NOT NULL DEFAULT ''
            );
            """
        )
        # Idempotent migration for existing databases created before dual-mode upgrade
        cols = {row["name"] for row in conn.execute("PRAGMA table_info(comparisons)").fetchall()}
        if "mode" not in cols:
            conn.execute("ALTER TABLE comparisons ADD COLUMN mode TEXT NOT NULL DEFAULT 'excel'")
        _ensure_library_schema(conn)
    return path


def _ensure_library_schema(conn: sqlite3.Connection) -> None:
    """Idempotent library tables. FTS5 is rebuilt only when the virtual table is absent."""
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS library_documents (
            id TEXT PRIMARY KEY,
            doc_type TEXT NOT NULL,
            family_code TEXT NOT NULL DEFAULT '',
            standard_code TEXT NOT NULL DEFAULT '',
            version_label TEXT NOT NULL DEFAULT '',
            version_year INTEGER,
            title TEXT NOT NULL DEFAULT '',
            status TEXT NOT NULL DEFAULT 'active',
            is_latest INTEGER NOT NULL DEFAULT 0,
            file_path TEXT NOT NULL DEFAULT '',
            file_ext TEXT NOT NULL DEFAULT '',
            page_count INTEGER NOT NULL DEFAULT 0,
            tags_json TEXT NOT NULL DEFAULT '[]',
            supersedes_doc_id TEXT,
            source_filename TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_library_docs_code
            ON library_documents(standard_code, is_latest);
        CREATE INDEX IF NOT EXISTS idx_library_docs_family
            ON library_documents(family_code);

        CREATE TABLE IF NOT EXISTS library_clauses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            doc_id TEXT NOT NULL,
            clause_no TEXT NOT NULL DEFAULT '',
            clause_title TEXT NOT NULL DEFAULT '',
            content TEXT NOT NULL DEFAULT '',
            page_start INTEGER,
            page_end INTEGER,
            references_json TEXT NOT NULL DEFAULT '[]',
            FOREIGN KEY (doc_id) REFERENCES library_documents(id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS idx_library_clauses_doc
            ON library_clauses(doc_id);
        CREATE INDEX IF NOT EXISTS idx_library_clauses_no
            ON library_clauses(doc_id, clause_no);
        """
    )
    exists = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'library_clauses_fts'"
    ).fetchone()
    if exists is None:
        conn.execute(
            """
            CREATE VIRTUAL TABLE library_clauses_fts USING fts5(
                clause_id UNINDEXED,
                doc_id UNINDEXED,
                standard_code,
                version_label,
                clause_no,
                clause_title,
                content,
                tokenize='unicode61 remove_diacritics 2'
            )
            """
        )
    columns = {row["name"] for row in conn.execute("PRAGMA table_info(library_documents)").fetchall()}
    additions = {
        "datasheet_ref": "TEXT NOT NULL DEFAULT ''",
        "report_template_status": "TEXT NOT NULL DEFAULT ''",
        "sop_ref": "TEXT NOT NULL DEFAULT ''",
        "last_checked_at": "TEXT NOT NULL DEFAULT ''",
        "revision_comparison_id": "TEXT NOT NULL DEFAULT ''",
    }
    for name, typedef in additions.items():
        if name not in columns:
            conn.execute(f"ALTER TABLE library_documents ADD COLUMN {name} {typedef}")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS clause_notes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            doc_id TEXT NOT NULL,
            clause_id INTEGER,
            clause_no TEXT NOT NULL DEFAULT '',
            equipment_code TEXT NOT NULL DEFAULT '',
            fixture_tip TEXT NOT NULL DEFAULT '',
            fail_points TEXT NOT NULL DEFAULT '',
            audit_note TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL,
            FOREIGN KEY (doc_id) REFERENCES library_documents(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_clause_notes_doc ON clause_notes(doc_id, clause_no)")


def save_comparison(
    old_filename: str,
    new_filename: str,
    old_file_path: str,
    new_file_path: str,
    options: dict[str, Any],
    summary: dict[str, Any],
    result: dict[str, Any],
    comparison_id: str | None = None,
    mode: str = "excel",
    db_path: Path | None = None,
) -> str:
    cid = comparison_id or uuid.uuid4().hex[:12]
    now = _now_iso()
    norm_mode = "doc" if mode == "doc" else "excel"
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO comparisons (
                id, mode, created_at, updated_at, old_filename, new_filename,
                old_file_path, new_file_path, options_json, summary_json, result_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                cid,
                norm_mode,
                now,
                now,
                old_filename,
                new_filename,
                old_file_path,
                new_file_path,
                json.dumps(options, ensure_ascii=False),
                json.dumps(summary, ensure_ascii=False),
                json.dumps(result, ensure_ascii=False),
            ),
        )
    return cid


def merge_ai_assessment(
    comparison_id: str,
    assessment: dict[str, Any],
    db_path: Path | None = None,
) -> bool:
    """Store the AI overview and per-row levels inside the saved comparison."""
    now = _now_iso()
    with _connect(db_path) as conn:
        row = conn.execute(
            "SELECT result_json FROM comparisons WHERE id = ?",
            (comparison_id,),
        ).fetchone()
        if row is None:
            return False
        result = json.loads(row["result_json"] or "{}")
        result["ai_assessment"] = assessment
        cur = conn.execute(
            "UPDATE comparisons SET result_json = ?, updated_at = ? WHERE id = ?",
            (json.dumps(result, ensure_ascii=False), now, comparison_id),
        )
        return cur.rowcount > 0


def update_comparison_result(
    comparison_id: str,
    options: dict[str, Any],
    summary: dict[str, Any],
    result: dict[str, Any],
    db_path: Path | None = None,
) -> bool:
    now = _now_iso()
    with _connect(db_path) as conn:
        cur = conn.execute(
            """
            UPDATE comparisons
               SET updated_at = ?,
                   options_json = ?,
                   summary_json = ?,
                   result_json = ?
             WHERE id = ?
            """,
            (
                now,
                json.dumps(options, ensure_ascii=False),
                json.dumps(summary, ensure_ascii=False),
                json.dumps(result, ensure_ascii=False),
                comparison_id,
            ),
        )
        return cur.rowcount > 0


def list_comparisons(limit: int = 50, db_path: Path | None = None) -> list[dict[str, Any]]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT id, mode, created_at, updated_at, old_filename, new_filename, summary_json
              FROM comparisons
             ORDER BY created_at DESC, rowid DESC
             LIMIT ?
            """,
            (limit,),
        ).fetchall()
    return [
        {
            "id": r["id"],
            "mode": r["mode"] or "excel",
            "created_at": r["created_at"],
            "updated_at": r["updated_at"],
            "old_filename": r["old_filename"],
            "new_filename": r["new_filename"],
            "summary": json.loads(r["summary_json"] or "{}"),
        }
        for r in rows
    ]


def get_comparison(comparison_id: str, db_path: Path | None = None) -> dict[str, Any] | None:
    with _connect(db_path) as conn:
        row = conn.execute(
            "SELECT * FROM comparisons WHERE id = ?",
            (comparison_id,),
        ).fetchone()
        if row is None:
            return None
        review_rows = conn.execute(
            "SELECT row_uid, tag, note, ai_summary, updated_at FROM row_reviews WHERE comparison_id = ?",
            (comparison_id,),
        ).fetchall()

    reviews = {
        r["row_uid"]: {
            "row_uid": r["row_uid"],
            "tag": r["tag"],
            "note": r["note"],
            "ai_summary": r["ai_summary"],
            "updated_at": r["updated_at"],
        }
        for r in review_rows
    }
    return {
        "id": row["id"],
        "mode": row["mode"] or "excel",
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
        "old_filename": row["old_filename"],
        "new_filename": row["new_filename"],
        "old_file_path": row["old_file_path"],
        "new_file_path": row["new_file_path"],
        "options": json.loads(row["options_json"] or "{}"),
        "summary": json.loads(row["summary_json"] or "{}"),
        "result": json.loads(row["result_json"] or "{}"),
        "reviews": reviews,
    }


def delete_comparison(comparison_id: str, db_path: Path | None = None) -> bool:
    with _connect(db_path) as conn:
        cur = conn.execute("DELETE FROM comparisons WHERE id = ?", (comparison_id,))
        return cur.rowcount > 0


def upsert_row_review(
    comparison_id: str,
    row_uid: str,
    tag: str | None = None,
    note: str | None = None,
    ai_summary: str | None = None,
    db_path: Path | None = None,
) -> dict[str, Any]:
    now = _now_iso()
    with _connect(db_path) as conn:
        existing = conn.execute(
            "SELECT tag, note, ai_summary FROM row_reviews WHERE comparison_id = ? AND row_uid = ?",
            (comparison_id, row_uid),
        ).fetchone()

        new_tag = tag if tag is not None else (existing["tag"] if existing else "")
        new_note = note if note is not None else (existing["note"] if existing else "")
        new_ai = ai_summary if ai_summary is not None else (existing["ai_summary"] if existing else "")

        conn.execute(
            """
            INSERT INTO row_reviews (comparison_id, row_uid, tag, note, ai_summary, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(comparison_id, row_uid) DO UPDATE SET
                tag = excluded.tag,
                note = excluded.note,
                ai_summary = excluded.ai_summary,
                updated_at = excluded.updated_at
            """,
            (comparison_id, row_uid, new_tag, new_note, new_ai, now),
        )
    return {
        "row_uid": row_uid,
        "tag": new_tag,
        "note": new_note,
        "ai_summary": new_ai,
        "updated_at": now,
    }


def get_api_config(db_path: Path | None = None) -> dict[str, Any]:
    with _connect(db_path) as conn:
        row = conn.execute(
            "SELECT base_url, api_key, model, models_json, updated_at FROM api_configs WHERE id = 1"
        ).fetchone()
    if row is None:
        return {
            "base_url": "",
            "api_key": "",
            "model": "",
            "models": [],
            "updated_at": "",
        }
    return {
        "base_url": row["base_url"],
        "api_key": row["api_key"],
        "model": row["model"],
        "models": json.loads(row["models_json"] or "[]"),
        "updated_at": row["updated_at"],
    }


def save_api_config(
    base_url: str,
    api_key: str,
    model: str,
    models: list[str] | None = None,
    db_path: Path | None = None,
) -> dict[str, Any]:
    now = _now_iso()
    current = get_api_config(db_path=db_path)
    model_list = models if models is not None else current.get("models", [])
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO api_configs (id, base_url, api_key, model, models_json, updated_at)
            VALUES (1, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                base_url = excluded.base_url,
                api_key = excluded.api_key,
                model = excluded.model,
                models_json = excluded.models_json,
                updated_at = excluded.updated_at
            """,
            (
                base_url.strip(),
                api_key.strip(),
                model.strip(),
                json.dumps(model_list, ensure_ascii=False),
                now,
            ),
        )
    return {
        "base_url": base_url.strip(),
        "api_key": api_key.strip(),
        "model": model.strip(),
        "models": model_list,
        "updated_at": now,
    }
