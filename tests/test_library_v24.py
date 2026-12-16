"""Strictness direction, lab notes, supersession, and snapshot merge."""
from __future__ import annotations

from datetime import date
from pathlib import Path
import io
import json
import zipfile

from docx import Document

from app.db import save_api_config
from app.library_service import (
    apply_strictness_payload,
    compare_documents,
    export_snapshot,
    import_snapshot,
    ingest_file,
    needs_standard_check,
    penetrate_question,
    save_clause_note,
    search_library,
    update_document,
    version_chain,
)
from tests.test_library_v22 import _use_tmp_library


def _docx(path: Path, lines: list[str]) -> None:
    document = Document()
    for line in lines:
        document.add_paragraph(line)
    document.save(str(path))


def test_braking_distance_is_stricter_when_smaller_and_unknown_is_neutral(tmp_path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    short = tmp_path / "ISO 4210-2-2023-a.docx"
    long = tmp_path / "EN 4210-2-2023-b.docx"
    _docx(short, ["5.2 Brake", "Stopping distance 5.5 m."])
    _docx(long, ["5.2 Brake", "Stopping distance 7.0 m."])
    left = ingest_file(short, overrides={"standard_code": "ISO 4210-2", "version_label": "2023A", "version_year": 2023})
    right = ingest_file(long, overrides={"standard_code": "EN 4210-2", "version_label": "2023B", "version_year": 2023})
    matrix = compare_documents([left["id"], right["id"]], "制动距离")
    assert matrix["strictness_direction"] == "lower_is_stricter"
    assert matrix["worst_case"]["value"] == 5.5
    assert matrix["worst_case"]["doc_id"] == left["id"]

    vague_a = tmp_path / "A-index.docx"
    vague_b = tmp_path / "B-index.docx"
    _docx(vague_a, ["1 Index", "The index value is 3."])
    _docx(vague_b, ["1 Index", "The index value is 9."])
    a = ingest_file(vague_a, overrides={"standard_code": "LAB A", "version_label": "1"})
    b = ingest_file(vague_b, overrides={"standard_code": "LAB B", "version_label": "1"})
    unknown = compare_documents([a["id"], b["id"]], "index value")
    assert unknown["strictness_direction"] == "non_comparable"
    assert unknown["worst_case"]["doc_id"] == ""
    assert "核对上下限方向" in unknown["worst_case"]["reason"]
    flipped = apply_strictness_payload(unknown, {"strictness_direction": "higher_is_stricter", "reason": "模型判定越大越严"})
    assert flipped["strictness_direction"] == "higher_is_stricter"
    assert flipped["worst_case"]["value"] == 9


def test_clause_note_is_returned_with_retrieval(tmp_path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    path = tmp_path / "ISO 4210-2-2023.docx"
    _docx(path, ["4.2 Frame fatigue", "The frame fatigue test uses the stated load."])
    doc = ingest_file(path)
    clauses = search_library("frame fatigue", latest_only=True)
    note = save_clause_note(
        doc["id"],
        clauses[0]["clause_id"],
        {"equipment_code": "HG22-3", "fixture_tip": "夹具居中", "fail_points": "焊缝开裂", "audit_note": "客户豁免需记录"},
    )
    assert note["equipment_code"] == "HG22-3"
    found = penetrate_question("ISO 4210-2 frame fatigue")
    assert found["hits"][0]["lab_note"]["equipment_code"] == "HG22-3"


def test_supersession_chain_and_check_reminder(tmp_path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    old = ingest_file(tmp_path / "old.docx" if False else _write(tmp_path, "ISO 4210-2-2013.docx", ["1 Scope", "Old."]), overrides={"status": "obsolete"})
    new = ingest_file(_write(tmp_path, "ISO 4210-2-2024.docx", ["1 Scope", "New."]))
    linked = update_document(new["id"], {"supersedes_doc_id": old["id"], "last_checked_at": "2020-01-01"})
    chain = version_chain(new["id"])
    assert [item["version_label"] for item in chain] == ["2013", "2024"]
    assert linked["needs_check"] is True
    fresh = update_document(new["id"], {"last_checked_at": date.today().isoformat()})
    assert needs_standard_check(fresh) is False


def _write(tmp_path: Path, name: str, lines: list[str]) -> Path:
    path = tmp_path / name
    _docx(path, lines)
    return path


def test_snapshot_excludes_secrets_and_merges_without_overwrite(tmp_path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    save_api_config("https://example.invalid", "sk-secret-value", "demo", db_path=tmp_path / "library.db")
    local = ingest_file(_write(tmp_path, "ISO 4210-2-2023.docx", ["4.2 Keep local", "Local requirement stays."]))
    save_clause_note(local["id"], search_library("Local requirement", latest_only=False)[0]["clause_id"], {"equipment_code": "LOCAL"})
    payload = export_snapshot(full=False)
    raw = zipfile.ZipFile(io.BytesIO(payload)).read("manifest.json")
    assert b"sk-secret-value" not in raw
    assert b"api_key" not in raw.lower()

    slipped = io.BytesIO()
    with zipfile.ZipFile(slipped, "w") as archive:
        archive.writestr("../secret.txt", "nope")
        archive.writestr("manifest.json", raw)
    try:
        import_snapshot(slipped.getvalue())
        raised = False
    except ValueError:
        raised = True
    assert raised is True

    manifest = json.loads(raw)
    extra_doc = dict(manifest["documents"][0])
    extra_doc["id"] = "remoteid"
    extra_doc["standard_code"] = "ISO 9999-1"
    extra_doc["version_label"] = "2024"
    extra_doc["title"] = "Remote only"
    extra_clause = {
        "id": 99,
        "doc_id": "remoteid",
        "clause_no": "1",
        "clause_title": "Remote",
        "content": "remote unique token alphabravo",
        "page_start": 1,
        "page_end": 1,
        "references_json": "[]",
    }
    extra_note = {
        "doc_id": manifest["documents"][0]["id"],
        "clause_id": 1,
        "clause_no": manifest["clauses"][0]["clause_no"],
        "equipment_code": "REMOTE",
        "fixture_tip": "",
        "fail_points": "",
        "audit_note": "",
        "updated_at": "2026-01-01T00:00:00",
    }
    manifest["documents"].append(extra_doc)
    manifest["clauses"].append(extra_clause)
    manifest["notes"].append(extra_note)
    packed = io.BytesIO()
    with zipfile.ZipFile(packed, "w") as archive:
        archive.writestr("manifest.json", json.dumps(manifest))
    stats = import_snapshot(packed.getvalue())
    assert stats["added"] == 1
    assert stats["skipped"] == 1
    assert stats["notes_merged"] == 1
    local_hits = search_library("Local requirement stays", latest_only=False)
    assert local_hits and "Local requirement stays" in local_hits[0]["content"]
    assert search_library("alphabravo", latest_only=False)
