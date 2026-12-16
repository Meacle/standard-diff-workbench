"""Cross-part lookup, missing-standard guard, aggregate cards, and comparison matrix."""
from __future__ import annotations

from pathlib import Path

from docx import Document

from app.db import init_db
from app.library_service import (
    build_aggregate_card,
    compare_documents,
    extract_references,
    ingest_file,
    parse_aggregate_card,
    penetrate_question,
    reextract_references,
)
from tests.test_library_v22 import _use_tmp_library


def _docx(path: Path, paragraphs: list[str]) -> None:
    document = Document()
    for line in paragraphs:
        document.add_paragraph(line)
    document.save(str(path))


def test_part_reference_reaches_latest_sibling_and_reports_missing(tmp_path: Path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    part2 = tmp_path / "ISO 4210-2-2023.docx"
    part6 = tmp_path / "ISO 4210-6-2023.docx"
    old6 = tmp_path / "ISO 4210-6-2015.docx"
    _docx(part2, [
        "5.1 Frame fatigue",
        "See Part 6 and ISO 4210-6, 4.3. Also ISO 6742-2. The frame fatigue test is required.",
    ])
    _docx(old6, ["4.3 Fatigue method", "Apply 400 N for 50000 cycles."])
    _docx(part6, ["4.3 Fatigue method", "Apply 550 N for 100000 cycles."])
    requirement = ingest_file(part2)
    ingest_file(old6)
    method = ingest_file(part6)
    assert method["is_latest"] is True
    refs = extract_references(
        "See Part 6 and ISO 4210-6, 4.3. Also ISO 6742-2.",
        "ISO 4210-2",
    )
    assert "ISO 4210-6" in refs
    assert "ISO 4210-6@4.3" in refs
    assert "ISO 6742-2" in refs
    assert reextract_references(requirement["id"]) == 1

    found = penetrate_question("ISO 4210-2 frame fatigue")
    codes = {(hit["standard_code"], hit["clause_no"]) for hit in found["hits"]}
    assert ("ISO 4210-2", "5.1") in codes or any(hit["standard_code"] == "ISO 4210-2" for hit in found["hits"])
    method_hits = [hit for hit in found["hits"] if hit["standard_code"] == "ISO 4210-6"]
    assert method_hits
    assert all(hit["is_latest"] for hit in method_hits)
    assert method_hits[0]["doc_id"] == method["id"]
    assert "ISO 6742-2" in found["missing_standards"]
    card = build_aggregate_card(found)
    assert card["requirement"]["standard_code"] == "ISO 4210-2"
    assert card["method"]["standard_code"] == "ISO 4210-6"
    broken = parse_aggregate_card("not json")
    assert broken["ok"] is False
    parsed = parse_aggregate_card('{"requirement": {"text": "要求", "citation": "[ISO 4210-2:2023 · 5.1 · P.1]"}, "method": "550 N"}')
    assert parsed["ok"] is True
    assert parsed["requirement"]["text"] == "要求"
    assert "550" in parsed["method"]["text"]


def test_two_to_four_document_worst_case_matrix(tmp_path: Path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    init_db()
    mild = tmp_path / "ISO 4210-2-2023.docx"
    strict = tmp_path / "EN ISO 4210-2-2023.docx"
    _docx(mild, ["5.1 Frame fatigue", "Apply 400 N for the frame fatigue test."])
    _docx(strict, ["5.1 Frame fatigue", "Apply 900 N for the frame fatigue test. See ISO 6742-2."])
    left = ingest_file(mild)
    right = ingest_file(strict)
    matrix = compare_documents([left["id"], right["id"]], "frame fatigue")
    assert len(matrix["columns"]) == 2
    assert matrix["worst_case"]["doc_id"] == right["id"]
    assert matrix["worst_case"]["value"] == 900
    assert "ISO 6742-2" in matrix["missing_by_doc"][right["id"]]
    try:
        compare_documents([left["id"]], "frame fatigue")
        raised = False
    except ValueError:
        raised = True
    assert raised is True
