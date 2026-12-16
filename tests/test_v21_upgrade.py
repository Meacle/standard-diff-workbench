"""v2.1 noise filter, foreword, figures, AI JSON, Word report and hot-update guards."""
from __future__ import annotations

from pathlib import Path
import io
import zipfile

import pymupdf
from docx import Document

from app.ai_jobs import collect_changed_items
from app.doc_diff_engine import diff_clause_lists
from app.doc_parser import (
    extract_foreword,
    frequency_noise_keys,
    generalize_margin_line,
    parse_standard_document,
    strip_standard_years,
)
from app.llm import build_chat_body, is_reasoner_model, parse_overview, parse_triage_items
from app.updater import is_newer, is_protected, safe_extract_zip
from app.word_report import build_word_report_bytes


def test_generalize_header_and_year_noise():
    assert generalize_margin_line("ISO 4210-2:2023(E)") == "ISO ####-#:####(E)"
    assert generalize_margin_line("Page 12 of 80") == "Page ## of ##"
    keys = frequency_noise_keys(
        [
            {"ISO ####-#:####(E)", "Page # of #"},
            {"ISO ####-#:####(E)"},
            {"ISO ####-#:####(E)", "Page # of #"},
        ],
        3,
    )
    assert "ISO ####-#:####(E)" in keys
    assert strip_standard_years("See ISO 4210-2:2015 and ISO 4210-2:2023.") == "See ISO 4210-2 and ISO 4210-2."


def test_repeated_running_header_is_removed_from_body(tmp_path: Path):
    path = tmp_path / "running.pdf"
    doc = pymupdf.open()
    for index in range(4):
        page = doc.new_page(width=595, height=842)
        page.insert_text((40, 40), "ISO 4210-2:2023(E)", fontsize=9)
        page.insert_text((40, 800), f"Page {index + 1} of 4", fontsize=9)
        page.insert_text((50, 160), "4.2 Brake test", fontsize=12)
        page.insert_text((50, 190), "The lever force shall be 1200 N.", fontsize=11)
        if index == 0:
            page.insert_text((50, 220), "ISO 4210-2:2023(E)", fontsize=11)
    doc.save(str(path))
    doc.close()

    parsed = parse_standard_document(path)
    body = "\n".join(clause["content"] for clause in parsed["clauses"])
    assert "ISO 4210-2:2023(E)" not in body
    assert "1200 N" in body
    assert "ISO ####-#:####(E)" in parsed["dropped_header_keys"]


def test_foreword_and_figure_change_detection(tmp_path: Path):
    def _docx(paragraphs: list[str]) -> Path:
        document = Document()
        for text in paragraphs:
            document.add_paragraph(text)
        target = tmp_path / f"{abs(hash(tuple(paragraphs))) % 100000}.docx"
        document.save(str(target))
        return target

    old_path = _docx([
        "Foreword",
        "The main changes compared to the previous edition are editorial.",
        "4.2 Frame fatigue",
        "Apply 500 N. See Figure 1.",
    ])
    new_path = _docx([
        "Foreword",
        "The main changes compared to the previous edition are a higher load.",
        "4.2 Frame fatigue",
        "Apply 550 N. See Figure 1 and Figure 2.",
    ])
    old_doc = parse_standard_document(old_path)
    new_doc = parse_standard_document(new_path)
    foreword = extract_foreword(new_doc["clauses"])
    assert foreword["present"] is True
    assert "main changes" in foreword["main_changes"].lower()
    _stats, rows = diff_clause_lists(old_doc["clauses"], new_doc["clauses"])
    changed = next(row for row in rows if row["new_clause_id"] == "4.2")
    assert changed["figure_alert"] == "🖼️ 含图示变更"
    assert "Figure 2" in " ".join(changed["new_figure_titles"])


def test_triage_json_and_reasoner_request_shape():
    items = parse_triage_items(
        '```json\n{"items":[{"row_uid":"c:4.2|4.2","level":"substantive","summary_cn":"载荷由 500 N 提高到 550 N，加严。"}]}\n```'
    )
    assert items[0]["level"] == "SUBSTANTIVE"
    assert "550" in items[0]["summary_cn"]
    overview = parse_overview('{"conclusion":"局部加严","scale":"局部加严","equipment":"夹具不变","method":"载荷提高","datasheet":"条款未改号","labeling":"无","foreword_crosscheck":"前言已提及载荷","direction":"加严"}')
    assert overview["scale"] == "局部加严"
    reasoner = build_chat_body("deepseek-reasoner", [{"role": "user", "content": "hi"}], stream=False, temperature=0.2)
    chat = build_chat_body("deepseek-chat", [{"role": "user", "content": "hi"}], stream=False, temperature=0.2)
    assert "temperature" not in reasoner
    assert chat["temperature"] == 0.2
    assert is_reasoner_model("deepseek-reasoner") is True


def test_word_report_contains_assessment_and_signature():
    comparison = {
        "id": "cmp21",
        "mode": "doc",
        "old_filename": "ISO_old.pdf",
        "new_filename": "ISO_new.pdf",
        "created_at": "2026-12-16T12:00:00+08:00",
        "result": {
            "mode": "doc",
            "new_foreword": {"text": "Main changes compared to the previous edition: load increased."},
            "clauses": [
                {
                    "row_uid": "c:4.2|4.2",
                    "status": "modified",
                    "old_clause_id": "4.2",
                    "new_clause_id": "4.2",
                    "title": "Frame fatigue",
                    "old_content": "500 N",
                    "new_content": "550 N",
                    "old_page": "P.15",
                    "new_page": "P.18",
                    "figure_alert": "",
                },
                {
                    "row_uid": "c:9|9",
                    "status": "modified",
                    "old_clause_id": "9",
                    "new_clause_id": "9",
                    "title": "Header",
                    "old_content": "ISO 4210:2015",
                    "new_content": "ISO 4210:2023",
                    "old_page": "P.1",
                    "new_page": "P.1",
                },
            ],
            "ai_assessment": {
                "model": "deepseek-chat",
                "overview": {
                    "conclusion": "局部加严",
                    "scale": "局部加严",
                    "equipment": "现有疲劳机量程足够",
                    "method": "载荷由 500 N 提高到 550 N",
                    "datasheet": "条款号未变",
                    "labeling": "无标签变化",
                    "foreword_crosscheck": "前言已说明载荷提高",
                },
                "items": {
                    "c:4.2|4.2": {"level": "SUBSTANTIVE", "summary_cn": "疲劳载荷加严到 550 N。"},
                    "c:9|9": {"level": "NOISE", "summary_cn": "仅年代号更新。"},
                },
            },
        },
        "reviews": {"c:4.2|4.2": {"note": "夹具可继续使用"}},
    }
    payload, filename = build_word_report_bytes(comparison)
    assert filename.startswith("标准换版AI解读报告_")
    assert filename.endswith(".docx")
    document = Document(io.BytesIO(payload))
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    text += "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
    assert "局部加严" in text
    assert "疲劳载荷加严到 550 N" in text
    assert "仅年代号更新" not in text
    assert "现有设备方法满足要求" in text
    assert collect_changed_items(comparison)[0]["row_uid"] == "c:4.2|4.2"


def test_hot_update_protects_local_database(tmp_path: Path):
    assert is_newer("2.2.0", "2.1.0") is True
    assert is_newer("2.1.0", "2.1.0") is False
    assert is_protected("data/diff_workbench.db") is True
    assert is_protected("reference/sample.pdf") is True
    assert is_protected("update_config.json") is True
    assert is_protected("app/main.py") is False

    (tmp_path / "data").mkdir()
    secret = tmp_path / "data" / "diff_workbench.db"
    secret.write_bytes(b"local-secret-db")
    (tmp_path / "VERSION").write_text("2.1.0", encoding="utf-8")
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("standard-diff-workbench-main/VERSION", "2.2.0")
        archive.writestr("standard-diff-workbench-main/app/main.py", "print('updated')\n")
        archive.writestr("standard-diff-workbench-main/data/diff_workbench.db", b"remote-db")
        archive.writestr("standard-diff-workbench-main/../escape.txt", "nope")
    try:
        safe_extract_zip(buffer.getvalue(), tmp_path)
        raised = False
    except ValueError:
        raised = True
    assert raised is True
    assert secret.read_bytes() == b"local-secret-db"

    safe_buffer = io.BytesIO()
    with zipfile.ZipFile(safe_buffer, "w") as archive:
        archive.writestr("repo-main/VERSION", "2.2.0")
        archive.writestr("repo-main/app/note.py", "VALUE = 1\n")
        archive.writestr("repo-main/data/diff_workbench.db", b"remote-db")
        archive.writestr("repo-main/reference/sample.pdf", b"remote-pdf")
    result = safe_extract_zip(safe_buffer.getvalue(), tmp_path)
    assert secret.read_bytes() == b"local-secret-db"
    assert (tmp_path / "app" / "note.py").read_text(encoding="utf-8") == "VALUE = 1\n"
    assert (tmp_path / "VERSION").read_text(encoding="utf-8") == "2.2.0"
    assert "data/diff_workbench.db" in result["skipped_files"]
    assert not (tmp_path / "reference").exists()
