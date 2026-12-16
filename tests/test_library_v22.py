"""Library ingest, latest-version guard, FTS5 search, and PDF page rendering."""
from __future__ import annotations

from pathlib import Path

import pymupdf
from docx import Document
from fastapi.testclient import TestClient
from openpyxl import Workbook

import app.db as db_mod
import app.library_routes as routes
import app.library_service as lib
import app.main as main_mod
from app.db import init_db
from app.library_service import (
    ingest_file,
    retrieve_for_question,
    search_library,
    set_latest,
    update_document,
)


def _use_tmp_library(monkeypatch, tmp_path: Path) -> None:
    library = tmp_path / "library_files"
    library.mkdir()
    monkeypatch.setattr(db_mod, "DEFAULT_DB_PATH", tmp_path / "library.db")
    monkeypatch.setattr(db_mod, "LIBRARY_DIR", library)
    monkeypatch.setattr(lib, "LIBRARY_DIR", library)
    monkeypatch.setattr(routes, "LIBRARY_DIR", library)
    monkeypatch.setattr(main_mod, "UPLOADS_DIR", tmp_path / "uploads")
    init_db()


def _pdf(path: Path, pages: list[list[str]]) -> None:
    doc = pymupdf.open()
    for lines in pages:
        page = doc.new_page(width=595, height=842)
        y = 120
        for line in lines:
            page.insert_text((48, y), line, fontsize=12)
            y += 24
    doc.save(str(path))
    doc.close()


def test_ingest_pdf_docx_xlsx_and_reference_capture(tmp_path: Path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    pdf = tmp_path / "EN ISO 20957-1-2024.pdf"
    _pdf(pdf, [["5.7 Training equipment", "The load shall follow ISO 4210-6 and ISO 6742-2."]])
    docx_path = tmp_path / "GB 3565-2022.docx"
    document = Document()
    document.add_paragraph("4.2 静态载荷")
    document.add_paragraph("制动距离不得超过 5 m，并引用 ASTM F1234。")
    document.save(str(docx_path))
    xlsx = tmp_path / "Walmart_Protocol_V3.2.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Tests"
    sheet.append(["Test", "Requirement"])
    sheet.append(["Brake", "制动距离 5 m"])
    book.save(str(xlsx))

    pdf_doc = ingest_file(pdf)
    word_doc = ingest_file(docx_path)
    excel_doc = ingest_file(xlsx)
    assert pdf_doc["standard_code"] == "EN ISO 20957-1"
    assert pdf_doc["family_code"] == "EN ISO 20957"
    assert pdf_doc["version_year"] == 2024
    assert pdf_doc["is_latest"] is True
    assert pdf_doc["file_path"].endswith(pdf_doc["id"] + ".pdf")
    assert Path(pdf_doc["file_path"]).is_file()
    hits = search_library("20957-1 5.7", latest_only=True)
    assert hits and hits[0]["exact_clause"] is True
    assert "ISO 4210-6" in hits[0]["references"]
    assert "ISO 6742-2" in hits[0]["references"]
    chinese = search_library("制动距离", latest_only=True)
    assert chinese and chinese[0]["doc_id"] == word_doc["id"]
    assert word_doc["doc_type"] == "standard"
    assert excel_doc["doc_type"] == "protocol"
    assert excel_doc["version_label"] == "V3.2"
    assert search_library("制动距离", latest_only=False)


def test_latest_flag_auto_and_manual_override(tmp_path: Path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    old = tmp_path / "ISO 4210-2-2013.pdf"
    new = tmp_path / "ISO 4210-2-2024.pdf"
    _pdf(old, [["5.1 Scope", "Old brake rule."]])
    _pdf(new, [["5.1 Scope", "New brake rule."]])
    old_doc = ingest_file(old, overrides={"status": "obsolete"})
    new_doc = ingest_file(new)
    assert new_doc["is_latest"] is True
    assert search_library("brake", latest_only=True)[0]["doc_id"] == new_doc["id"]
    pinned = set_latest(old_doc["id"])
    assert pinned["is_latest"] is True
    assert search_library("brake", latest_only=True)[0]["doc_id"] == old_doc["id"]
    hidden = search_library("brake", latest_only=True)
    assert all(item["doc_id"] == old_doc["id"] for item in hidden)
    update_document(old_doc["id"], {"status": "obsolete"})
    again = search_library("brake", latest_only=True)
    assert again and again[0]["doc_id"] == new_doc["id"]


def test_cross_version_clause_recall_and_pdf_page(tmp_path: Path, monkeypatch):
    _use_tmp_library(monkeypatch, tmp_path)
    old = tmp_path / "ISO 4210-2-2015.pdf"
    new = tmp_path / "ISO 4210-2-2024.pdf"
    _pdf(old, [["5.7 Brake performance", "Stopping distance shall not exceed 5 m."]])
    _pdf(new, [["6.1 Brake performance", "Stopping distance shall not exceed 4 m."]])
    ingest_file(old)
    new_doc = ingest_file(new)
    bundle = retrieve_for_question("ISO 4210-2:2015 与 ISO 4210-2:2024 的 5.7 是否一样？")
    numbers = {hit["clause_no"] for hit in bundle["hits"]}
    assert "5.7" in numbers
    assert "6.1" in numbers
    assert bundle["latest_only"] is False

    client = TestClient(main_mod.app)
    rendered = client.get(f"/api/library/documents/{new_doc['id']}/pdf-page", params={"page": 1})
    assert rendered.status_code == 200
    assert rendered.headers["content-type"].startswith("image/jpeg")
    assert rendered.content[:2] == b"\xff\xd8"
