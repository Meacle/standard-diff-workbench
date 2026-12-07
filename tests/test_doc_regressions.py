"""Regression tests pinning every Critical & Important finding from Mode B Code Review."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
import docx
from openpyxl import load_workbook
import pymupdf

from app.doc_diff_engine import diff_clause_lists
from app.doc_parser import parse_standard_document
from app.excel_exporter import export_doc_diff_report_bytes


def test_pdf_table_numbers_and_engineering_units_are_not_deleted(tmp_path: Path):
    """Critical #1: Standalone numeric values & units (1000, 1200, -20, mm, cm, m, V, DC) must survive PDF parsing."""
    pdf_path = tmp_path / "table_vals.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    lines = [
        "4.2 Test Parameters",
        "Load Force",
        "1000",
        "1200",
        "-20",
        "50/60",
        "mm",
        "cm",
        "m",
        "V",
        "DC",
        "ID",
        "C",
    ]
    y = 120
    for ln in lines:
        page.insert_text((60, y), ln, fontsize=11)
        y += 22
    doc.save(str(pdf_path))
    doc.close()

    parsed = parse_standard_document(pdf_path, crop_header_footer=True, skip_toc=True)
    body = parsed["clauses"][0]["content"]
    for token in ("1000", "1200", "-20", "50/60", "mm", "cm", "m", "V", "DC", "ID", "C"):
        assert token in body.splitlines(), f"Token {token!r} was silently deleted from PDF body!"


def test_shared_generic_titles_and_empty_vs_nonempty_clauses_align_correctly():
    """Critical #2: Inserted clause with shared title ('Test procedure') must NOT block shift; empty vs non-empty must NOT fake-pair."""
    def _c(cid, title, content):
        return {"clause_id": cid, "norm_id": cid.lower(), "level": 2, "title": title, "content": content, "page_range": "P.1"}

    # Case A: Shared title "Test procedure" inserted at 4.3, pushing old 4.3 -> 4.4
    old_a = [
        _c("4.3", "Test procedure", "Subject handlebar stem to 50000 alternating load cycles at 250 N."),
    ]
    new_a = [
        _c("4.3", "Test procedure", "Immerse lithium battery pack in thermal chamber at 60 C for 6 hours."),
        _c("4.4", "Test procedure", "Subject handlebar stem to 50000 alternating load cycles at 250 N."),
    ]
    stats_a, items_a = diff_clause_lists(old_a, new_a)
    assert stats_a["renumbered"] == 1
    assert stats_a["added"] == 1
    by_pair_a = {(i["old_clause_id"], i["new_clause_id"]): i for i in items_a}
    assert by_pair_a[("4.3", "4.4")]["status"] == "renumbered"
    assert by_pair_a[(None, "4.3")]["status"] == "added"

    # Case B: Deleted empty parent heading "4.1 General" must NOT pair with added non-empty "6.1 General"
    old_b = [_c("4.1", "General", "")]
    new_b = [_c("6.1", "General", "All electrical enclosures shall meet IPX4 ingress protection.")]
    stats_b, _items_b = diff_clause_lists(old_b, new_b)
    assert stats_b["renumbered"] == 0
    assert stats_b["deleted"] == 1
    assert stats_b["added"] == 1


def test_astm_clauses_chinese_unit_guards_prose_annex_guard_and_docx_heading_styles(tmp_path: Path):
    """Important #1: Support ASTM trailing dot & Annex A1/X1, guard Chinese units/prose Annex, and Word Heading styles."""
    # Part A: ASTM + Chinese prose guards
    d1 = docx.Document()
    d1.add_paragraph("1. Scope")
    d1.add_paragraph("Covers consumer bicycles.")
    d1.add_paragraph("4.1. Requirements")
    d1.add_paragraph("4.5 毫米以上的倒角应平滑。")
    d1.add_paragraph("10 秒后检查样品外观有无裂纹。")
    d1.add_paragraph("Annex A specifies additional test fixtures for folding bikes.")
    d1.add_paragraph("附录 A 规定了折叠车额外夹具要求。")
    d1.add_paragraph("4.2 的要求不适用于童车。")
    d1.add_paragraph("Annex A1 Mandatory Calibration")
    d1.add_paragraph("A1.1 Load cell check")
    d1.add_paragraph("Verify accuracy within 1%.")
    d1.add_paragraph("Appendix X1 Rationale")
    d1.add_paragraph("Background notes.")
    fp1 = tmp_path / "astm_gb.docx"
    d1.save(str(fp1))

    p1 = parse_standard_document(fp1)
    ids1 = [c["clause_id"] for c in p1["clauses"]]
    assert ids1 == ["1", "4.1", "Annex A1", "A1.1", "Appendix X1"]
    body_41 = p1["clauses"][1]["content"]
    assert "4.5 毫米以上的倒角" in body_41
    assert "10 秒后检查样品外观" in body_41
    assert "Annex A specifies" in body_41
    assert "4.2 的要求不适用于童车" in body_41

    # Part B: Word Heading styles with unnumbered headings (simulating Word <w:numPr> auto-numbering)
    d2 = docx.Document()
    d2.add_heading("Scope", level=1)
    d2.add_paragraph("Applies to fitness equipment.")
    d2.add_heading("Static Load", level=2)
    d2.add_paragraph("Apply 1000 N vertically.")
    fp2 = tmp_path / "word_headings.docx"
    d2.save(str(fp2))

    p2 = parse_standard_document(fp2)
    assert len(p2["clauses"]) == 2
    assert p2["clauses"][0]["title"] == "Scope"
    assert p2["clauses"][1]["title"] == "Static Load"


def test_stable_clause_row_uid_survives_front_matter_insertion():
    """Important #4: row_uid must key on clause IDs so adding/removing preamble never shifts review UIDs."""
    def _c(cid, title, content):
        return {"clause_id": cid, "norm_id": cid.lower(), "level": 2, "title": title, "content": content, "page_range": "P.1"}

    _, items_no_preamble = diff_clause_lists(
        [_c("4.2", "Load", "1000 N")],
        [_c("4.2", "Load", "1200 N")],
    )
    _, items_with_preamble = diff_clause_lists(
        [_c("0", "Cover", "Old"), _c("4.2", "Load", "1000 N")],
        [_c("0", "Cover", "New"), _c("4.2", "Load", "1200 N")],
    )
    uid1 = [i for i in items_no_preamble if i["old_clause_id"] == "4.2"][0]["row_uid"]
    uid2 = [i for i in items_with_preamble if i["old_clause_id"] == "4.2"][0]["row_uid"]
    assert uid1 == uid2


def test_exporter_truncates_cells_exceeding_excel_32767_limit():
    """Important #5: Long clause text > 32,767 chars must be safely truncated so Excel opens without corruption."""
    huge_text = "A" * 40000
    comparison = {
        "id": "huge01",
        "mode": "doc",
        "created_at": "2026-12-06T02:15:00",
        "old_filename": "a.pdf",
        "new_filename": "b.pdf",
        "options": {},
        "summary": {"total": 1, "added": 1, "deleted": 0, "modified": 0, "renumbered": 0, "unchanged": 0},
        "result": {
            "clauses": [
                {
                    "row_uid": "c:|1",
                    "status": "added",
                    "old_clause_id": None,
                    "new_clause_id": "1",
                    "title": "Huge",
                    "old_content": "",
                    "new_content": huge_text,
                    "old_page": "—",
                    "new_page": "P.1",
                    "content_changed": True,
                }
            ]
        },
        "reviews": {},
    }
    xlsx_bytes, _ = export_doc_diff_report_bytes(comparison)
    wb = load_workbook(BytesIO(xlsx_bytes))
    try:
        ws = wb["标准换版差异确认表"]
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        val = ws.cell(2, headers.index("新版原文") + 1).value
        assert len(val) <= 32767
        assert "已截断" in val
    finally:
        wb.close()


def test_corrupt_docx_does_not_leak_windows_file_handle(tmp_path: Path):
    """Important #6: Parsing a corrupt .docx must close its file handle so the file can be deleted immediately on Windows."""
    bad_docx = tmp_path / "corrupt.docx"
    bad_docx.write_bytes(b"PK\x03\x04not-a-valid-docx-archive")
    try:
        parse_standard_document(bad_docx)
    except ValueError:
        pass
    # On Windows, an unclosed file handle inside python-docx throws PermissionError here
    bad_docx.unlink()
    assert not bad_docx.exists()
