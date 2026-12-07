"""Tests for ISO/GB/ASTM PDF & DOCX document parser (app/doc_parser.py)."""
from __future__ import annotations

from pathlib import Path
import docx
import pymupdf

from app.doc_parser import inspect_standard_document, parse_standard_document


def _create_sample_pdf(path: Path, pages_content: list[dict]) -> None:
    doc = pymupdf.open()
    for pinfo in pages_content:
        page = doc.new_page(width=595, height=842)  # A4
        if pinfo.get("header"):
            page.insert_text((50, 28), pinfo["header"], fontsize=9)  # inside top 8% (y < 67)
        if pinfo.get("footer"):
            page.insert_text((50, 815), pinfo["footer"], fontsize=9)  # inside bottom 8% (y > 774)
        y = 110
        for line in pinfo.get("lines", []):
            page.insert_text((50, y), line, fontsize=11)
            y += 20
    doc.save(str(path))
    doc.close()


def test_pdf_header_footer_crop_watermark_and_toc_skip(tmp_path: Path):
    pdf_path = tmp_path / "ISO_4210_2023.pdf"
    _create_sample_pdf(
        pdf_path,
        [
            {
                "header": "ISO 4210-4:2023(E)",
                "footer": "© ISO 2023 – All rights reserved  i",
                "lines": [
                    "Contents",
                    "Foreword ........................................ 2",
                    "1 Scope ......................................... 2",
                    "4.1 General requirements ........................ 2",
                    "4.2 Dry braking test ............................ 3",
                    "Annex A Test rig specification .................. 3",
                ],
            },
            {
                "header": "ISO 4210-4:2023(E)",
                "footer": "© ISO 2023 – All rights reserved  2",
                "lines": [
                    "Foreword",
                    "ISO is a worldwide federation of national standards bodies.",
                    "1 Scope",
                    "This document specifies braking test methods for bicycles.",
                    "4.1 General requirements",
                    "All fasteners shall remain secure after testing.",
                ],
            },
            {
                "header": "ISO 4210-4:2023(E)",
                "footer": "© ISO 2023 – All rights reserved  3",
                "lines": [
                    "4.2 Dry braking test",
                    "Apply 1200 N brake lever actuation limit.",
                    "Stopping distance shall not exceed 3.5 m.",
                    "Annex A (normative) Test rig specification",
                    "A.1 Calibration",
                    "Load cell accuracy shall be within 1%.",
                ],
            },
        ],
    )

    parsed = parse_standard_document(pdf_path, crop_header_footer=True, skip_toc=True)
    assert parsed["file_type"] == "pdf"
    assert parsed["page_count"] == 3
    assert parsed["is_scanned_suspect"] is False
    assert parsed["skipped_toc_pages"] == [1]

    by_id = {c["clause_id"]: c for c in parsed["clauses"]}
    for expected_id in ("Foreword", "1", "4.1", "4.2", "Annex A", "A.1"):
        assert expected_id in by_id, f"Missing clause {expected_id}, got {list(by_id.keys())}"

    # Verify header/footer noise did NOT leak into clause content
    all_content = "\n".join(c["content"] for c in parsed["clauses"])
    assert "ISO 4210-4:2023(E)" not in all_content
    assert "All rights reserved" not in all_content
    assert "1200 N" in by_id["4.2"]["content"]
    assert by_id["4.2"]["page_range"] == "P.3"


def test_pdf_scan_suspect_detection(tmp_path: Path):
    pdf_path = tmp_path / "scanned.pdf"
    _create_sample_pdf(
        pdf_path,
        [
            {"lines": ["1"]},
            {"lines": ["2"]},
            {"lines": [""]},
        ],
    )

    info = inspect_standard_document(pdf_path)
    assert info["is_scanned_suspect"] is True
    assert "扫描件" in info["scan_warning"]


def test_docx_inline_tables_stay_inside_owning_clause_and_chinese_gb_clauses(tmp_path: Path):
    doc = docx.Document()
    doc.add_paragraph("前言")
    doc.add_paragraph("本文件按照 GB/T 1.1—2020 的规定起草。")
    doc.add_paragraph("1 范围")
    doc.add_paragraph("本文件规定了自行车安全要求和试验方法。")
    doc.add_paragraph("4.2 静态载荷测试")
    doc.add_paragraph("施加下表规定的静态载荷：")

    tbl = doc.add_table(rows=2, cols=3)
    tbl.rows[0].cells[0].text = "测试部位"
    tbl.rows[0].cells[1].text = "载荷值"
    tbl.rows[0].cells[2].text = "保持时间"
    tbl.rows[1].cells[0].text = "车把"
    tbl.rows[1].cells[1].text = "1000 N"
    tbl.rows[1].cells[2].text = "60 s"

    doc.add_paragraph("4.3 疲劳测试")
    doc.add_paragraph("循环加载 50000 次后不得出现裂纹。")
    doc.add_paragraph("附录A（规范性） 试验夹具")
    doc.add_paragraph("夹具刚度应满足试验要求。")

    fp = tmp_path / "GB_3565_2022.docx"
    doc.save(str(fp))

    parsed = parse_standard_document(fp)
    assert parsed["file_type"] == "docx"
    assert parsed["is_scanned_suspect"] is False

    by_id = {c["clause_id"]: c for c in parsed["clauses"]}
    assert list(by_id.keys()) == ["前言", "1", "4.2", "4.3", "附录A"]
    assert by_id["4.2"]["level"] == 2
    assert by_id["附录A"]["level"] == 1
    # Table MUST live inside clause 4.2, NOT at the end under 附录A!
    assert "1000 N" in by_id["4.2"]["content"]
    assert "车把" in by_id["4.2"]["content"]
    assert "1000 N" not in by_id["附录A"]["content"]


def test_clause_chunker_guards_against_measurements_and_years(tmp_path: Path):
    doc = docx.Document()
    doc.add_paragraph("4.2 Handlebar Strength")
    doc.add_paragraph("1000 N force shall be applied vertically.")
    doc.add_paragraph("4.5 mm minimum wall thickness is required.")
    doc.add_paragraph("0.5 tolerance applies to all dimensions.")
    doc.add_paragraph("2026 edition supersedes prior requirements.")
    doc.add_paragraph("4.3 Brake Test")
    doc.add_paragraph("Dry and wet tests apply.")

    fp = tmp_path / "guards.docx"
    doc.save(str(fp))

    parsed = parse_standard_document(fp)
    ids = [c["clause_id"] for c in parsed["clauses"]]
    assert ids == ["4.2", "4.3"]
    assert "1000 N force" in parsed["clauses"][0]["content"]
    assert "4.5 mm minimum" in parsed["clauses"][0]["content"]
    assert "2026 edition" in parsed["clauses"][0]["content"]
