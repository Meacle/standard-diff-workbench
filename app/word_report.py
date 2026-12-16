"""Word report for a standard-revision AI assessment."""
from __future__ import annotations

from datetime import datetime
import io
import re
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

LEVEL_LABEL = {
    "SUBSTANTIVE": "实质性技术变更",
    "MINOR": "一般性澄清/表述调整",
    "NOISE": "纯编辑性/无关噪声",
}
LEVEL_FILL = {
    "SUBSTANTIVE": "FADBD8",
    "MINOR": "FCF3CF",
}


def _safe_name(value: str, limit: int = 36) -> str:
    text = re.sub(r'[<>:"/\\|?*\r\n\t]+', "_", str(value or "未命名")).strip(" ._")
    return (text or "未命名")[:limit]


def build_word_filename(old_name: str, new_name: str, when: datetime | None = None) -> str:
    stamp = (when or datetime.now()).strftime("%Y%m%d")
    return f"标准换版AI解读报告_{_safe_name(old_name)}_vs_{_safe_name(new_name)}_{stamp}.docx"


def _set_cell_shading(cell, hex_color: str) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), hex_color)
    shading.set(qn("w:val"), "clear")
    tc_pr.append(shading)


def _set_run_font(run, size: int = 10, bold: bool = False) -> None:
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    run.font.color.rgb = RGBColor(0x1C, 0x28, 0x33)


def _add_text(paragraph, text: str, size: int = 10, bold: bool = False) -> None:
    run = paragraph.add_run(text or "—")
    _set_run_font(run, size=size, bold=bold)


def _heading(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(6)
    _add_text(paragraph, text, size=14, bold=True)


def _para(doc: Document, text: str) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(4)
    _add_text(paragraph, text or "—", size=10)


def _fill_header(cell, text: str) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    _add_text(paragraph, text, size=9, bold=True)
    _set_cell_shading(cell, "E8EEF4")


def _fill_cell(cell, text: str, fill: str | None = None) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    _add_text(paragraph, text or "—", size=9)
    if fill:
        _set_cell_shading(cell, fill)


def _iter_diff_rows(comparison: dict[str, Any]) -> list[dict[str, Any]]:
    result = comparison.get("result") or {}
    mode = comparison.get("mode") or result.get("mode") or "excel"
    rows: list[dict[str, Any]] = []
    if mode == "doc":
        for clause in result.get("clauses") or []:
            if clause.get("status") == "unchanged":
                continue
            rows.append(
                {
                    "row_uid": clause.get("row_uid") or "",
                    "old_ref": clause.get("old_clause_id") or "—",
                    "new_ref": clause.get("new_clause_id") or "—",
                    "title": clause.get("title") or "",
                    "old_text": clause.get("old_content") or "",
                    "new_text": clause.get("new_content") or "",
                    "pages": f"{clause.get('old_page') or '—'} → {clause.get('new_page') or '—'}",
                    "figure_alert": clause.get("figure_alert") or "",
                }
            )
        return rows
    for sheet in result.get("sheets") or []:
        label = sheet.get("label") or sheet.get("new_sheet") or sheet.get("old_sheet") or ""
        for row in sheet.get("rows") or []:
            if row.get("status") == "unchanged":
                continue
            old_cells = row.get("old_cells") or {}
            new_cells = row.get("new_cells") or {}
            cols = row.get("changed_columns") or list(dict.fromkeys([*old_cells.keys(), *new_cells.keys()]))
            old_text = "\n".join(f"{col}: {old_cells.get(col, '')}" for col in cols if str(old_cells.get(col, "")).strip())
            new_text = "\n".join(f"{col}: {new_cells.get(col, '')}" for col in cols if str(new_cells.get(col, "")).strip())
            rows.append(
                {
                    "row_uid": row.get("row_uid") or "",
                    "old_ref": f"{label} R{row.get('old_row') or '—'}",
                    "new_ref": f"{label} R{row.get('new_row') or '—'}",
                    "title": row.get("key_display") or row.get("category") or label,
                    "old_text": old_text,
                    "new_text": new_text,
                    "pages": "—",
                    "figure_alert": "",
                }
            )
    return rows


def _clip(text: str, limit: int = 700) -> str:
    value = str(text or "").strip()
    if len(value) <= limit:
        return value or "—"
    return value[:limit].rstrip() + "…"


def build_word_report_bytes(comparison: dict[str, Any]) -> tuple[bytes, str]:
    result = comparison.get("result") or {}
    assessment = result.get("ai_assessment") or {}
    overview = assessment.get("overview") or {}
    items = assessment.get("items") or {}
    reviews = comparison.get("reviews") or {}
    mode = "标准文档比对" if (comparison.get("mode") or result.get("mode")) == "doc" else "Excel Protocol 比对"
    rows = _iter_diff_rows(comparison)
    kept = []
    noise = 0
    substantive = 0
    minor = 0
    for row in rows:
        graded = items.get(row["row_uid"]) or {}
        level = str(graded.get("level") or "").upper()
        if level == "NOISE":
            noise += 1
            continue
        if level == "SUBSTANTIVE":
            substantive += 1
        elif level == "MINOR":
            minor += 1
        row = dict(row)
        row["level"] = level or "未分级"
        row["summary"] = graded.get("summary_cn") or (reviews.get(row["row_uid"]) or {}).get("ai_summary") or ""
        row["note"] = (reviews.get(row["row_uid"]) or {}).get("note") or ""
        kept.append(row)

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.6)
    section.bottom_margin = Cm(1.6)
    section.left_margin = Cm(1.6)
    section.right_margin = Cm(1.6)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_text(title, "标准换版 AI 深度解读与技术评估报告", size=16, bold=True)

    meta = doc.add_table(rows=6, cols=2)
    meta.style = "Table Grid"
    created = comparison.get("updated_at") or comparison.get("created_at") or datetime.now().isoformat(timespec="seconds")
    pairs = [
        ("对比对象", f"{comparison.get('old_filename') or '旧版'}  →  {comparison.get('new_filename') or '新版'}"),
        ("比对模式", mode),
        ("生成时间", str(created)),
        ("AI 模型", assessment.get("model") or "未记录"),
        ("变更统计", f"实质性 {substantive} · 一般调整 {minor} · 已过滤噪声 {noise}"),
        ("记录编号", comparison.get("id") or "—"),
    ]
    for index, (label, value) in enumerate(pairs):
        _fill_header(meta.rows[index].cells[0], label)
        _fill_cell(meta.rows[index].cells[1], value)

    _heading(doc, "一、换版总体结论与实验室四维影响评估")
    scale = overview.get("scale") or "—"
    direction = overview.get("direction") or ""
    _para(doc, f"总体结论（{scale}）：{overview.get('conclusion') or '尚未生成 AI 总览。请先运行批量语义分级。'}")
    if direction:
        _para(doc, f"核心变化方向：{direction}")
    impact = doc.add_table(rows=5, cols=2)
    impact.style = "Table Grid"
    _fill_header(impact.rows[0].cells[0], "评估维度")
    _fill_header(impact.rows[0].cells[1], "结论")
    for index, (label, key) in enumerate(
        (
            ("① 设备与工装夹具", "equipment"),
            ("② 测试方法与判定限值", "method"),
            ("③ Datasheet 与报告模板", "datasheet"),
            ("④ 说明书与标签", "labeling"),
        ),
        start=1,
    ):
        _fill_header(impact.rows[index].cells[0], label)
        _fill_cell(impact.rows[index].cells[1], overview.get(key) or "—")

    if (comparison.get("mode") or result.get("mode")) == "doc":
        _heading(doc, "二、官方前言（Foreword）变更声明对照")
        new_foreword = result.get("new_foreword") or {}
        old_foreword = result.get("old_foreword") or {}
        _para(doc, "新版前言：")
        _para(doc, _clip(new_foreword.get("text") or new_foreword.get("main_changes") or "未提取到前言。", 1600))
        if old_foreword.get("main_changes"):
            _para(doc, "旧版前言中的主要变化声明：")
            _para(doc, _clip(old_foreword.get("main_changes"), 800))
        _para(doc, "AI 交叉核对：" + (overview.get("foreword_crosscheck") or "尚未生成交叉核对。"))

    _heading(doc, "三、实质性技术变更与一般性调整明细")
    _para(doc, "下表默认不收录纯编辑性噪声。浅红为实质性技术变更，浅黄为一般性调整。")
    if not kept:
        _para(doc, "没有需要列入报告的实质变更或一般调整。")
    else:
        table = doc.add_table(rows=1, cols=8)
        table.style = "Table Grid"
        headers = ("旧版定位", "新版定位", "标题", "级别", "AI 中文解读", "旧版原文", "新版原文", "页码 / 备注")
        for cell, header in zip(table.rows[0].cells, headers):
            _fill_header(cell, header)
        for row in kept:
            cells = table.add_row().cells
            fill = LEVEL_FILL.get(row["level"])
            values = (
                row["old_ref"],
                row["new_ref"],
                row["title"],
                LEVEL_LABEL.get(row["level"], row["level"]),
                row["summary"] or "—",
                _clip(row["old_text"]),
                _clip(row["new_text"]),
                " ".join(part for part in (row["pages"], row["figure_alert"], row["note"]) if part).strip() or "—",
            )
            for cell, value in zip(cells, values):
                _fill_cell(cell, value, fill if cell is cells[3] else None)

    _heading(doc, "四、实验室技术确认签字栏")
    sign = doc.add_table(rows=2, cols=3)
    sign.style = "Table Grid"
    labels = ("评估工程师 / 日期", "技术负责人审核 / 日期", "结论")
    for cell, label in zip(sign.rows[0].cells, labels):
        _fill_header(cell, label)
    _fill_cell(sign.rows[1].cells[0], "\n\n签名：____________    日期：____________")
    _fill_cell(sign.rows[1].cells[1], "\n\n签名：____________    日期：____________")
    _fill_cell(
        sign.rows[1].cells[2],
        "□ 现有设备方法满足要求\n□ 需补充方法验证/购置夹具",
    )

    buffer = io.BytesIO()
    doc.save(buffer)
    filename = build_word_filename(comparison.get("old_filename") or "旧版", comparison.get("new_filename") or "新版")
    return buffer.getvalue(), filename
