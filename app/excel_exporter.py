"""Highlighted Excel (.xlsx) Diff Report Exporter using openpyxl."""
from __future__ import annotations

from datetime import datetime
from io import BytesIO
import math
import re
from typing import Any

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Mandatory highlight colors from specification
FILL_ADDED = PatternFill(fill_type="solid", fgColor="D5F5E3")
FILL_DELETED = PatternFill(fill_type="solid", fgColor="FADBD8")
FILL_MODIFIED = PatternFill(fill_type="solid", fgColor="FCF3CF")
FILL_RENUMBERED = PatternFill(fill_type="solid", fgColor="E0F2FE")

# Supporting neutral workbook styles
FILL_HEADER = PatternFill(fill_type="solid", fgColor="1E293B")
FILL_TITLE = PatternFill(fill_type="solid", fgColor="0F172A")
FILL_META_KEY = PatternFill(fill_type="solid", fgColor="F1F5F9")
FILL_TOTAL = PatternFill(fill_type="solid", fgColor="E2E8F0")

FONT_TITLE = Font(name="Microsoft YaHei UI", size=13, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="Microsoft YaHei UI", size=10, bold=True, color="FFFFFF")
FONT_META_KEY = Font(name="Microsoft YaHei UI", size=10, bold=True, color="334155")
FONT_BODY = Font(name="Microsoft YaHei UI", size=10, bold=False, color="1E293B")
FONT_BOLD = Font(name="Microsoft YaHei UI", size=10, bold=True, color="0F172A")
FONT_ADDED = Font(name="Microsoft YaHei UI", size=10, bold=True, color="14532D")
FONT_DELETED = Font(name="Microsoft YaHei UI", size=10, bold=True, color="7F1D1D")
FONT_MODIFIED = Font(name="Microsoft YaHei UI", size=10, bold=True, color="78350F")
FONT_RENUMBERED = Font(name="Microsoft YaHei UI", size=10, bold=True, color="075985")

THIN_SIDE = Side(style="thin", color="CBD5E1")
BORDER_GRID = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

ALIGN_TOP_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_CENTER_TOP = Alignment(horizontal="center", vertical="top", wrap_text=True)

STATUS_LABELS = {
    "added": ("新增", FILL_ADDED, FONT_ADDED),
    "deleted": ("删除", FILL_DELETED, FONT_DELETED),
    "modified": ("修改", FILL_MODIFIED, FONT_MODIFIED),
}

TAG_LABELS = {
    "starred": "⭐ 需关注",
    "reviewed": "✅ 已阅",
    "": "",
}


def _sanitize_name_part(filename: str, max_len: int = 42) -> str:
    stem = re.sub(r"\.(xlsx|xlsm|xls|pdf|docx|doc)$", "", str(filename or "").strip(), flags=re.IGNORECASE)
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", stem)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" ._")
    if not cleaned:
        cleaned = "Protocol"
    return cleaned[:max_len].rstrip(" ._")


def build_export_filename(
    old_filename: str,
    new_filename: str,
    date_str: str | None = None,
    prefix: str = "Protocol差异对比",
) -> str:
    old_part = _sanitize_name_part(old_filename)
    new_part = _sanitize_name_part(new_filename)
    day = date_str or datetime.now().strftime("%Y%m%d")
    return f"{prefix}_{old_part}_vs_{new_part}_{day}.xlsx"


def _visual_width(text: str) -> int:
    """Estimate Excel character width counting CJK wide glyphs as 2 units."""
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 127 else 1
    return width


def _format_full_row_summary(cells: dict[str, str], ordered_cols: list[str]) -> str:
    lines: list[str] = []
    seen: set[str] = set()
    for col in ordered_cols:
        val = str(cells.get(col, "") or "").strip()
        if val:
            lines.append(f"【{col}】{val}")
            seen.add(col)
    for col, val in cells.items():
        if col not in seen and str(val or "").strip():
            lines.append(f"【{col}】{str(val).strip()}")
    return "\n".join(lines)


EXCEL_MAX_CELL_CHARS = 32767
TRUNCATION_SUFFIX = "\n…[内容超长已截断]"


def _sanitize_excel_value(val: Any) -> Any:
    """Strip XML-illegal control characters and enforce Excel's 32,767-char cell limit."""
    if isinstance(val, str):
        cleaned = ILLEGAL_CHARACTERS_RE.sub("", val)
        if len(cleaned) > EXCEL_MAX_CELL_CHARS:
            keep = EXCEL_MAX_CELL_CHARS - len(TRUNCATION_SUFFIX)
            cleaned = cleaned[:keep] + TRUNCATION_SUFFIX
        return cleaned
    return val


def _write_safe_cell(ws, row_idx: int, col_idx: int, val: Any):
    """Write cell value safely, forcing string literal storage so '=...' text is never evaluated as a formula."""
    cleaned = _sanitize_excel_value(val)
    cell = ws.cell(row_idx, col_idx)
    if isinstance(cleaned, str):
        cell.value = cleaned
        cell.data_type = "s"
    else:
        cell.value = cleaned
    return cell


def _auto_size_columns_and_rows(ws, start_row: int, min_w: int = 12, max_w: int = 54) -> None:
    col_widths: dict[int, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        best = min_w
        for row_idx in range(start_row, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            for line in str(val).splitlines() or [""]:
                best = max(best, min(max_w, _visual_width(line) + 3))
        col_widths[col_idx] = best
        ws.column_dimensions[get_column_letter(col_idx)].width = best

    # Estimate wrapped row height for data rows
    for row_idx in range(start_row + 1, ws.max_row + 1):
        max_lines = 1
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if not val:
                continue
            col_w = max(10, col_widths.get(col_idx, 20) - 2)
            lines_needed = 0
            for raw_line in str(val).splitlines() or [""]:
                vw = _visual_width(raw_line)
                lines_needed += max(1, math.ceil(vw / col_w))
            max_lines = max(max_lines, lines_needed)
        ws.row_dimensions[row_idx].height = min(320, max(22, max_lines * 16 + 8))


def export_diff_report_bytes(comparison: dict[str, Any]) -> tuple[bytes, str]:
    """Generate highlighted 2-sheet Excel diff report bytes and Windows-safe filename."""
    wb = Workbook()
    reviews: dict[str, dict[str, Any]] = comparison.get("reviews") or {}
    result: dict[str, Any] = comparison.get("result") or {}
    sheets: list[dict[str, Any]] = result.get("sheets") or []
    options: dict[str, Any] = comparison.get("options") or {}

    # ===================== Sheet 1: 变更汇总 =====================
    ws_sum = wb.active
    ws_sum.title = "变更汇总"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum.merge_cells("A1:I1")
    ws_sum["A1"] = "沃尔玛 Protocol 标准换版差异对比汇总报告"
    ws_sum["A1"].font = FONT_TITLE
    ws_sum["A1"].fill = FILL_TITLE
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    noise_desc = []
    if options.get("ignore_whitespace", True):
        noise_desc.append("忽略首尾空格")
    if options.get("ignore_newlines", True):
        noise_desc.append("忽略纯换行差异")
    if options.get("ignore_hidden", True):
        noise_desc.append("忽略隐藏行列")

    meta_rows = [
        ("旧版本文件（Baseline）", comparison.get("old_filename", "")),
        ("新版本文件（Target）", comparison.get("new_filename", "")),
        ("对比时间", str(comparison.get("created_at", "")).replace("T", " ")[:19]),
        ("噪声过滤规则", " / ".join(noise_desc) if noise_desc else "严格逐字符比对"),
    ]
    for r_i, (k, v) in enumerate(meta_rows, start=2):
        ws_sum.cell(r_i, 1, k).font = FONT_META_KEY
        ws_sum.cell(r_i, 1).fill = FILL_META_KEY
        ws_sum.cell(r_i, 1).border = BORDER_GRID
        ws_sum.cell(r_i, 1).alignment = Alignment(horizontal="left", vertical="center")
        ws_sum.merge_cells(start_row=r_i, start_column=2, end_row=r_i, end_column=9)
        _write_safe_cell(ws_sum, r_i, 2, v).font = FONT_BODY
        ws_sum.cell(r_i, 2).alignment = Alignment(horizontal="left", vertical="center")
        for c_i in range(2, 10):
            ws_sum.cell(r_i, c_i).border = BORDER_GRID
        ws_sum.row_dimensions[r_i].height = 22

    sum_header_row = 7
    sum_headers = [
        "工作表（旧 → 新）",
        "对齐主键",
        "总对比行数",
        "新增",
        "删除",
        "修改",
        "无变化",
        "变更合计",
        "变更占比",
    ]
    for c_idx, title in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(sum_header_row, c_idx, title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID
    ws_sum.row_dimensions[sum_header_row].height = 26

    tot_all = tot_add = tot_del = tot_mod = tot_unch = 0
    curr_r = sum_header_row + 1
    for sh in sheets:
        st = sh.get("stats") or {}
        s_total = int(st.get("total", 0))
        s_add = int(st.get("added", 0))
        s_del = int(st.get("deleted", 0))
        s_mod = int(st.get("modified", 0))
        s_unch = int(st.get("unchanged", 0))
        s_changed = s_add + s_del + s_mod
        ratio_str = f"{(s_changed / s_total * 100):.1f}%" if s_total > 0 else "0.0%"

        tot_all += s_total
        tot_add += s_add
        tot_del += s_del
        tot_mod += s_mod
        tot_unch += s_unch

        row_vals = [
            sh.get("label") or sh.get("new_sheet") or sh.get("old_sheet") or "",
            " + ".join(sh.get("key_columns") or []),
            s_total,
            s_add,
            s_del,
            s_mod,
            s_unch,
            s_changed,
            ratio_str,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = _write_safe_cell(ws_sum, curr_r, c_idx, val)
            cell.font = FONT_BODY
            cell.border = BORDER_GRID
            cell.alignment = ALIGN_CENTER if c_idx >= 3 else ALIGN_TOP_WRAP
            if c_idx == 4 and s_add > 0:
                cell.fill = FILL_ADDED
                cell.font = FONT_ADDED
            elif c_idx == 5 and s_del > 0:
                cell.fill = FILL_DELETED
                cell.font = FONT_DELETED
            elif c_idx == 6 and s_mod > 0:
                cell.fill = FILL_MODIFIED
                cell.font = FONT_MODIFIED
        ws_sum.row_dimensions[curr_r].height = 24
        curr_r += 1

    # Totals row
    tot_changed = tot_add + tot_del + tot_mod
    tot_ratio = f"{(tot_changed / tot_all * 100):.1f}%" if tot_all > 0 else "0.0%"
    total_vals = ["合计", "", tot_all, tot_add, tot_del, tot_mod, tot_unch, tot_changed, tot_ratio]
    for c_idx, val in enumerate(total_vals, start=1):
        cell = ws_sum.cell(curr_r, c_idx, val)
        cell.font = FONT_BOLD
        cell.fill = FILL_TOTAL
        cell.border = BORDER_GRID
        cell.alignment = ALIGN_CENTER if c_idx >= 3 else ALIGN_TOP_WRAP
    ws_sum.row_dimensions[curr_r].height = 26
    ws_sum.freeze_panes = f"A{sum_header_row + 1}"
    _auto_size_columns_and_rows(ws_sum, start_row=sum_header_row, min_w=13, max_w=40)

    # ===================== Sheet 2: 全量差异明细表 =====================
    ws_det = wb.create_sheet(title="全量差异明细表")
    ws_det.views.sheetView[0].showGridLines = True

    det_headers = [
        "Sheet名",
        "所属大类",
        "变更类型",
        "行号定位",
        "对齐主键",
        "变更列名",
        "旧版内容",
        "新版内容",
        "标记状态",
        "工程师备注",
        "AI 解读",
    ]
    for c_idx, title in enumerate(det_headers, start=1):
        cell = ws_det.cell(1, c_idx, title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID
    ws_det.row_dimensions[1].height = 28

    det_row_idx = 2
    for sh in sheets:
        sheet_label = sh.get("label") or sh.get("new_sheet") or sh.get("old_sheet") or ""
        all_cols = sh.get("all_columns") or []
        for row in sh.get("rows") or []:
            status = row.get("status", "unchanged")
            if status not in STATUS_LABELS:
                continue

            status_cn, row_fill, status_font = STATUS_LABELS[status]
            row_uid = row.get("row_uid", "")
            rev = reviews.get(row_uid) or {}
            tag_cn = TAG_LABELS.get(rev.get("tag", ""), rev.get("tag", ""))
            note_text = rev.get("note", "")
            ai_text = rev.get("ai_summary", "")

            old_r = row.get("old_row")
            new_r = row.get("new_row")
            loc_str = f"R{old_r or '-'} → R{new_r or '-'}"
            category = row.get("category", "")
            key_display = row.get("key_display", "")

            if status == "modified":
                changed_cols = row.get("changed_columns") or []
                cell_diffs = row.get("cell_diffs") or {}
                for col_name in changed_cols:
                    cd = cell_diffs.get(col_name) or {}
                    vals = [
                        sheet_label,
                        category,
                        status_cn,
                        loc_str,
                        key_display,
                        col_name,
                        cd.get("old", ""),
                        cd.get("new", ""),
                        tag_cn,
                        note_text,
                        ai_text,
                    ]
                    for c_idx, val in enumerate(vals, start=1):
                        cell = _write_safe_cell(ws_det, det_row_idx, c_idx, val)
                        cell.fill = row_fill
                        cell.border = BORDER_GRID
                        cell.font = status_font if c_idx == 3 else FONT_BODY
                        cell.alignment = ALIGN_CENTER_TOP if c_idx in (3, 4, 9) else ALIGN_TOP_WRAP
                    det_row_idx += 1
            elif status == "added":
                new_summary = _format_full_row_summary(row.get("new_cells") or {}, all_cols)
                vals = [
                    sheet_label,
                    category,
                    status_cn,
                    loc_str,
                    key_display,
                    "整行新增",
                    "",
                    new_summary,
                    tag_cn,
                    note_text,
                    ai_text,
                ]
                for c_idx, val in enumerate(vals, start=1):
                    cell = _write_safe_cell(ws_det, det_row_idx, c_idx, val)
                    cell.fill = row_fill
                    cell.border = BORDER_GRID
                    cell.font = status_font if c_idx == 3 else FONT_BODY
                    cell.alignment = ALIGN_CENTER_TOP if c_idx in (3, 4, 9) else ALIGN_TOP_WRAP
                det_row_idx += 1
            elif status == "deleted":
                old_summary = _format_full_row_summary(row.get("old_cells") or {}, all_cols)
                vals = [
                    sheet_label,
                    category,
                    status_cn,
                    loc_str,
                    key_display,
                    "整行删除",
                    old_summary,
                    "",
                    tag_cn,
                    note_text,
                    ai_text,
                ]
                for c_idx, val in enumerate(vals, start=1):
                    cell = _write_safe_cell(ws_det, det_row_idx, c_idx, val)
                    cell.fill = row_fill
                    cell.border = BORDER_GRID
                    cell.font = status_font if c_idx == 3 else FONT_BODY
                    cell.alignment = ALIGN_CENTER_TOP if c_idx in (3, 4, 9) else ALIGN_TOP_WRAP
                det_row_idx += 1

    ws_det.freeze_panes = "A2"
    last_det_row = max(1, det_row_idx - 1)
    ws_det.auto_filter.ref = f"A1:{get_column_letter(len(det_headers))}{last_det_row}"
    _auto_size_columns_and_rows(ws_det, start_row=1, min_w=12, max_w=54)

    buf = BytesIO()
    wb.save(buf)
    wb.close()
    filename = build_export_filename(
        comparison.get("old_filename", "Old"),
        comparison.get("new_filename", "New"),
    )
    return buf.getvalue(), filename


def export_doc_diff_report_bytes(comparison: dict[str, Any]) -> tuple[bytes, str]:
    """Generate highlighted 《标准换版差异确认表》 (.xlsx) for ISO / GB / ASTM document comparisons."""
    wb = Workbook()
    reviews: dict[str, dict[str, Any]] = comparison.get("reviews") or {}
    result: dict[str, Any] = comparison.get("result") or {}
    clauses: list[dict[str, Any]] = result.get("clauses") or []
    summary: dict[str, Any] = comparison.get("summary") or {}
    options: dict[str, Any] = comparison.get("options") or {}

    # ===================== Sheet 1: 变更汇总 =====================
    ws_sum = wb.active
    ws_sum.title = "变更汇总"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum.merge_cells("A1:G1")
    ws_sum["A1"] = "标准换版差异确认汇总报告（ISO / GB / ASTM）"
    ws_sum["A1"].font = FONT_TITLE
    ws_sum["A1"].fill = FILL_TITLE
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    filter_tags = []
    if options.get("crop_header_footer", True):
        filter_tags.append("裁剪页眉页脚")
    if options.get("skip_toc", True):
        filter_tags.append("跳过目录页")
    if options.get("ignore_whitespace", True):
        filter_tags.append("忽略首尾空格/纯换行")

    old_meta = result.get("old_meta") or {}
    new_meta = result.get("new_meta") or {}
    toc_info = f"旧版跳过目录页: {old_meta.get('skipped_toc_pages') or '无'} | 新版跳过目录页: {new_meta.get('skipped_toc_pages') or '无'}"

    meta_rows = [
        ("旧版标准（Baseline）", comparison.get("old_filename", "")),
        ("新版标准（Target）", comparison.get("new_filename", "")),
        ("对比时间", str(comparison.get("created_at", "")).replace("T", " ")[:19]),
        ("清洗与比对规则", " / ".join(filter_tags) if filter_tags else "全文逐字比对"),
        ("目录与页数统计", f"旧版 {old_meta.get('page_count', '-')} 页 / 新版 {new_meta.get('page_count', '-')} 页（{toc_info}）"),
    ]
    for r_i, (k, v) in enumerate(meta_rows, start=2):
        _write_safe_cell(ws_sum, r_i, 1, k).font = FONT_META_KEY
        ws_sum.cell(r_i, 1).fill = FILL_META_KEY
        ws_sum.cell(r_i, 1).border = BORDER_GRID
        ws_sum.cell(r_i, 1).alignment = Alignment(horizontal="left", vertical="center")
        ws_sum.merge_cells(start_row=r_i, start_column=2, end_row=r_i, end_column=7)
        _write_safe_cell(ws_sum, r_i, 2, v).font = FONT_BODY
        ws_sum.cell(r_i, 2).alignment = Alignment(horizontal="left", vertical="center")
        for c_i in range(2, 8):
            ws_sum.cell(r_i, c_i).border = BORDER_GRID
        ws_sum.row_dimensions[r_i].height = 22

    hdr_row = 8
    sum_headers = ["总条款数", "新增条款", "删除条款", "修改条款", "改号/顺延条款", "无变化条款", "变更占比"]
    for c_idx, title in enumerate(sum_headers, start=1):
        cell = _write_safe_cell(ws_sum, hdr_row, c_idx, title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID
    ws_sum.row_dimensions[hdr_row].height = 26

    s_total = int(summary.get("total", len(clauses)))
    s_add = int(summary.get("added", 0))
    s_del = int(summary.get("deleted", 0))
    s_mod = int(summary.get("modified", 0))
    s_ren = int(summary.get("renumbered", 0))
    s_unch = int(summary.get("unchanged", 0))
    s_chg = s_add + s_del + s_mod + s_ren
    ratio_str = f"{(s_chg / s_total * 100):.1f}%" if s_total > 0 else "0.0%"

    stat_vals = [s_total, s_add, s_del, s_mod, s_ren, s_unch, ratio_str]
    for c_idx, val in enumerate(stat_vals, start=1):
        cell = _write_safe_cell(ws_sum, hdr_row + 1, c_idx, val)
        cell.font = FONT_BOLD
        cell.border = BORDER_GRID
        cell.alignment = ALIGN_CENTER
        if c_idx == 2 and s_add > 0:
            cell.fill = FILL_ADDED
            cell.font = FONT_ADDED
        elif c_idx == 3 and s_del > 0:
            cell.fill = FILL_DELETED
            cell.font = FONT_DELETED
        elif c_idx == 4 and s_mod > 0:
            cell.fill = FILL_MODIFIED
            cell.font = FONT_MODIFIED
        elif c_idx == 5 and s_ren > 0:
            cell.fill = FILL_RENUMBERED
            cell.font = FONT_RENUMBERED
    ws_sum.row_dimensions[hdr_row + 1].height = 28
    ws_sum.freeze_panes = f"A{hdr_row + 1}"
    _auto_size_columns_and_rows(ws_sum, start_row=2, min_w=14, max_w=42)

    # ===================== Sheet 2: 标准换版差异确认表 =====================
    ws_det = wb.create_sheet(title="标准换版差异确认表")
    ws_det.views.sheetView[0].showGridLines = True

    det_headers = [
        "旧版条款号",
        "新版条款号",
        "条款标题",
        "变更类型",
        "旧版原文",
        "新版原文",
        "页码定位",
        "标记状态",
        "工程师备注",
        "AI 技术研判",
    ]
    for c_idx, title in enumerate(det_headers, start=1):
        cell = _write_safe_cell(ws_det, 1, c_idx, title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_GRID
    ws_det.row_dimensions[1].height = 28

    det_row_idx = 2
    for cl in clauses:
        st = cl.get("status", "unchanged")
        if st == "unchanged":
            continue

        if st == "added":
            st_cn, r_fill, st_font = "新增", FILL_ADDED, FONT_ADDED
        elif st == "deleted":
            st_cn, r_fill, st_font = "删除", FILL_DELETED, FONT_DELETED
        elif st == "modified":
            st_cn, r_fill, st_font = "修改", FILL_MODIFIED, FONT_MODIFIED
        elif st == "renumbered":
            if cl.get("content_changed"):
                st_cn, r_fill, st_font = "改号并微调", FILL_MODIFIED, FONT_MODIFIED
            else:
                st_cn, r_fill, st_font = "改号（正文无变化）", FILL_RENUMBERED, FONT_RENUMBERED
        else:
            continue

        uid = cl.get("row_uid", "")
        rev = reviews.get(uid) or {}
        tag_cn = TAG_LABELS.get(rev.get("tag", ""), rev.get("tag", ""))
        page_loc = f"{cl.get('old_page') or '—'} → {cl.get('new_page') or '—'}"

        old_t = cl.get("old_title") or ""
        new_t = cl.get("new_title") or ""
        title_cell = f"{old_t} → {new_t}" if (cl.get("title_changed") and old_t and new_t and old_t != new_t) else (cl.get("title") or "")

        vals = [
            cl.get("old_clause_id") or "—",
            cl.get("new_clause_id") or "—",
            title_cell,
            st_cn,
            cl.get("old_content") or "",
            cl.get("new_content") or "",
            page_loc,
            tag_cn,
            rev.get("note", ""),
            rev.get("ai_summary", ""),
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = _write_safe_cell(ws_det, det_row_idx, c_idx, val)
            cell.fill = r_fill
            cell.border = BORDER_GRID
            cell.font = st_font if c_idx == 4 else FONT_BODY
            cell.alignment = ALIGN_CENTER_TOP if c_idx in (1, 2, 4, 7, 8) else ALIGN_TOP_WRAP
        det_row_idx += 1

    ws_det.freeze_panes = "A2"
    last_row = max(1, det_row_idx - 1)
    ws_det.auto_filter.ref = f"A1:{get_column_letter(len(det_headers))}{last_row}"
    _auto_size_columns_and_rows(ws_det, start_row=1, min_w=12, max_w=54)

    buf = BytesIO()
    wb.save(buf)
    wb.close()
    filename = build_export_filename(
        comparison.get("old_filename", "Old"),
        comparison.get("new_filename", "New"),
        prefix="标准换版差异确认表",
    )
    return buf.getvalue(), filename
