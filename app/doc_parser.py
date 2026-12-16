"""Standard document parser (ISO / GB / ASTM) supporting PDF (PyMuPDF) and DOCX (python-docx)."""
from __future__ import annotations

from collections import Counter
import math
from pathlib import Path
import re
from typing import Any

import docx
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
import pymupdf

SCAN_AVG_CHARS_THRESHOLD = 30.0

# Named standard front/back sections
NAMED_SECTIONS = {
    "foreword": ("Foreword", 1),
    "introduction": ("Introduction", 1),
    "scope": ("Scope", 1),
    "normative references": ("Normative references", 1),
    "terms and definitions": ("Terms and definitions", 1),
    "bibliography": ("Bibliography", 1),
    "前言": ("前言", 1),
    "引言": ("引言", 1),
    "范围": ("范围", 1),
    "规范性引用文件": ("规范性引用文件", 1),
    "术语和定义": ("术语和定义", 1),
    "参考文献": ("参考文献", 1),
}

TOC_HEADER_RE = re.compile(r"^(?:table\s+of\s+contents|contents|目\s*次|目\s*录)$", re.IGNORECASE)
DOT_LEADER_RE = re.compile(r"(?:\.{3,}|…{2,}|·{3,})\s*[ivxlcdm\d]+\s*$", re.IGNORECASE)
PAGE_NUM_ONLY_RE = re.compile(
    r"^\s*[-–—]?\s*(?:page\s*)?\d+(?:\s*(?:of|/)\s*\d+)?\s*[-–—]?\s*$",
    re.IGNORECASE,
)
# Strict front-matter Roman page numbers (i..xx) — never matches engineering units like mm, cm, m, V, DC, ID, C
ROMAN_PAGE_RE = re.compile(
    r"^\s*(?:x{0,2}(?:ix|iv|v?i{0,3}))\s*$",
    re.IGNORECASE,
)
BOILERPLATE_RE = re.compile(
    r"(?:©\s*ISO|all\s+rights\s+reserved|copyright\s+(?:by\s+)?astm|licensed\s+to|downloaded/printed\s+by|版权所有)",
    re.IGNORECASE,
)

ANNEX_EN_RE = re.compile(
    r"^(Annex|Appendix)\s+([A-Z]\d*)(?:\s*[\(（][^\)）]{1,40}[\)）])?(?:[\s:：\-—]+(.*))?$",
    re.IGNORECASE,
)
ANNEX_ZH_RE = re.compile(
    r"^附录\s*([A-Z]\d*)(?:\s*[\(（][^\)）]{1,40}[\)）])?(?:[\s:：\-—]+(.*))?$"
)
NUMERIC_CLAUSE_RE = re.compile(r"^((?:[A-Z]\d*\.)?\d+(?:\.\d+){0,4})\.?(?:\s+(.*))?$")

ANNEX_PROSE_START_RE = re.compile(
    r"^(?:specifies|describes|gives|contains|provides|defines|lists|shows|explains|covers|is|are|was|were|shall|should|may|can|has|have|will|"
    r"规定|描述|说明|给出|包含|列出|定义|适用于|中|的|为|应|可|详见)",
    re.IGNORECASE,
)

DOTTED_PROSE_START_RE = re.compile(
    r"^(?:is|are|was|were|shall|should|does|do|did|has|have|may|can|will|must|of|to|in|for|and|or|with|from|by|at|not)\b",
)

# Latin physical units/measurement keywords (word-bounded) + CJK units/particles (unbounded, works with adjacent CJK)
UNIT_START_EN_RE = re.compile(
    r"^(?:"
    r"N|kN|MN|mN|mm|cm|m|km|μm|um|nm|in|ft|yd|kg|g|mg|lb|lbs|oz|"
    r"s|ms|min|h|hr|hrs|Hz|kHz|MHz|V|mV|kV|A|mA|W|kW|Ω|ohm|Pa|kPa|MPa|GPa|bar|psi|"
    r"J|kJ|Nm|N·m|N-m|°C|℃|°F|K|deg|°|%|ppm|ppb|rpm|km/h|m/s|"
    r"cycles?|times?|samples?|specimens?|pieces?|pcs|units?|edition|rev|days?|weeks?|months?|years?|"
    r"to|or|and|through|thru|per|of|for|at|by|from|with|without|shall|should|must|may"
    r")(?:\b|[\s,.;:/\)）]|$)",
    re.IGNORECASE,
)
UNIT_START_ZH_SYM_RE = re.compile(
    r"^(?:千牛|牛|毫米|厘米|微米|纳米|米|千克|公斤|毫克|克|毫秒|秒|分钟|小时|次|个|台|件|套|年|月|日|版|的|中|不|应|±|≤|≥|<|>|=|×|÷|/|\+|-)"
)


FIGURE_TITLE_RE = re.compile(
    r"(?i)(?:\bfigure\s+[A-Z]?\d+(?:\.\d+)*\b|图\s*[A-Z]?\d+(?:\.\d+)*)"
)
MAIN_CHANGES_RE = re.compile(
    r"(main\s+changes[\s\S]{0,80}?previous\s+edition|与前一?版相比的主要[\s\S]{0,40}|主要技术变化|主要变化如下)",
    re.IGNORECASE,
)
STD_YEAR_RE = re.compile(
    r"((?:ISO|IEC|EN|ASTM|GB/?T|GB|BS|DIN|ANSI|JIS|AS/NZS|UL|CFR)\s*[A-Z0-9][\w./\-]*?)"
    r"\s*[:：—–\-]\s*((?:19|20)\d{2})\b",
    re.IGNORECASE,
)


def generalize_margin_line(text: str) -> str:
    """Collapse whitespace and replace every digit with # so page numbers and years match."""
    s = re.sub(r"\s+", " ", str(text or "")).strip()
    if not s or len(s) > 160:
        return ""
    return re.sub(r"\d", "#", s)


def _is_frequency_candidate(generalized: str, original: str) -> bool:
    """Running headers need some letters. Lone '#' or '1200 N' must not qualify."""
    if not generalized or len(generalized) > 160:
        return False
    letters = re.findall(r"[A-Za-z\u4e00-\u9fff]", generalized)
    if len(letters) < 4:
        return False
    if _match_clause_heading(re.sub(r"\s+", " ", original).strip()) is not None:
        return False
    return True


def frequency_noise_keys(per_page_keys: list[set[str]], page_count: int) -> set[str]:
    """Keys seen on at least 30% of pages, and on at least two pages."""
    if page_count <= 0:
        return set()
    freq: Counter[str] = Counter()
    for keys in per_page_keys:
        for key in keys:
            freq[key] += 1
    threshold = max(2, math.ceil(page_count * 0.30))
    return {key for key, count in freq.items() if count >= threshold}


def strip_standard_years(text: str) -> str:
    """Drop the year suffix of a standard citation so 2015 vs 2023 is not a content change."""
    return STD_YEAR_RE.sub(r"\1", str(text or ""))


def normalize_layout_noise(text: str) -> str:
    """Join hyphenated line breaks and collapse blank-line noise. Display text stays untouched."""
    s = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"-\n\s*", "", s)
    s = re.sub(r"[ \t]+\n", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def punctuation_fold(text: str) -> str:
    return re.sub(
        r"[\s\u3000.,;:!?，。；：！？、·•\-—–~'\"“”‘’()（）\[\]【】/\\]+",
        "",
        str(text or ""),
    )


def extract_figure_titles(*parts: str) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()
    for part in parts:
        for match in FIGURE_TITLE_RE.finditer(str(part or "")):
            label = re.sub(r"\s+", " ", match.group(0)).strip()
            key = label.lower()
            if key not in seen:
                seen.add(key)
                found.append(label)
    return found


def extract_foreword(clauses: list[dict[str, Any]]) -> dict[str, Any]:
    """Pull the Foreword / 前言 block, including the official 'main changes' paragraph."""
    empty = {"present": False, "clause_id": "", "title": "", "text": "", "main_changes": ""}
    for clause in clauses:
        cid = str(clause.get("clause_id") or "").strip()
        title = str(clause.get("title") or "").strip()
        if cid.lower() not in {"foreword", "前言"} and title.lower() not in {"foreword", "前言"}:
            continue
        text = str(clause.get("content") or "").strip()
        main = ""
        matched = MAIN_CHANGES_RE.search(text)
        if matched:
            main = text[matched.start():].strip()
            if len(main) > 1800:
                main = main[:1800].rstrip() + "…"
        return {
            "present": True,
            "clause_id": cid or title,
            "title": title or cid,
            "text": text,
            "main_changes": main,
        }
    return empty


def _attach_figures(clauses: list[dict[str, Any]], page_images: dict[int, int] | None = None) -> None:
    page_images = page_images or {}
    for clause in clauses:
        clause["figure_titles"] = extract_figure_titles(clause.get("title") or "", clause.get("content") or "")
        start = clause.get("page_start")
        end = clause.get("page_end") or start
        if page_images and start:
            clause["image_count"] = sum(int(page_images.get(p, 0)) for p in range(int(start), int(end) + 1))
        else:
            clause["image_count"] = int(clause.get("image_count") or 0)


def _table_lines_and_rects(page) -> tuple[list[tuple[float, list[str]]], list[Any]]:
    """Return (y0, pipe-rows) and bboxes for real multi-cell tables. Empty when none."""
    try:
        found = page.find_tables()
    except Exception:
        return [], []
    tables = getattr(found, "tables", None) or []
    groups: list[tuple[float, list[str]]] = []
    rects: list[Any] = []
    for table in tables:
        try:
            data = table.extract() or []
            bbox = table.bbox
        except Exception:
            continue
        lines: list[str] = []
        for row in data:
            cells = [re.sub(r"\s+", " ", str(cell or "")).strip() for cell in (row or [])]
            if sum(1 for cell in cells if cell) < 2:
                continue
            lines.append("| " + " | ".join(cells) + " |")
        if len(lines) < 2:
            continue
        groups.append((float(bbox[1]), lines))
        rects.append(pymupdf.Rect(bbox))
    return groups, rects


def _block_inside_table(block: tuple, rects: list[Any]) -> bool:
    if not rects or len(block) < 4:
        return False
    block_rect = pymupdf.Rect(block[:4])
    area = block_rect.get_area()
    if area <= 0:
        return False
    for table_rect in rects:
        overlap = block_rect & table_rect
        if overlap.get_area() >= 0.45 * area:
            return True
    return False


def _normalize_clause_id(cid: str) -> str:
    s = re.sub(r"\s+", " ", str(cid or "").strip())
    s = re.sub(r"^附录\s+([A-Z])$", r"附录\1", s, flags=re.IGNORECASE)
    return s.lower()


def _is_toc_page(lines: list[str], prev_was_toc: bool = False) -> bool:
    clean = [ln.strip() for ln in lines if ln.strip()]
    if not clean:
        return False
    for ln in clean[:6]:
        if TOC_HEADER_RE.match(ln):
            return True
    dot_hits = sum(1 for ln in clean if DOT_LEADER_RE.search(ln))
    if dot_hits >= 4:
        return True
    if prev_was_toc and len(clean) >= 4:
        if dot_hits >= 2:
            return True
        ends_with_num = sum(1 for ln in clean if re.search(r"\s+\d{1,4}\s*$", ln))
        if (ends_with_num / len(clean)) >= 0.65:
            return True
    return False


def _match_clause_heading(line: str, is_word_heading: bool = False) -> tuple[str, str, int] | None:
    """Detect whether a single line starts a standard clause. Returns (clause_id, title, level) or None."""
    text = re.sub(r"\s+", " ", line.strip())
    if not text or len(text) > 180:
        return None
    if DOT_LEADER_RE.search(text):
        return None

    low = text.lower()
    # 1. Exact named top-level sections
    if low in NAMED_SECTIONS:
        canonical, lvl = NAMED_SECTIONS[low]
        return canonical, canonical, lvl

    # 2. English Annex / Appendix (supports ISO "Annex A" and ASTM "Annex A1" / "Appendix X1")
    m_en = ANNEX_EN_RE.match(text)
    if m_en:
        prefix = "Appendix" if m_en.group(1).lower() == "appendix" else "Annex"
        code = m_en.group(2).upper()
        title = (m_en.group(3) or "").strip()
        if not is_word_heading and title:
            if ANNEX_PROSE_START_RE.match(title) or title.endswith((".", "。", ";", "；")):
                return None
        cid_annex = f"{prefix} {code}"
        return cid_annex, title or cid_annex, 1

    # 3. Chinese 附录 (supports 附录A, 附录A1)
    m_zh = ANNEX_ZH_RE.match(text)
    if m_zh:
        code = m_zh.group(1).upper()
        title = (m_zh.group(2) or "").strip()
        if not is_word_heading and title:
            if ANNEX_PROSE_START_RE.match(title) or title.endswith((".", "。", ";", "；")):
                return None
        cid_zh = f"附录{code}"
        return cid_zh, title or cid_zh, 1

    # 4. Numeric hierarchical clause (1, 1., 4.1, 4.1., 4.10.2.1, A.1, A1.1, X1.2)
    m_num = NUMERIC_CLAUSE_RE.match(text)
    if not m_num:
        return None

    cid = m_num.group(1)
    rest = (m_num.group(2) or "").strip()

    # Reject 0 or 0.x decimals
    parts = cid.split(".")
    if parts[0] == "0":
        return None

    # Reject single integer > 50 (e.g., years "2026", force "1000", sample counts)
    is_single_int = len(parts) == 1 and parts[0].isdigit()
    if is_single_int:
        num_val = int(parts[0])
        if num_val < 1 or num_val > 50:
            return None
        if not rest:
            return None
        if not is_word_heading and (len(rest) > 90 or rest.endswith((".", "。", ";", "；"))):
            return None

    if not rest:
        if not is_word_heading:
            return None
    else:
        if UNIT_START_EN_RE.match(rest) or UNIT_START_ZH_SYM_RE.match(rest):
            return None
        if re.match(r"^[-–—~]\s*\d", rest):
            return None
        if not is_word_heading:
            if len(rest) > 120 or DOTTED_PROSE_START_RE.match(rest) or rest.endswith((".", "。", ";", "；")):
                return None

    level = min(5, len(parts))
    return cid, rest, level


def _format_page_range(p_start: int | None, p_end: int | None) -> str:
    if not p_start:
        return "—"
    if not p_end or p_end == p_start:
        return f"P.{p_start}"
    return f"P.{p_start}–P.{p_end}"


def chunk_into_clauses(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Group cleaned line entries ({text, page, is_heading}) into structured standard clause nodes."""
    clauses: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None
    preamble_lines: list[str] = []
    preamble_pages: list[int] = []
    seen_ids: Counter[str] = Counter()
    auto_heading_counters = [0, 0, 0, 0, 0]

    def _next_auto_heading_id(h_lvl: int) -> str:
        lvl = max(1, min(5, h_lvl))
        auto_heading_counters[lvl - 1] += 1
        for k in range(lvl, 5):
            auto_heading_counters[k] = 0
        # Ensure parent levels are at least 1 if document jumped straight to Heading 2
        parts = [str(max(1, auto_heading_counters[i])) for i in range(lvl)]
        return ".".join(parts)

    def _flush_current() -> None:
        nonlocal current
        if current is None:
            return
        body = "\n".join(current["lines"]).strip()
        base_id = current["clause_id"]
        norm_base = _normalize_clause_id(base_id)
        seen_ids[norm_base] += 1
        final_id = base_id if seen_ids[norm_base] == 1 else f"{base_id} ({seen_ids[norm_base]})"
        pages = [p for p in current["pages"] if p]
        p_start = min(pages) if pages else None
        p_end = max(pages) if pages else None
        clauses.append(
            {
                "clause_id": final_id,
                "norm_id": _normalize_clause_id(final_id),
                "level": current["level"],
                "title": current["title"],
                "content": body,
                "page_start": p_start,
                "page_end": p_end,
                "page_range": _format_page_range(p_start, p_end),
                "image_count": int(current.get("images") or 0),
            }
        )
        current = None

    for item in entries:
        text = str(item.get("text") or "").strip()
        if not text:
            continue
        page = item.get("page")
        is_heading = bool(item.get("is_heading"))
        heading_level = int(item.get("heading_level") or 0)

        matched = _match_clause_heading(text, is_word_heading=is_heading)
        # Support Word auto-numbered headings (<w:numPr>) where literal numbers are omitted from para.text
        if matched is None and is_heading and heading_level >= 1 and len(text) <= 140:
            auto_cid = _next_auto_heading_id(heading_level)
            matched = (auto_cid, text, min(5, heading_level))
        if matched is not None:
            if current is None and preamble_lines:
                p_start = min(preamble_pages) if preamble_pages else None
                p_end = max(preamble_pages) if preamble_pages else None
                clauses.append(
                    {
                        "clause_id": "0",
                        "norm_id": "0",
                        "level": 1,
                        "title": "标准封面与基本信息",
                        "content": "\n".join(preamble_lines).strip(),
                        "page_start": p_start,
                        "page_end": p_end,
                        "page_range": _format_page_range(p_start, p_end),
                    }
                )
                preamble_lines = []
                preamble_pages = []
            _flush_current()
            cid, title, level = matched
            current = {
                "clause_id": cid,
                "title": title,
                "level": level,
                "lines": [],
                "pages": [page] if page else [],
                "images": int(item.get("images") or 0),
            }
        else:
            if current is None:
                preamble_lines.append(text)
                if page:
                    preamble_pages.append(page)
            else:
                current["lines"].append(text)
                current["images"] = int(current.get("images") or 0) + int(item.get("images") or 0)
                if page:
                    current["pages"].append(page)

    _flush_current()

    if not clauses and preamble_lines:
        p_start = min(preamble_pages) if preamble_pages else None
        p_end = max(preamble_pages) if preamble_pages else None
        clauses.append(
            {
                "clause_id": "1",
                "norm_id": "1",
                "level": 1,
                "title": "标准全文内容",
                "content": "\n".join(preamble_lines).strip(),
                "page_start": p_start,
                "page_end": p_end,
                "page_range": _format_page_range(p_start, p_end),
            }
        )

    return clauses


def _order_pdf_blocks(blocks: list[tuple], page_w: float) -> list[tuple]:
    """Order PDF text blocks column-aware for two-column ASTM standards, else top-to-bottom."""
    text_blocks = [b for b in blocks if not (len(b) >= 7 and b[6] != 0) and str(b[4] or "").strip()]
    if len(text_blocks) <= 1 or page_w <= 0:
        return text_blocks

    mid = page_w * 0.5
    left_col = [b for b in text_blocks if b[2] <= mid + page_w * 0.03]
    right_col = [b for b in text_blocks if b[0] >= mid - page_w * 0.03 and b not in left_col]
    spanning = [b for b in text_blocks if b not in left_col and b not in right_col]

    # Genuine two-column layout detected when both left and right have >= 2 distinct blocks
    if len(left_col) >= 2 and len(right_col) >= 2:
        min_col_y = min(min(b[1] for b in left_col), min(b[1] for b in right_col))
        top_span = sorted([b for b in spanning if b[1] <= min_col_y], key=lambda b: (round(b[1], 1), round(b[0], 1)))
        bot_span = sorted([b for b in spanning if b[1] > min_col_y], key=lambda b: (round(b[1], 1), round(b[0], 1)))
        left_sorted = sorted(left_col, key=lambda b: (round(b[1], 1), round(b[0], 1)))
        right_sorted = sorted(right_col, key=lambda b: (round(b[1], 1), round(b[0], 1)))
        return top_span + left_sorted + right_sorted + bot_span

    return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))


def _parse_pdf(
    file_path: Path,
    crop_header_footer: bool = True,
    header_ratio: float = 0.08,
    footer_ratio: float = 0.08,
    skip_toc: bool = True,
    frequency_filter: bool = True,
) -> dict[str, Any]:
    try:
        doc = pymupdf.open(str(file_path))
    except Exception as exc:
        raise ValueError(f"PDF 文件无法打开，请确认文件未损坏（详情：{str(exc)[:120]}）") from exc

    try:
        if doc.is_encrypted and not doc.authenticate(""):
            raise ValueError("PDF 文件已加密且需要密码，请先解除密码保护后再上传")

        page_count = len(doc)
        if page_count == 0:
            raise ValueError("PDF 文件不包含任何页面")

        h_ratio = max(0.0, min(0.25, float(header_ratio))) if crop_header_footer else 0.0
        f_ratio = max(0.0, min(0.25, float(footer_ratio))) if crop_header_footer else 0.0

        total_non_ws_chars = 0
        # Each page stores list of (line_text, is_margin_block)
        raw_page_items: list[tuple[int, list[tuple[str, bool]]]] = []

        page_image_counts: dict[int, int] = {}
        band_keys_per_page: list[set[str]] = []
        for idx in range(page_count):
            page = doc[idx]
            page_num = idx + 1
            rect = page.rect
            try:
                page_image_counts[page_num] = len(page.get_images() or [])
            except Exception:
                page_image_counts[page_num] = 0

            band_keys: set[str] = set()
            try:
                full_blocks = page.get_text("blocks") or []
            except Exception:
                full_blocks = []
            top_band = rect.height * 0.15
            bot_band = rect.height * 0.85
            for blk in full_blocks:
                if len(blk) < 5:
                    continue
                y0, y1 = float(blk[1]), float(blk[3])
                if y0 >= top_band and y1 <= bot_band:
                    continue
                for raw_ln in str(blk[4] or "").splitlines():
                    gen = generalize_margin_line(raw_ln)
                    if gen and _is_frequency_candidate(gen, raw_ln):
                        band_keys.add(gen)
            band_keys_per_page.append(band_keys)

            full_text = page.get_text("text") or ""
            total_non_ws_chars += len(re.sub(r"\s+", "", full_text))

            clip = pymupdf.Rect(
                0,
                rect.height * h_ratio,
                rect.width,
                rect.height * (1.0 - f_ratio),
            )
            table_groups, table_rects = _table_lines_and_rects(page)
            blocks = _order_pdf_blocks(page.get_text("blocks", clip=clip) or [], rect.width)
            blocks = [blk for blk in blocks if not _block_inside_table(blk, table_rects)]
            items_on_page: list[tuple[str, bool]] = []
            top_margin_y = rect.height * 0.13
            bot_margin_y = rect.height * 0.87
            for blk in blocks:
                y0, y1 = float(blk[1]), float(blk[3])
                is_margin = (y0 < top_margin_y) or (y1 > bot_margin_y)
                b_text = str(blk[4] or "")
                for ln in b_text.splitlines():
                    cleaned = ln.strip()
                    if cleaned:
                        items_on_page.append((cleaned, is_margin))
            for _y0, lines in sorted(table_groups, key=lambda item: item[0]):
                for line in lines:
                    items_on_page.append((line, False))
            raw_page_items.append((page_num, items_on_page))

        noise_keys = frequency_noise_keys(band_keys_per_page, page_count) if frequency_filter else set()

        avg_chars = round(total_non_ws_chars / max(1, page_count), 1)
        is_scanned = avg_chars < SCAN_AVG_CHARS_THRESHOLD
        scan_warning = (
            f"检测到该 PDF 平均每页仅提取出 {avg_chars:.0f} 个有效字符，可能为纯图片扫描件，纯文本解析不完整，建议先进行 OCR 转换。"
            if is_scanned
            else ""
        )

        # Detect cross-page repeated header/footer watermarks ONLY in page margin bands
        # so repeated body/table labels ("NOTE", "Pass", "Unit") are never stripped!
        line_page_freq: Counter[str] = Counter()
        for _pnum, items_on_page in raw_page_items:
            margin_unique = {
                re.sub(r"\s+", " ", ln).strip()
                for ln, is_margin in items_on_page
                if is_margin and len(ln) <= 90
            }
            for u in margin_unique:
                line_page_freq[u] += 1
        repeat_threshold = max(3, int(page_count * 0.4))
        repeated_noise = {
            ln
            for ln, cnt in line_page_freq.items()
            if cnt >= repeat_threshold and _match_clause_heading(ln) is None
        }

        skipped_toc_pages: list[int] = []
        entries: list[dict[str, Any]] = []
        prev_was_toc = False
        toc_front_limit = max(6, int(page_count * 0.25))

        for page_num, items_on_page in raw_page_items:
            plain_lines = [ln for ln, _ in items_on_page]
            in_front_zone = (page_num <= toc_front_limit) or prev_was_toc
            if skip_toc and in_front_zone and _is_toc_page(plain_lines, prev_was_toc=prev_was_toc):
                skipped_toc_pages.append(page_num)
                prev_was_toc = True
                continue
            prev_was_toc = False

            for ln, is_margin in items_on_page:
                norm_ln = re.sub(r"\s+", " ", ln).strip()
                if not norm_ln:
                    continue
                if is_margin and norm_ln in repeated_noise:
                    continue
                generalized = generalize_margin_line(norm_ln)
                if (
                    generalized
                    and generalized in noise_keys
                    and _match_clause_heading(norm_ln) is None
                ):
                    continue
                if BOILERPLATE_RE.search(norm_ln):
                    continue
                # CRITICAL: Only strip isolated page numbers / Roman page numbers when in page margin bands!
                # Never strip body/table values like "1000", "1200", "-20", "mm", "cm", "m", "V", "DC", "C".
                if is_margin and (PAGE_NUM_ONLY_RE.match(norm_ln) or ROMAN_PAGE_RE.match(norm_ln)):
                    continue
                entries.append({"text": norm_ln, "page": page_num, "is_heading": False, "heading_level": 0})

        clauses = chunk_into_clauses(entries)
        _attach_figures(clauses, page_image_counts)
        return {
            "filename": file_path.name,
            "file_type": "pdf",
            "page_count": page_count,
            "avg_chars_per_page": avg_chars,
            "is_scanned_suspect": is_scanned,
            "scan_warning": scan_warning,
            "skipped_toc_pages": skipped_toc_pages,
            "clause_count": len(clauses),
            "clauses": clauses,
            "foreword": extract_foreword(clauses),
            "dropped_header_keys": sorted(noise_keys),
        }
    finally:
        doc.close()


def _serialize_docx_table(table: Table) -> list[str]:
    """Serialize a python-docx Table into clean pipe-delimited rows, deduplicating horizontal merges."""
    rows_out: list[str] = []
    for row in table.rows:
        seen_tcs: set[int] = set()
        cells_text: list[str] = []
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)
            txt = re.sub(r"\s+", " ", cell.text.replace("\r\n", " ").replace("\n", " ")).strip()
            cells_text.append(txt)
        if any(cells_text):
            rows_out.append("| " + " | ".join(cells_text) + " |")
    return rows_out


def _extract_heading_level(style_name: str) -> int:
    m = re.search(r"(?:heading|标题)\s*(\d)", style_name, flags=re.IGNORECASE)
    if m:
        return int(m.group(1))
    return 0


def _parse_docx(
    file_path: Path,
    skip_toc: bool = True,
) -> dict[str, Any]:
    try:
        # Open via explicit binary file handle so corrupt archives never leak Windows file locks
        with open(file_path, "rb") as fh:
            document = docx.Document(fh)
    except Exception as exc:
        raise ValueError(f"Word (.docx) 文件无法读取，请确认文件未损坏或未加密（详情：{str(exc)[:120]}）") from exc

    entries: list[dict[str, Any]] = []
    current_page = 1
    total_chars = 0
    in_toc_block = False

    # Walk XML body children in true document order so tables remain attached to their owning clause
    for child in document.element.body.iterchildren():
        if isinstance(child, CT_P):
            xml_str = child.xml
            if "lastRenderedPageBreak" in xml_str or 'w:type="page"' in xml_str:
                current_page += 1

            para = Paragraph(child, document)
            text = re.sub(r"\s+", " ", para.text.replace("\r\n", " ").replace("\n", " ")).strip()
            if not text:
                continue
            total_chars += len(re.sub(r"\s+", "", text))

            style_name = (para.style.name if para.style else "") or ""
            style_low = style_name.lower()

            if skip_toc and style_low.startswith("toc"):
                continue

            if skip_toc and TOC_HEADER_RE.match(text):
                in_toc_block = True
                continue
            if in_toc_block:
                if DOT_LEADER_RE.search(text) or re.search(r"\s+\d{1,4}\s*$", text):
                    continue
                in_toc_block = False

            if BOILERPLATE_RE.search(text):
                continue

            h_level = _extract_heading_level(style_name)
            is_heading = h_level > 0 or style_low.startswith("heading") or "标题" in style_name
            image_hits = child.xml.count(":blip")
            entries.append({
                "text": text,
                "page": current_page,
                "is_heading": is_heading,
                "heading_level": h_level,
                "images": image_hits,
            })

        elif isinstance(child, CT_Tbl):
            in_toc_block = False
            table = Table(child, document)
            for row_line in _serialize_docx_table(table):
                total_chars += len(re.sub(r"\s+", "", row_line))
                entries.append({"text": row_line, "page": current_page, "is_heading": False, "heading_level": 0})

    clauses = chunk_into_clauses(entries)
    _attach_figures(clauses, None)
    return {
        "filename": file_path.name,
        "file_type": "docx",
        "page_count": current_page,
        "avg_chars_per_page": round(total_chars / max(1, current_page), 1),
        "is_scanned_suspect": False,
        "scan_warning": "",
        "skipped_toc_pages": [],
        "clause_count": len(clauses),
        "clauses": clauses,
        "foreword": extract_foreword(clauses),
        "dropped_header_keys": [],
    }


def parse_standard_document(
    file_path: str | Path,
    crop_header_footer: bool = True,
    header_ratio: float = 0.08,
    footer_ratio: float = 0.08,
    skip_toc: bool = True,
    frequency_filter: bool = True,
) -> dict[str, Any]:
    """Parse an ISO / GB / ASTM standard document (.pdf or .docx) into structured clauses."""
    fp = Path(file_path)
    ext = fp.suffix.lower()
    if ext == ".pdf":
        return _parse_pdf(
            fp,
            crop_header_footer=crop_header_footer,
            header_ratio=header_ratio,
            footer_ratio=footer_ratio,
            skip_toc=skip_toc,
            frequency_filter=frequency_filter,
        )
    if ext == ".docx":
        return _parse_docx(fp, skip_toc=skip_toc)
    raise ValueError(f"不支持的标准文档格式“{ext}”，仅支持 .pdf 或 .docx 文件")


def inspect_standard_document(
    file_path: str | Path,
    crop_header_footer: bool = True,
    header_ratio: float = 0.08,
    footer_ratio: float = 0.08,
    skip_toc: bool = True,
    frequency_filter: bool = True,
) -> dict[str, Any]:
    """Inspect a standard document and return metadata + preview of detected clauses."""
    parsed = parse_standard_document(
        file_path,
        crop_header_footer=crop_header_footer,
        header_ratio=header_ratio,
        footer_ratio=footer_ratio,
        skip_toc=skip_toc,
        frequency_filter=frequency_filter,
    )
    return {
        "filename": parsed["filename"],
        "file_type": parsed["file_type"],
        "page_count": parsed["page_count"],
        "avg_chars_per_page": parsed["avg_chars_per_page"],
        "is_scanned_suspect": parsed["is_scanned_suspect"],
        "scan_warning": parsed["scan_warning"],
        "skipped_toc_pages": parsed["skipped_toc_pages"],
        "clause_count": parsed["clause_count"],
        "preview_clauses": [
            {
                "clause_id": c["clause_id"],
                "title": c["title"],
                "level": c["level"],
                "page_range": c["page_range"],
            }
            for c in parsed["clauses"][:8]
        ],
    }
