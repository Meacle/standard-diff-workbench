"""3-Stage Clause Anti-Misalignment & Renumbering Alignment Engine for ISO / GB / ASTM Standards."""
from __future__ import annotations

import difflib
from pathlib import Path
from typing import Any

from app.diff_engine import TOKEN_RE, build_token_diff, normalize_cell
from app.doc_parser import (
    normalize_layout_noise,
    parse_standard_document,
    punctuation_fold,
    strip_standard_years,
)


def _semantic_tokens(text: str) -> list[str]:
    return [t for t in TOKEN_RE.findall(text) if not t.isspace()]


def _token_sim(ta: list[str], tb: list[str], min_bound: float = 0.20) -> float:
    """Fast pre-tokenized SequenceMatcher similarity with real_quick_ratio & quick_ratio pruning."""
    if not ta and not tb:
        return 1.0
    if not ta or not tb:
        return 0.0
    if ta == tb:
        return 1.0
    sm = difflib.SequenceMatcher(None, ta, tb, autojunk=False)
    if sm.real_quick_ratio() < min_bound:
        return 0.0
    if sm.quick_ratio() < min_bound:
        return sm.quick_ratio()
    return sm.ratio()


def _clause_similarity(
    old_t_toks: list[str],
    old_c_toks: list[str],
    new_t_toks: list[str],
    new_c_toks: list[str],
) -> tuple[float, float, float, bool]:
    """Return (combined_sim, title_sim, content_sim, any_contents). Empty-vs-nonempty scores 0.0."""
    any_titles = bool(old_t_toks or new_t_toks)
    any_contents = bool(old_c_toks or new_c_toks)
    title_sim = _token_sim(old_t_toks, new_t_toks) if (old_t_toks and new_t_toks) else (1.0 if not any_titles else 0.0)
    content_sim = _token_sim(old_c_toks, new_c_toks) if (old_c_toks and new_c_toks) else (1.0 if not any_contents else 0.0)

    if any_titles and any_contents:
        combined = 0.6 * title_sim + 0.4 * content_sim
    elif any_titles:
        combined = title_sim
    elif any_contents:
        combined = content_sim
    else:
        combined = 1.0
    return combined, title_sim, content_sim, any_contents


def _prepare_compare_text(
    text: str,
    ignore_whitespace: bool,
    ignore_newlines: bool,
    ignore_standard_years: bool,
    ignore_layout_noise: bool,
) -> str:
    prepared = normalize_cell(text, ignore_whitespace, ignore_newlines)
    if ignore_layout_noise:
        prepared = normalize_layout_noise(prepared)
    if ignore_standard_years:
        prepared = strip_standard_years(prepared)
    return prepared


def _same_after_noise(left: str, right: str, ignore_layout_noise: bool) -> bool:
    if left == right:
        return True
    if ignore_layout_noise and punctuation_fold(left) == punctuation_fold(right):
        return True
    return False


def _figure_alert(old_raw: dict[str, Any] | None, new_raw: dict[str, Any] | None) -> str:
    old_raw = old_raw or {}
    new_raw = new_raw or {}
    old_titles = list(old_raw.get("figure_titles") or [])
    new_titles = list(new_raw.get("figure_titles") or [])
    old_images = int(old_raw.get("image_count") or 0)
    new_images = int(new_raw.get("image_count") or 0)
    if old_titles == new_titles and old_images == new_images:
        return ""
    if not (old_titles or new_titles or old_images or new_images):
        return ""
    return "🖼️ 含图示变更"


def diff_clause_lists(
    old_clauses: list[dict[str, Any]],
    new_clauses: list[dict[str, Any]],
    ignore_whitespace: bool = True,
    ignore_newlines: bool = True,
    renumber_threshold: float = 0.68,
    ignore_standard_years: bool = True,
    ignore_layout_noise: bool = True,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Align Old and New standard clause lists across 3 stages (+ Stage 2b in-place rewrite fallback)."""
    old_norm = []
    for i, c in enumerate(old_clauses):
        t_cmp = _prepare_compare_text(
            c.get("title", ""), ignore_whitespace, ignore_newlines, ignore_standard_years, ignore_layout_noise
        )
        c_cmp = _prepare_compare_text(
            c.get("content", ""), ignore_whitespace, ignore_newlines, ignore_standard_years, ignore_layout_noise
        )
        t_low = t_cmp.lower()
        c_low = c_cmp.lower()
        old_norm.append(
            {
                "idx": i,
                "raw": c,
                "norm_id": str(c.get("norm_id") or c.get("clause_id", "")).strip().lower(),
                "title_n": t_low,
                "content_n": c_low,
                "title_toks": _semantic_tokens(t_low),
                "content_toks": _semantic_tokens(c_low),
                "title_cmp": t_cmp,
                "content_cmp": c_cmp,
            }
        )

    new_norm = []
    for i, c in enumerate(new_clauses):
        t_cmp = _prepare_compare_text(
            c.get("title", ""), ignore_whitespace, ignore_newlines, ignore_standard_years, ignore_layout_noise
        )
        c_cmp = _prepare_compare_text(
            c.get("content", ""), ignore_whitespace, ignore_newlines, ignore_standard_years, ignore_layout_noise
        )
        t_low = t_cmp.lower()
        c_low = c_cmp.lower()
        new_norm.append(
            {
                "idx": i,
                "raw": c,
                "norm_id": str(c.get("norm_id") or c.get("clause_id", "")).strip().lower(),
                "title_n": t_low,
                "content_n": c_low,
                "title_toks": _semantic_tokens(t_low),
                "content_toks": _semantic_tokens(c_low),
                "title_cmp": t_cmp,
                "content_cmp": c_cmp,
            }
        )

    old_by_id: dict[str, int] = {o["norm_id"]: o["idx"] for o in old_norm if o["norm_id"]}
    new_by_id: dict[str, int] = {n["norm_id"]: n["idx"] for n in new_norm if n["norm_id"]}

    # matched_pairs: (o_idx, n_idx, match_type, similarity)
    matched_pairs: list[tuple[int, int, str, float]] = []
    matched_old: set[int] = set()
    matched_new: set[int] = set()
    deferred_same_id: list[tuple[int, int, float]] = []

    # ---------------- STAGE 1: Exact clause_id Match WITH Semantic Sanity Gate ----------------
    for nid, oi in old_by_id.items():
        if nid not in new_by_id:
            continue
        ni = new_by_id[nid]
        o_item = old_norm[oi]
        n_item = new_norm[ni]
        combined, _t_sim, c_sim, any_contents = _clause_similarity(
            o_item["title_toks"], o_item["content_toks"], n_item["title_toks"], n_item["content_toks"]
        )
        both_empty = not (o_item["title_toks"] or o_item["content_toks"] or n_item["title_toks"] or n_item["content_toks"])
        # Require content_sim >= 0.25 when either side has content so shared generic titles
        # ("Test procedure", "General", "要求") with shifted contents get released to Stage 2!
        passes_stage1 = both_empty or (combined >= 0.48 and (not any_contents or c_sim >= 0.25))
        if passes_stage1:
            matched_pairs.append((oi, ni, "exact", round(1.0 if both_empty else combined, 3)))
            matched_old.add(oi)
            matched_new.add(ni)
        else:
            deferred_same_id.append((oi, ni, combined))

    # ---------------- STAGE 2: Renumbering / Shifted Clause Detection ----------------
    unmatched_o = [i for i in range(len(old_norm)) if i not in matched_old]
    unmatched_n = [i for i in range(len(new_norm)) if i not in matched_new]

    if unmatched_o and unmatched_n:
        n_old_tot = max(1, len(old_norm))
        n_new_tot = max(1, len(new_norm))
        candidates: list[tuple[float, float, int, int]] = []

        for oi in unmatched_o:
            o_item = old_norm[oi]
            if not (o_item["title_toks"] or o_item["content_toks"]):
                continue
            for ni in unmatched_n:
                n_item = new_norm[ni]
                if not (n_item["title_toks"] or n_item["content_toks"]):
                    continue
                # Fast length-based upper bound pruning before computing full SequenceMatcher
                combined, _t_sim, c_sim, any_contents = _clause_similarity(
                    o_item["title_toks"], o_item["content_toks"], n_item["title_toks"], n_item["content_toks"]
                )
                if combined >= renumber_threshold and (not any_contents or c_sim >= 0.35):
                    rel_dist = abs((oi / n_old_tot) - (ni / n_new_tot))
                    candidates.append((combined, -rel_dist, oi, ni))

        candidates.sort(reverse=True)
        for combined, _, oi, ni in candidates:
            if oi in matched_old or ni in matched_new:
                continue
            mtype = "exact" if old_norm[oi]["norm_id"] == new_norm[ni]["norm_id"] else "renumbered"
            matched_pairs.append((oi, ni, mtype, round(combined, 3)))
            matched_old.add(oi)
            matched_new.add(ni)

    # ---------------- STAGE 2b: In-Place Total Rewrite Fallback ----------------
    for oi, ni, sim_val in deferred_same_id:
        if oi not in matched_old and ni not in matched_new:
            matched_pairs.append((oi, ni, "exact_rewrite", round(sim_val, 3)))
            matched_old.add(oi)
            matched_new.add(ni)

    # ---------------- STAGE 3: Classification, Token Diff & Natural Reading Order ----------------
    old_to_new_idx: dict[int, int] = {oi: ni for oi, ni, _, _ in matched_pairs}
    ordered_items: list[tuple[tuple[int, int, int, int], dict[str, Any]]] = []

    # 3a. Matched clauses (unchanged / modified / renumbered)
    for oi, ni, match_type, sim_val in matched_pairs:
        o_item = old_norm[oi]
        n_item = new_norm[ni]
        o_raw = o_item["raw"]
        n_raw = n_item["raw"]

        title_changed = not _same_after_noise(o_item["title_cmp"], n_item["title_cmp"], ignore_layout_noise)
        content_changed = not _same_after_noise(o_item["content_cmp"], n_item["content_cmp"], ignore_layout_noise)
        figure_alert = _figure_alert(o_raw, n_raw)
        any_text_changed = title_changed or content_changed

        if match_type == "renumbered":
            status = "renumbered"
        elif any_text_changed:
            status = "modified"
        else:
            status = "unchanged"

        # Stable clause-ID-based row_uid survives preamble/TOC count changes on recompare
        row_uid = f"c:{o_item['norm_id']}|{n_item['norm_id']}"
        item_obj = {
            "row_uid": row_uid,
            "status": status,
            "match_type": match_type,
            "similarity": sim_val,
            "content_changed": any_text_changed,
            "title_changed": title_changed,
            "old_clause_id": o_raw["clause_id"],
            "new_clause_id": n_raw["clause_id"],
            "level": n_raw.get("level", o_raw.get("level", 1)),
            "title": n_raw.get("title") or o_raw.get("title") or "",
            "old_title": o_raw.get("title", ""),
            "new_title": n_raw.get("title", ""),
            "old_content": o_raw.get("content", ""),
            "new_content": n_raw.get("content", ""),
            "old_page": o_raw.get("page_range", "—"),
            "new_page": n_raw.get("page_range", "—"),
            "title_segments": build_token_diff(o_raw.get("title", ""), n_raw.get("title", "")) if title_changed else [],
            "content_segments": build_token_diff(o_raw.get("content", ""), n_raw.get("content", "")) if content_changed else [],
            "figure_alert": figure_alert,
            "old_figure_titles": list(o_raw.get("figure_titles") or []),
            "new_figure_titles": list(n_raw.get("figure_titles") or []),
            "old_image_count": int(o_raw.get("image_count") or 0),
            "new_image_count": int(n_raw.get("image_count") or 0),
        }
        sort_key = (ni, 0, oi, ni)
        ordered_items.append((sort_key, item_obj))

    # 3b. Added clauses (new only)
    for ni, n_item in enumerate(new_norm):
        if ni in matched_new:
            continue
        n_raw = n_item["raw"]
        item_obj = {
            "row_uid": f"c:|{n_item['norm_id']}",
            "status": "added",
            "match_type": "added",
            "similarity": 0.0,
            "content_changed": True,
            "title_changed": True,
            "old_clause_id": None,
            "new_clause_id": n_raw["clause_id"],
            "level": n_raw.get("level", 1),
            "title": n_raw.get("title", ""),
            "old_title": "",
            "new_title": n_raw.get("title", ""),
            "old_content": "",
            "new_content": n_raw.get("content", ""),
            "old_page": "—",
            "new_page": n_raw.get("page_range", "—"),
            "title_segments": [],
            "content_segments": [],
            "figure_alert": _figure_alert(None, n_raw),
            "old_figure_titles": [],
            "new_figure_titles": list(n_raw.get("figure_titles") or []),
            "old_image_count": 0,
            "new_image_count": int(n_raw.get("image_count") or 0),
        }
        ordered_items.append(((ni, 0, -1, ni), item_obj))

    # 3c. Deleted clauses (old only) anchored right after nearest preceding matched Old clause
    sorted_matched_old = sorted(old_to_new_idx.keys())
    for oi, o_item in enumerate(old_norm):
        if oi in matched_old:
            continue
        o_raw = o_item["raw"]
        anchor_new_idx = -1
        for prev_oi in sorted_matched_old:
            if prev_oi < oi:
                anchor_new_idx = old_to_new_idx[prev_oi]
            else:
                break
        item_obj = {
            "row_uid": f"c:{o_item['norm_id']}|",
            "status": "deleted",
            "match_type": "deleted",
            "similarity": 0.0,
            "content_changed": True,
            "title_changed": True,
            "old_clause_id": o_raw["clause_id"],
            "new_clause_id": None,
            "level": o_raw.get("level", 1),
            "title": o_raw.get("title", ""),
            "old_title": o_raw.get("title", ""),
            "new_title": "",
            "old_content": o_raw.get("content", ""),
            "new_content": "",
            "old_page": o_raw.get("page_range", "—"),
            "new_page": "—",
            "title_segments": [],
            "content_segments": [],
            "figure_alert": _figure_alert(o_raw, None),
            "old_figure_titles": list(o_raw.get("figure_titles") or []),
            "new_figure_titles": [],
            "old_image_count": int(o_raw.get("image_count") or 0),
            "new_image_count": 0,
        }
        ordered_items.append(((anchor_new_idx, 1, oi, -1), item_obj))

    ordered_items.sort(key=lambda pair: pair[0])
    clauses_diff = [item for _, item in ordered_items]

    added = sum(1 for c in clauses_diff if c["status"] == "added")
    deleted = sum(1 for c in clauses_diff if c["status"] == "deleted")
    modified = sum(1 for c in clauses_diff if c["status"] == "modified")
    renumbered = sum(1 for c in clauses_diff if c["status"] == "renumbered")
    unchanged = sum(1 for c in clauses_diff if c["status"] == "unchanged")

    stats = {
        "total": len(clauses_diff),
        "added": added,
        "deleted": deleted,
        "modified": modified,
        "renumbered": renumbered,
        "unchanged": unchanged,
        "changed_total": added + deleted + modified + renumbered,
    }
    return stats, clauses_diff


def run_standard_doc_diff(
    old_file_path: str | Path,
    new_file_path: str | Path,
    crop_header_footer: bool = True,
    header_ratio: float = 0.08,
    footer_ratio: float = 0.08,
    skip_toc: bool = True,
    ignore_whitespace: bool = True,
    ignore_newlines: bool = True,
    renumber_threshold: float = 0.68,
    ignore_standard_years: bool = True,
    ignore_layout_noise: bool = True,
    frequency_filter: bool = True,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Parse two standard documents (.pdf / .docx) and run 3-stage clause alignment."""
    old_doc = parse_standard_document(
        old_file_path,
        crop_header_footer=crop_header_footer,
        header_ratio=header_ratio,
        footer_ratio=footer_ratio,
        skip_toc=skip_toc,
        frequency_filter=frequency_filter,
    )
    new_doc = parse_standard_document(
        new_file_path,
        crop_header_footer=crop_header_footer,
        header_ratio=header_ratio,
        footer_ratio=footer_ratio,
        skip_toc=skip_toc,
        frequency_filter=frequency_filter,
    )

    stats, clauses_diff = diff_clause_lists(
        old_clauses=old_doc["clauses"],
        new_clauses=new_doc["clauses"],
        ignore_whitespace=ignore_whitespace,
        ignore_newlines=ignore_newlines,
        renumber_threshold=renumber_threshold,
        ignore_standard_years=ignore_standard_years,
        ignore_layout_noise=ignore_layout_noise,
    )

    summary = {**stats}
    result = {
        "mode": "doc",
        "crop_header_footer": crop_header_footer,
        "header_ratio": header_ratio,
        "footer_ratio": footer_ratio,
        "skip_toc": skip_toc,
        "ignore_whitespace": ignore_whitespace,
        "ignore_newlines": ignore_newlines,
        "ignore_standard_years": ignore_standard_years,
        "ignore_layout_noise": ignore_layout_noise,
        "frequency_filter": frequency_filter,
        "old_foreword": old_doc.get("foreword") or {},
        "new_foreword": new_doc.get("foreword") or {},
        "old_meta": {
            "file_type": old_doc["file_type"],
            "page_count": old_doc["page_count"],
            "avg_chars_per_page": old_doc["avg_chars_per_page"],
            "is_scanned_suspect": old_doc["is_scanned_suspect"],
            "scan_warning": old_doc["scan_warning"],
            "skipped_toc_pages": old_doc["skipped_toc_pages"],
            "clause_count": old_doc["clause_count"],
        },
        "new_meta": {
            "file_type": new_doc["file_type"],
            "page_count": new_doc["page_count"],
            "avg_chars_per_page": new_doc["avg_chars_per_page"],
            "is_scanned_suspect": new_doc["is_scanned_suspect"],
            "scan_warning": new_doc["scan_warning"],
            "skipped_toc_pages": new_doc["skipped_toc_pages"],
            "clause_count": new_doc["clause_count"],
        },
        "clauses": clauses_diff,
    }
    return summary, result
