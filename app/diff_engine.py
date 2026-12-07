"""4-Stage Anti-Misalignment Sequence Alignment & Bilingual Token-Level Diff Engine."""
from __future__ import annotations

import difflib
from pathlib import Path
import re
from typing import Any

from app.excel_parser import parse_sheet_table

TOKEN_RE = re.compile(r"[A-Za-z0-9_]+(?:[.\-/][A-Za-z0-9_]+)*|[\u4e00-\u9fff]|\s+|[^\s]", re.DOTALL)


def normalize_cell(
    text: str,
    ignore_whitespace: bool = True,
    ignore_newlines: bool = True,
) -> str:
    """Normalize text for noise-tolerant comparison while preserving display text separately."""
    if not text:
        return ""
    s = str(text).replace("\r\n", "\n").replace("\r", "\n")
    if ignore_whitespace:
        s = "\n".join(line.strip(" \t") for line in s.split("\n")).strip(" \t")
    if ignore_newlines:
        s = re.sub(r"[ \t]*\n+[ \t]*", " ", s)
        if ignore_whitespace:
            s = s.strip(" \t")
    return s


def build_token_diff(old_text: str, new_text: str) -> list[dict[str, str]]:
    """Compute clean bilingual word/number/CJK-character diff segments."""
    old_str = str(old_text or "")
    new_str = str(new_text or "")
    if old_str == new_str:
        return [{"op": "equal", "text": old_str}] if old_str else []

    old_tokens = TOKEN_RE.findall(old_str)
    new_tokens = TOKEN_RE.findall(new_str)
    matcher = difflib.SequenceMatcher(None, old_tokens, new_tokens, autojunk=False)

    segments: list[dict[str, str]] = []

    def _push(op: str, chunk: str) -> None:
        if not chunk:
            return
        if segments and segments[-1]["op"] == op:
            segments[-1]["text"] += chunk
        else:
            segments.append({"op": op, "text": chunk})

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            _push("equal", "".join(old_tokens[i1:i2]))
        elif tag == "delete":
            _push("delete", "".join(old_tokens[i1:i2]))
        elif tag == "insert":
            _push("insert", "".join(new_tokens[j1:j2]))
        elif tag == "replace":
            _push("delete", "".join(old_tokens[i1:i2]))
            _push("insert", "".join(new_tokens[j1:j2]))

    return segments


def _reconcile_columns(
    old_headers: list[str],
    new_headers: list[str],
) -> tuple[list[str], list[str], list[str], list[str], dict[str, str], dict[str, str]]:
    """Align column headers case-insensitively across versions without losing added/removed cols."""
    new_norm_map: dict[str, str] = {}
    for nh in new_headers:
        nk = nh.strip().lower()
        if nk not in new_norm_map:
            new_norm_map[nk] = nh

    old_to_unified: dict[str, str] = {}
    new_to_unified: dict[str, str] = {nh: nh for nh in new_headers}
    common_cols: list[str] = []
    removed_cols: list[str] = []
    matched_new_set: set[str] = set()

    for oh in old_headers:
        ok = oh.strip().lower()
        if ok in new_norm_map and new_norm_map[ok] not in matched_new_set:
            unified = new_norm_map[ok]
            old_to_unified[oh] = unified
            matched_new_set.add(unified)
            common_cols.append(unified)
        else:
            old_to_unified[oh] = oh
            removed_cols.append(oh)

    added_cols = [nh for nh in new_headers if nh not in matched_new_set]
    all_columns = list(new_headers) + [c for c in removed_cols if c not in new_headers]
    return all_columns, common_cols, added_cols, removed_cols, old_to_unified, new_to_unified


def _remap_row_cells(rows: list[dict[str, Any]], col_map: dict[str, str]) -> list[dict[str, Any]]:
    mapped: list[dict[str, Any]] = []
    for r in rows:
        new_cells = {col_map.get(k, k): v for k, v in r["cells"].items()}
        mapped.append({"excel_row": r["excel_row"], "cells": new_cells})
    return mapped


def _resolve_col_name(requested: str, all_columns: list[str]) -> str | None:
    if requested in all_columns:
        return requested
    low = requested.strip().lower()
    for c in all_columns:
        if c.strip().lower() == low:
            return c
    return None


def _row_signature(
    row: dict[str, Any],
    key_cols: list[str],
    common_cols: list[str],
    category_col: str | None,
    ignore_whitespace: bool,
    ignore_newlines: bool,
) -> dict[str, Any]:
    cells = row["cells"]
    key_parts_raw = [cells.get(k, "").strip() for k in key_cols]
    key_parts_norm = [normalize_cell(cells.get(k, ""), ignore_whitespace, ignore_newlines).lower() for k in key_cols]
    key_norm = "\x1f".join(key_parts_norm) if any(key_parts_norm) else ""
    key_display = " / ".join(p for p in key_parts_raw if p)

    non_key_cols = [c for c in common_cols if c not in key_cols]
    body_parts = [normalize_cell(cells.get(c, ""), ignore_whitespace, ignore_newlines).lower() for c in non_key_cols]
    body_norm = " | ".join(p for p in body_parts if p)

    full_parts = [normalize_cell(cells.get(c, ""), ignore_whitespace, ignore_newlines) for c in common_cols]
    full_fingerprint = "\x1f".join(full_parts)

    cat_raw = cells.get(category_col, "").strip() if category_col else ""
    cat_norm = normalize_cell(cat_raw, ignore_whitespace, ignore_newlines).lower()

    return {
        "excel_row": row["excel_row"],
        "cells": cells,
        "key_norm": key_norm,
        "key_display": key_display,
        "body_norm": body_norm,
        "full_fingerprint": full_fingerprint,
        "cat_raw": cat_raw,
        "cat_norm": cat_norm,
    }


def _sim_ratio(a: str, b: str) -> float:
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    if sm.quick_ratio() < 0.30:
        return sm.quick_ratio()
    return sm.ratio()


def diff_sheet_tables(
    old_table: dict[str, Any] | None,
    new_table: dict[str, Any] | None,
    key_columns: list[str] | None = None,
    category_col: str | None = None,
    ignore_whitespace: bool = True,
    ignore_newlines: bool = True,
    fuzzy_threshold: float = 0.72,
    sheet_index: int = 0,
) -> dict[str, Any]:
    """Compare two parsed sheet tables using 4-stage anti-misalignment alignment."""
    old_headers = old_table["headers"] if old_table else []
    new_headers = new_table["headers"] if new_table else []
    old_sheet_name = old_table["sheet_name"] if old_table else None
    new_sheet_name = new_table["sheet_name"] if new_table else None

    all_columns, common_cols, added_cols, removed_cols, old_map, new_map = _reconcile_columns(
        old_headers, new_headers
    )
    old_rows_raw = _remap_row_cells(old_table["rows"], old_map) if old_table else []
    new_rows_raw = _remap_row_cells(new_table["rows"], new_map) if new_table else []

    # Resolve active key columns (1..2 columns)
    resolved_keys: list[str] = []
    for k in (key_columns or []):
        rc = _resolve_col_name(k, all_columns)
        if rc and rc not in resolved_keys:
            resolved_keys.append(rc)
    if not resolved_keys:
        fallback_rec = (
            (new_table.get("recommended_keys") if new_table else None)
            or (old_table.get("recommended_keys") if old_table else None)
            or []
        )
        for k in fallback_rec:
            rc = _resolve_col_name(k, common_cols or all_columns)
            if rc and rc not in resolved_keys:
                resolved_keys.append(rc)
    if not resolved_keys and (common_cols or all_columns):
        resolved_keys = [(common_cols or all_columns)[0]]
    resolved_keys = resolved_keys[:2]

    # Resolve category display column
    resolved_cat: str | None = None
    if category_col:
        resolved_cat = _resolve_col_name(category_col, all_columns)
    if not resolved_cat:
        rec_cat = (
            (new_table.get("recommended_category_col") if new_table else None)
            or (old_table.get("recommended_category_col") if old_table else None)
        )
        if rec_cat:
            resolved_cat = _resolve_col_name(rec_cat, all_columns)

    old_sigs = [
        _row_signature(r, resolved_keys, common_cols, resolved_cat, ignore_whitespace, ignore_newlines)
        for r in old_rows_raw
    ]
    new_sigs = [
        _row_signature(r, resolved_keys, common_cols, resolved_cat, ignore_whitespace, ignore_newlines)
        for r in new_rows_raw
    ]

    # matched_pairs: list of (o_idx, n_idx, match_type, similarity)
    matched_pairs: list[tuple[int, int, str, float]] = []
    matched_old: set[int] = set()
    matched_new: set[int] = set()

    # ---------------- STAGE 1: Exact Key Grouping + Duplicate Key Disambiguation ----------------
    old_by_key: dict[str, list[int]] = {}
    new_by_key: dict[str, list[int]] = {}
    for oi, osig in enumerate(old_sigs):
        if osig["key_norm"]:
            old_by_key.setdefault(osig["key_norm"], []).append(oi)
    for ni, nsig in enumerate(new_sigs):
        if nsig["key_norm"]:
            new_by_key.setdefault(nsig["key_norm"], []).append(ni)

    for key_norm, o_indices in old_by_key.items():
        n_indices = new_by_key.get(key_norm)
        if not n_indices:
            continue

        if len(o_indices) == 1 and len(n_indices) == 1:
            oi, ni = o_indices[0], n_indices[0]
            matched_pairs.append((oi, ni, "exact", 1.0))
            matched_old.add(oi)
            matched_new.add(ni)
            continue

        # Duplicate-key bucket: first lock rows with identical full_fingerprint in document order
        rem_o = list(o_indices)
        rem_n = list(n_indices)
        fp_to_new: dict[str, list[int]] = {}
        for ni in rem_n:
            fp_to_new.setdefault(new_sigs[ni]["full_fingerprint"], []).append(ni)

        still_o: list[int] = []
        used_bucket_n: set[int] = set()
        for oi in rem_o:
            fp = old_sigs[oi]["full_fingerprint"]
            bucket_matches = fp_to_new.get(fp)
            if bucket_matches:
                ni = bucket_matches.pop(0)
                matched_pairs.append((oi, ni, "exact", 1.0))
                matched_old.add(oi)
                matched_new.add(ni)
                used_bucket_n.add(ni)
            else:
                still_o.append(oi)

        still_n = [ni for ni in rem_n if ni not in used_bucket_n]

        # Disambiguate remaining duplicates via category + body similarity (optimal greedy bipartite)
        if still_o and still_n:
            scored: list[tuple[float, int, int, int]] = []
            for oi in still_o:
                osig = old_sigs[oi]
                for ni in still_n:
                    nsig = new_sigs[ni]
                    cat_bonus = 0.25 if (osig["cat_norm"] and osig["cat_norm"] == nsig["cat_norm"]) else 0.0
                    body_sim = _sim_ratio(osig["body_norm"], nsig["body_norm"])
                    score = min(1.0, body_sim * 0.75 + cat_bonus)
                    pos_delta = abs(oi - ni)
                    scored.append((score, -pos_delta, oi, ni))
            scored.sort(reverse=True)
            for score, _, oi, ni in scored:
                if oi in matched_old or ni in matched_new:
                    continue
                matched_pairs.append((oi, ni, "exact", round(score, 3)))
                matched_old.add(oi)
                matched_new.add(ni)

    # ---------------- STAGE 2: Context-Aware Fuzzy Key Alignment ----------------
    unmatched_o = [i for i in range(len(old_sigs)) if i not in matched_old]
    unmatched_n = [i for i in range(len(new_sigs)) if i not in matched_new]

    if unmatched_o and unmatched_n:
        n_old_total = max(1, len(old_sigs))
        n_new_total = max(1, len(new_sigs))
        fuzzy_candidates: list[tuple[float, float, int, int]] = []

        # Performance guard: pre-compute token sets when unmatched pool is large
        use_prefilter = (len(unmatched_o) * len(unmatched_n)) > 12000
        old_tokens_cache: dict[int, set[str]] = {}
        new_tokens_cache: dict[int, set[str]] = {}
        if use_prefilter:
            for oi in unmatched_o:
                old_tokens_cache[oi] = set(TOKEN_RE.findall(old_sigs[oi]["key_norm"] + " " + old_sigs[oi]["body_norm"]))
            for ni in unmatched_n:
                new_tokens_cache[ni] = set(TOKEN_RE.findall(new_sigs[ni]["key_norm"] + " " + new_sigs[ni]["body_norm"]))

        for oi in unmatched_o:
            osig = old_sigs[oi]
            for ni in unmatched_n:
                nsig = new_sigs[ni]
                if use_prefilter:
                    t1 = old_tokens_cache[oi]
                    t2 = new_tokens_cache[ni]
                    if t1 and t2 and (len(t1 & t2) / max(1, min(len(t1), len(t2)))) < 0.20:
                        continue

                same_cat = bool(osig["cat_norm"] and osig["cat_norm"] == nsig["cat_norm"])
                if osig["key_norm"] and nsig["key_norm"]:
                    # Fast upper-bound check before full ratio
                    k_sm = difflib.SequenceMatcher(None, osig["key_norm"], nsig["key_norm"], autojunk=False)
                    if k_sm.quick_ratio() < 0.35:
                        continue
                    key_sim = k_sm.ratio()
                    body_sim = _sim_ratio(osig["body_norm"], nsig["body_norm"]) if (osig["body_norm"] or nsig["body_norm"]) else key_sim
                    combined = min(1.0, 0.65 * key_sim + 0.35 * body_sim + (0.05 if same_cat else 0.0))
                    passes_guard = combined >= fuzzy_threshold and (
                        key_sim >= 0.60 or (body_sim >= 0.85 and key_sim >= 0.35)
                    )
                else:
                    if not (osig["body_norm"] and nsig["body_norm"]):
                        continue
                    body_sim = _sim_ratio(osig["body_norm"], nsig["body_norm"])
                    combined = body_sim
                    passes_guard = combined >= 0.85

                if passes_guard:
                    rel_dist = abs((oi / n_old_total) - (ni / n_new_total))
                    fuzzy_candidates.append((combined, -rel_dist, oi, ni))

        fuzzy_candidates.sort(reverse=True)
        for combined, _, oi, ni in fuzzy_candidates:
            if oi in matched_old or ni in matched_new:
                continue
            matched_pairs.append((oi, ni, "fuzzy", round(combined, 3)))
            matched_old.add(oi)
            matched_new.add(ni)

    # ---------------- STAGE 3: Classification & Token-Level Cell Diffs ----------------
    added_col_set = set(added_cols)
    removed_col_set = set(removed_cols)

    old_to_new_excel_row: dict[int, int] = {oi: new_sigs[ni]["excel_row"] for oi, ni, _, _ in matched_pairs}
    items_with_sort_key: list[tuple[tuple[int, int, int, int], dict[str, Any]]] = []

    # 3a. Matched rows (modified or unchanged)
    for oi, ni, match_type, sim in matched_pairs:
        osig = old_sigs[oi]
        nsig = new_sigs[ni]
        changed_columns: list[str] = []
        cell_diffs: dict[str, dict[str, Any]] = {}

        for col in all_columns:
            old_val = osig["cells"].get(col, "")
            new_val = nsig["cells"].get(col, "")
            old_n = normalize_cell(old_val, ignore_whitespace, ignore_newlines)
            new_n = normalize_cell(new_val, ignore_whitespace, ignore_newlines)
            if old_n != new_n:
                changed_columns.append(col)
                col_status = (
                    "added_col"
                    if col in added_col_set
                    else ("removed_col" if col in removed_col_set else "changed")
                )
                cell_diffs[col] = {
                    "old": old_val,
                    "new": new_val,
                    "col_status": col_status,
                    "segments": build_token_diff(old_val, new_val),
                }

        status = "modified" if changed_columns else "unchanged"
        row_obj = {
            "row_uid": f"s{sheet_index}:o{osig['excel_row']}:n{nsig['excel_row']}",
            "status": status,
            "match_type": match_type,
            "similarity": sim,
            "old_row": osig["excel_row"],
            "new_row": nsig["excel_row"],
            "category": nsig["cat_raw"] or osig["cat_raw"],
            "key_display": nsig["key_display"] or osig["key_display"] or f"行 {nsig['excel_row']}",
            "key_old": osig["key_display"],
            "key_new": nsig["key_display"],
            "changed_columns": changed_columns,
            "cell_diffs": cell_diffs,
            "old_cells": osig["cells"],
            "new_cells": nsig["cells"],
        }
        sort_key = (nsig["excel_row"], 0, osig["excel_row"], nsig["excel_row"])
        items_with_sort_key.append((sort_key, row_obj))

    # 3b. Added rows (new only)
    for ni, nsig in enumerate(new_sigs):
        if ni in matched_new:
            continue
        row_obj = {
            "row_uid": f"s{sheet_index}:o0:n{nsig['excel_row']}",
            "status": "added",
            "match_type": "added",
            "similarity": 0.0,
            "old_row": None,
            "new_row": nsig["excel_row"],
            "category": nsig["cat_raw"],
            "key_display": nsig["key_display"] or f"行 {nsig['excel_row']}",
            "key_old": "",
            "key_new": nsig["key_display"],
            "changed_columns": [c for c in new_headers if nsig["cells"].get(c, "").strip()],
            "cell_diffs": {},
            "old_cells": {},
            "new_cells": nsig["cells"],
        }
        sort_key = (nsig["excel_row"], 0, 0, nsig["excel_row"])
        items_with_sort_key.append((sort_key, row_obj))

    # 3c. Deleted rows (old only) — anchor right after nearest preceding matched Old row in New reading order
    sorted_matched_old = sorted(old_to_new_excel_row.keys())
    for oi, osig in enumerate(old_sigs):
        if oi in matched_old:
            continue
        anchor_new_row = 0
        for prev_oi in sorted_matched_old:
            if prev_oi < oi:
                anchor_new_row = old_to_new_excel_row[prev_oi]
            else:
                break
        row_obj = {
            "row_uid": f"s{sheet_index}:o{osig['excel_row']}:n0",
            "status": "deleted",
            "match_type": "deleted",
            "similarity": 0.0,
            "old_row": osig["excel_row"],
            "new_row": None,
            "category": osig["cat_raw"],
            "key_display": osig["key_display"] or f"行 {osig['excel_row']}",
            "key_old": osig["key_display"],
            "key_new": "",
            "changed_columns": [old_map.get(c, c) for c in old_headers if osig["cells"].get(old_map.get(c, c), "").strip()],
            "cell_diffs": {},
            "old_cells": osig["cells"],
            "new_cells": {},
        }
        sort_key = (anchor_new_row, 1, osig["excel_row"], 0)
        items_with_sort_key.append((sort_key, row_obj))

    # ---------------- STAGE 4: Natural Reading-Order Merge ----------------
    items_with_sort_key.sort(key=lambda pair: pair[0])
    ordered_rows = [item for _, item in items_with_sort_key]

    stats = {
        "total": len(ordered_rows),
        "added": sum(1 for r in ordered_rows if r["status"] == "added"),
        "deleted": sum(1 for r in ordered_rows if r["status"] == "deleted"),
        "modified": sum(1 for r in ordered_rows if r["status"] == "modified"),
        "unchanged": sum(1 for r in ordered_rows if r["status"] == "unchanged"),
    }

    label = (
        old_sheet_name
        if old_sheet_name == new_sheet_name
        else f"{old_sheet_name or '（无）'} → {new_sheet_name or '（无）'}"
    )

    return {
        "sheet_index": sheet_index,
        "label": label,
        "old_sheet": old_sheet_name,
        "new_sheet": new_sheet_name,
        "old_header_row": old_table["header_row"] if old_table else None,
        "new_header_row": new_table["header_row"] if new_table else None,
        "old_merged_count": old_table["merged_count"] if old_table else 0,
        "new_merged_count": new_table["merged_count"] if new_table else 0,
        "key_columns": resolved_keys,
        "category_col": resolved_cat,
        "all_columns": all_columns,
        "common_columns": common_cols,
        "added_columns": added_cols,
        "removed_columns": removed_cols,
        "stats": stats,
        "rows": ordered_rows,
    }


def run_workbook_diff(
    old_file_path: str | Path,
    new_file_path: str | Path,
    sheet_configs: list[dict[str, Any]],
    ignore_whitespace: bool = True,
    ignore_newlines: bool = True,
    fuzzy_threshold: float = 0.72,
    ignore_hidden: bool = True,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Parse configured sheet pairs from two Excel files and execute 4-stage diff."""
    sheet_results: list[dict[str, Any]] = []

    for idx, cfg in enumerate(sheet_configs):
        if cfg.get("enabled", True) is False:
            continue
        old_sheet = cfg.get("old_sheet")
        new_sheet = cfg.get("new_sheet")
        if not old_sheet and not new_sheet:
            continue

        old_table = (
            parse_sheet_table(
                old_file_path,
                old_sheet,
                header_row=cfg.get("old_header_row"),
                ignore_hidden=ignore_hidden,
            )
            if old_sheet
            else None
        )
        new_table = (
            parse_sheet_table(
                new_file_path,
                new_sheet,
                header_row=cfg.get("new_header_row"),
                ignore_hidden=ignore_hidden,
            )
            if new_sheet
            else None
        )

        sheet_diff = diff_sheet_tables(
            old_table=old_table,
            new_table=new_table,
            key_columns=cfg.get("key_columns"),
            category_col=cfg.get("category_col"),
            ignore_whitespace=ignore_whitespace,
            ignore_newlines=ignore_newlines,
            fuzzy_threshold=fuzzy_threshold,
            sheet_index=idx,
        )
        sheet_results.append(sheet_diff)

    total = sum(s["stats"]["total"] for s in sheet_results)
    added = sum(s["stats"]["added"] for s in sheet_results)
    deleted = sum(s["stats"]["deleted"] for s in sheet_results)
    modified = sum(s["stats"]["modified"] for s in sheet_results)
    unchanged = sum(s["stats"]["unchanged"] for s in sheet_results)

    summary = {
        "total": total,
        "added": added,
        "deleted": deleted,
        "modified": modified,
        "unchanged": unchanged,
        "changed_total": added + deleted + modified,
        "sheets_count": len(sheet_results),
        "sheet_summaries": [
            {
                "sheet_index": s["sheet_index"],
                "label": s["label"],
                "old_sheet": s["old_sheet"],
                "new_sheet": s["new_sheet"],
                "key_columns": s["key_columns"],
                "stats": s["stats"],
            }
            for s in sheet_results
        ],
    }

    result = {
        "ignore_whitespace": ignore_whitespace,
        "ignore_newlines": ignore_newlines,
        "ignore_hidden": ignore_hidden,
        "fuzzy_threshold": fuzzy_threshold,
        "sheets": sheet_results,
    }
    return summary, result
