"""Anti-misalignment Excel workbook parser with merged-cell expansion and hidden row/col filtering."""
from __future__ import annotations

from datetime import date, datetime, time
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

HEADER_KEYWORDS = (
    "test property",
    "evaluation property",
    "test item",
    "test name",
    "requirement",
    "criteria",
    "test method",
    "citation",
    "clause",
    "standard",
    "category",
    "section",
    "parameter",
    "sample",
    "evaluation",
    "description",
    "result",
    "remark",
    "note",
    "item no",
    "test no",
    "protocol",
    "测试项目",
    "测试项",
    "测试要求",
    "条款",
    "标准",
    "方法",
    "类别",
    "大类",
    "备注",
    "序号",
    "编号",
    "样品",
    "判定",
)

KEY_TIER1 = (
    "test property",
    "evaluation property",
    "test item",
    "test name",
    "clause",
    "item no",
    "test no",
    "item id",
    "test id",
    "code",
    "测试项目",
    "测试项",
    "条款编号",
    "项目编号",
    "条款号",
    "编号",
)

KEY_TIER2 = (
    "requirement",
    "evaluation",
    "citation",
    "standard",
    "property",
    "parameter",
    "description",
    "test method",
    "测试要求",
    "条款",
    "标准",
    "检测项",
    "测试方法",
)

KEY_TIER3 = (
    "category",
    "section",
    "group",
    "type",
    "大类",
    "分类",
    "类别",
    "分组",
)

KEY_PENALTY = (
    "note",
    "remark",
    "comment",
    "sample",
    "cost",
    "price",
    "tat",
    "result",
    "pass",
    "fail",
    "rating",
    "lab",
    "备注",
    "说明",
    "样品",
    "费用",
    "周期",
    "结果",
)

CATEGORY_KEYWORDS = (
    "category",
    "section",
    "group",
    "hazard",
    "class",
    "大类",
    "类别",
    "分类",
    "章节",
    "分组",
)


def format_cell_value(value: Any) -> str:
    """Convert an openpyxl cell value into a clean, deterministic string."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
            return value.strftime("%Y-%m-%d")
        return value.isoformat(sep=" ", timespec="seconds")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        if value.is_integer():
            return str(int(value))
        return f"{value:.12g}"
    return str(value)


def _get_hidden_columns(ws, max_col: int) -> set[int]:
    """Return 1-based column indices marked hidden, accounting for grouped column ranges."""
    hidden: set[int] = set()
    for key, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        c_min = getattr(dim, "min", None)
        c_max = getattr(dim, "max", None)
        if c_min is not None and c_max is not None:
            for c in range(int(c_min), min(int(c_max), max_col) + 1):
                hidden.add(c)
        elif isinstance(key, str) and key:
            try:
                idx = column_index_from_string(key)
                if idx <= max_col:
                    hidden.add(idx)
            except ValueError:
                pass
    return hidden


def _get_hidden_rows(ws, max_row: int) -> set[int]:
    """Return 1-based row indices marked hidden."""
    hidden: set[int] = set()
    for r_idx, dim in ws.row_dimensions.items():
        if getattr(dim, "hidden", False) and 1 <= int(r_idx) <= max_row:
            hidden.add(int(r_idx))
    return hidden


def _extract_unmerged_sheet(ws, ignore_hidden: bool = True) -> dict[str, Any]:
    """Read worksheet, expand merged cells BEFORE filtering hidden rows/cols, and trim blanks."""
    raw_max_row = ws.max_row or 0
    raw_max_col = ws.max_column or 0
    if raw_max_row == 0 or raw_max_col == 0:
        return {
            "grid": [],
            "raw_grid": [],
            "merged_ranges": [],
            "vertical_merged_cols": set(),
            "hidden_rows": set(),
            "hidden_cols": set(),
            "visible_cols": [],
            "max_row": 0,
            "max_col": 0,
            "hidden_rows_skipped": 0,
            "hidden_cols_skipped": 0,
        }

    # Read populated cells sparsely from ws._cells to avoid OOM/hang on ghost formatted rows/cols
    merged_ranges: list[tuple[int, int, int, int]] = []
    vertical_merged_cols: set[int] = set()
    for m_range in ws.merged_cells.ranges:
        min_c, min_r, max_c, max_r = m_range.bounds
        merged_ranges.append((min_r, min_c, max_r, max_c))
        if max_r > min_r and (max_c - min_c) <= 1:
            vertical_merged_cols.add(min_c)

    sparse_vals: dict[tuple[int, int], str] = {}
    eff_max_row = 0
    eff_max_col = 0
    raw_cells = getattr(ws, "_cells", None)
    if isinstance(raw_cells, dict):
        for (r_i, c_i), cell in raw_cells.items():
            val = getattr(cell, "value", None)
            if val is not None:
                sval = format_cell_value(val)
                if sval.strip() != "":
                    sparse_vals[(int(r_i), int(c_i))] = sval
                    if r_i > eff_max_row:
                        eff_max_row = int(r_i)
                    if c_i > eff_max_col:
                        eff_max_col = int(c_i)
    else:
        for r_i, row_vals in enumerate(
            ws.iter_rows(min_row=1, max_row=raw_max_row, min_col=1, max_col=raw_max_col, values_only=True),
            start=1,
        ):
            for c_i, val in enumerate(row_vals, start=1):
                if val is not None:
                    sval = format_cell_value(val)
                    if sval.strip() != "":
                        sparse_vals[(r_i, c_i)] = sval
                        if r_i > eff_max_row:
                            eff_max_row = r_i
                        if c_i > eff_max_col:
                            eff_max_col = c_i

    for min_r, min_c, max_r, max_c in merged_ranges:
        top_val = sparse_vals.get((min_r, min_c), "")
        if top_val.strip() != "":
            eff_max_row = max(eff_max_row, max_r)
            eff_max_col = max(eff_max_col, max_c)

    if eff_max_row == 0 or eff_max_col == 0:
        return {
            "grid": [],
            "raw_grid": [],
            "merged_ranges": merged_ranges,
            "vertical_merged_cols": vertical_merged_cols,
            "hidden_rows": set(),
            "hidden_cols": set(),
            "visible_cols": [],
            "max_row": 0,
            "max_col": 0,
            "hidden_rows_skipped": 0,
            "hidden_cols_skipped": 0,
        }

    # Build trimmed raw_grid and unmerged_grid directly from sparse non-empty cells
    raw_grid: list[list[str]] = [[""] * eff_max_col for _ in range(eff_max_row)]
    for (r_i, c_i), sval in sparse_vals.items():
        if 1 <= r_i <= eff_max_row and 1 <= c_i <= eff_max_col:
            raw_grid[r_i - 1][c_i - 1] = sval
    grid: list[list[str]] = [row[:] for row in raw_grid]

    # Expand ALL merged ranges onto grid BEFORE skipping hidden rows/columns
    # so visible rows still inherit merged category values whose top-left started on a hidden row.
    for min_r, min_c, max_r, max_c in merged_ranges:
        if min_r > eff_max_row or min_c > eff_max_col:
            continue
        top_val = raw_grid[min_r - 1][min_c - 1]
        r_end = min(max_r, eff_max_row)
        c_end = min(max_c, eff_max_col)
        for r in range(min_r - 1, r_end):
            for c in range(min_c - 1, c_end):
                grid[r][c] = top_val

    hidden_rows = _get_hidden_rows(ws, eff_max_row) if ignore_hidden else set()
    hidden_cols = _get_hidden_columns(ws, eff_max_col) if ignore_hidden else set()
    visible_cols = [c for c in range(1, eff_max_col + 1) if c not in hidden_cols]

    # Count hidden rows/cols that actually had content within effective bounds
    hidden_rows_skipped = len(hidden_rows)
    hidden_cols_skipped = len(hidden_cols)

    return {
        "grid": grid,
        "raw_grid": raw_grid,
        "merged_ranges": merged_ranges,
        "vertical_merged_cols": vertical_merged_cols,
        "hidden_rows": hidden_rows,
        "hidden_cols": hidden_cols,
        "visible_cols": visible_cols,
        "max_row": eff_max_row,
        "max_col": eff_max_col,
        "hidden_rows_skipped": hidden_rows_skipped,
        "hidden_cols_skipped": hidden_cols_skipped,
    }


def _header_keyword_score(text: str) -> bool:
    low = text.strip().lower()
    if not low or len(low) > 80:
        return False
    return any(kw in low for kw in HEADER_KEYWORDS)


def _detect_header_row(extracted: dict[str, Any]) -> int:
    """Detect 1-based header row using distinct raw cells so merged title banners never fool it."""
    max_row = extracted["max_row"]
    if max_row == 0:
        return 1

    grid = extracted["grid"]
    hidden_rows = extracted["hidden_rows"]
    visible_cols = extracted["visible_cols"]
    merged_ranges = extracted["merged_ranges"]

    if not visible_cols:
        return 1

    # Map each (r, c) inside a horizontal merged range to its origin (min_r, min_c)
    merge_origin: dict[tuple[int, int], tuple[int, int]] = {}
    for min_r, min_c, max_r, max_c in merged_ranges:
        if max_c > min_c:
            for r in range(min_r, min(max_r, max_row) + 1):
                for c in range(min_c, max_c + 1):
                    merge_origin[(r, c)] = (min_r, min_c)

    visible_rows = [r for r in range(1, max_row + 1) if r not in hidden_rows]
    if not visible_rows:
        return 1

    scan_limit = min(len(visible_rows), 30)
    best_row = visible_rows[0]
    best_score = -1e9

    for idx_in_vis in range(scan_limit):
        r = visible_rows[idx_in_vis]
        seen_origins: set[tuple[int, int]] = set()
        distinct_vals: list[str] = []

        for c in visible_cols:
            origin = merge_origin.get((r, c))
            if origin is not None:
                if origin in seen_origins:
                    continue
                seen_origins.add(origin)
            val = grid[r - 1][c - 1].strip()
            if val:
                distinct_vals.append(val)

        if not distinct_vals:
            continue

        n_dist = len(distinct_vals)
        # Penalize single-cell title banners heavily when sheet has multiple columns
        if n_dist == 1 and len(visible_cols) >= 2:
            score = -10.0
        else:
            kw_hits = sum(1 for v in distinct_vals if _header_keyword_score(v))
            short_text = sum(
                1
                for v in distinct_vals
                if len(v) <= 60 and not re.fullmatch(r"[-+]?\d+(?:\.\d+)?%?", v)
            )
            long_cells = sum(1 for v in distinct_vals if len(v) > 120)
            string_ratio = short_text / n_dist
            uniq_ratio = len({v.lower() for v in distinct_vals}) / n_dist

            # Check density of populated rows directly below this candidate header
            below_rows = visible_rows[idx_in_vis + 1 : idx_in_vis + 6]
            if below_rows:
                populated_below = sum(
                    1
                    for br in below_rows
                    if sum(1 for c in visible_cols if grid[br - 1][c - 1].strip()) >= min(2, len(visible_cols))
                )
                below_density = populated_below / len(below_rows)
            else:
                below_density = 0.0

            score = (
                n_dist * 1.5
                + kw_hits * 4.0
                + string_ratio * 2.0
                + uniq_ratio * 1.5
                + below_density * 2.0
                - long_cells * 2.5
                - (idx_in_vis * 0.05)  # slight preference for earlier row on tie
            )

        if score > best_score:
            best_score = score
            best_row = r

    return best_row


def _key_keyword_bonus(header_name: str) -> float:
    low = header_name.strip().lower()
    if any(kw in low for kw in KEY_PENALTY):
        return -3.0
    if any(kw in low for kw in KEY_TIER1):
        return 6.0
    if any(kw in low for kw in KEY_TIER2):
        return 3.5
    if any(kw in low for kw in KEY_TIER3):
        return 1.5
    return 0.0


def _recommend_keys_and_category(
    headers: list[str],
    col_indices: list[int],
    rows: list[dict[str, Any]],
    vertical_merged_cols: set[int],
) -> tuple[list[str], str | None]:
    """Recommend 1-2 alignment primary key columns and an optional category display column."""
    if not headers:
        return [], None

    total_rows = len(rows)
    col_stats: list[dict[str, Any]] = []

    for h, orig_c in zip(headers, col_indices):
        vals = [r["cells"].get(h, "").strip() for r in rows]
        non_empty = [v for v in vals if v]
        fill_rate = (len(non_empty) / total_rows) if total_rows > 0 else 0.0
        uniq_rate = (len({v.lower() for v in non_empty}) / len(non_empty)) if non_empty else 0.0
        lengths = sorted(len(v) for v in non_empty)
        med_len = lengths[len(lengths) // 2] if lengths else 0

        concise_bonus = 1.5 if (2 <= med_len <= 120) else (-1.5 if med_len > 300 else 0.0)
        kw_bonus = _key_keyword_bonus(h)
        score = kw_bonus + uniq_rate * 5.0 + fill_rate * 3.0 + concise_bonus

        col_stats.append(
            {
                "header": h,
                "orig_c": orig_c,
                "score": score,
                "kw_bonus": kw_bonus,
                "uniq_rate": uniq_rate,
                "fill_rate": fill_rate,
                "is_vmerged": orig_c in vertical_merged_cols,
            }
        )

    ranked = sorted(col_stats, key=lambda x: x["score"], reverse=True)
    primary = ranked[0]
    recommended = [primary["header"]]

    # If primary key uniqueness is < 0.90 and we have >= 2 rows & >= 2 columns, look for a helpful 2nd key
    if total_rows >= 2 and len(ranked) >= 2 and primary["uniq_rate"] < 0.90:
        best_second = None
        best_second_score = -1e9
        p_h = primary["header"]
        for cand in ranked[1:]:
            c_h = cand["header"]
            pairs = [
                (r["cells"].get(p_h, "").strip().lower(), r["cells"].get(c_h, "").strip().lower())
                for r in rows
            ]
            non_empty_pairs = [p for p in pairs if p[0] or p[1]]
            comp_uniq = (len(set(non_empty_pairs)) / len(non_empty_pairs)) if non_empty_pairs else 0.0
            gain = comp_uniq - primary["uniq_rate"]
            if gain >= 0.08:
                sec_score = comp_uniq * 6.0 + cand["kw_bonus"] + cand["fill_rate"] * 2.0
                if sec_score > best_second_score:
                    best_second_score = sec_score
                    best_second = c_h
        if best_second is not None:
            recommended.append(best_second)

    # Recommend a Category / Group display column (prefer vertical-merged or category-named column)
    category_col: str | None = None
    best_cat_score = 0.0
    for stat in col_stats:
        h = stat["header"]
        low = h.strip().lower()
        c_score = 0.0
        if any(kw in low for kw in CATEGORY_KEYWORDS):
            c_score += 5.0
        if stat["is_vmerged"]:
            c_score += 3.5
        if h in recommended and len(recommended) == 1:
            c_score -= 4.0
        if c_score > best_cat_score:
            best_cat_score = c_score
            category_col = h

    return recommended, category_col


def _build_sheet_table_from_extracted(
    sheet_name: str,
    extracted: dict[str, Any],
    header_row: int | None = None,
) -> dict[str, Any]:
    max_row = extracted["max_row"]
    visible_cols = extracted["visible_cols"]
    hidden_rows = extracted["hidden_rows"]
    grid = extracted["grid"]

    if max_row == 0 or not visible_cols:
        return {
            "sheet_name": sheet_name,
            "header_row": header_row or 1,
            "headers": [],
            "merged_count": len(extracted["merged_ranges"]),
            "hidden_rows_skipped": extracted["hidden_rows_skipped"],
            "hidden_cols_skipped": extracted["hidden_cols_skipped"],
            "recommended_keys": [],
            "recommended_category_col": None,
            "rows": [],
        }

    chosen_header_row = header_row if (header_row is not None and 1 <= header_row <= max_row) else _detect_header_row(extracted)

    # Determine active visible columns (keep columns that have non-empty header OR non-empty visible data below header)
    active_cols: list[int] = []
    for c in visible_cols:
        h_val = grid[chosen_header_row - 1][c - 1].strip()
        has_data = any(
            r not in hidden_rows and grid[r - 1][c - 1].strip() != ""
            for r in range(chosen_header_row + 1, max_row + 1)
        )
        if h_val or has_data:
            active_cols.append(c)

    # Clean & disambiguate headers
    seen_counts: dict[str, int] = {}
    headers: list[str] = []
    for c in active_cols:
        raw_h = re.sub(r"\s+", " ", grid[chosen_header_row - 1][c - 1].replace("\r\n", "\n").replace("\n", " ")).strip()
        base_name = raw_h if raw_h else f"Column {get_column_letter(c)}"
        count = seen_counts.get(base_name, 0) + 1
        seen_counts[base_name] = count
        final_name = base_name if count == 1 else f"{base_name} ({count})"
        headers.append(final_name)

    # Extract visible non-blank data rows below chosen_header_row
    rows: list[dict[str, Any]] = []
    for r in range(chosen_header_row + 1, max_row + 1):
        if r in hidden_rows:
            continue
        cells: dict[str, str] = {}
        non_empty = False
        for h, c in zip(headers, active_cols):
            val = grid[r - 1][c - 1]
            cells[h] = val
            if val.strip() != "":
                non_empty = True
        if non_empty:
            rows.append({"excel_row": r, "cells": cells})

    rec_keys, rec_cat = _recommend_keys_and_category(
        headers, active_cols, rows, extracted["vertical_merged_cols"]
    )

    return {
        "sheet_name": sheet_name,
        "header_row": chosen_header_row,
        "headers": headers,
        "merged_count": len(extracted["merged_ranges"]),
        "hidden_rows_skipped": extracted["hidden_rows_skipped"],
        "hidden_cols_skipped": extracted["hidden_cols_skipped"],
        "recommended_keys": rec_keys,
        "recommended_category_col": rec_cat,
        "rows": rows,
    }


def parse_sheet_table(
    file_path: str | Path,
    sheet_name: str,
    header_row: int | None = None,
    ignore_hidden: bool = True,
) -> dict[str, Any]:
    """Parse a single sheet into headers + unmerged rows using openpyxl(data_only=True)."""
    wb = load_workbook(str(file_path), data_only=True, read_only=False, keep_vba=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"工作表“{sheet_name}”不存在于文件 {Path(file_path).name} 中")
        ws = wb[sheet_name]
        extracted = _extract_unmerged_sheet(ws, ignore_hidden=ignore_hidden)
        return _build_sheet_table_from_extracted(sheet_name, extracted, header_row=header_row)
    finally:
        wb.close()


def inspect_workbook(file_path: str | Path, ignore_hidden: bool = True) -> dict[str, Any]:
    """Inspect all sheets in a .xlsx/.xlsm workbook, returning headers, recommendations, and previews."""
    fp = Path(file_path)
    wb = load_workbook(str(fp), data_only=True, read_only=False, keep_vba=False)
    try:
        sheets_info: list[dict[str, Any]] = []
        for name in wb.sheetnames:
            ws = wb[name]
            is_hidden = ws.sheet_state != "visible"
            extracted = _extract_unmerged_sheet(ws, ignore_hidden=ignore_hidden)
            table = _build_sheet_table_from_extracted(name, extracted, header_row=None)
            sheets_info.append(
                {
                    "name": name,
                    "hidden": is_hidden,
                    "row_count": len(table["rows"]),
                    "total_raw_rows": extracted["max_row"],
                    "col_count": len(table["headers"]),
                    "merged_count": table["merged_count"],
                    "hidden_rows_skipped": table["hidden_rows_skipped"],
                    "hidden_cols_skipped": table["hidden_cols_skipped"],
                    "detected_header_row": table["header_row"],
                    "headers": table["headers"],
                    "recommended_keys": table["recommended_keys"],
                    "recommended_category_col": table["recommended_category_col"],
                    "preview_rows": table["rows"][:5],
                }
            )
        return {
            "filename": fp.name,
            "sheet_count": len(sheets_info),
            "sheets": sheets_info,
        }
    finally:
        wb.close()


def match_sheets(old_sheets: list[dict[str, Any]], new_sheets: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Auto-match sheets by exact name first, then case/whitespace-insensitive name."""
    matches: list[dict[str, Any]] = []
    used_old: set[str] = set()
    used_new: set[str] = set()

    new_by_exact = {s["name"]: s for s in new_sheets}
    new_by_norm: dict[str, list[dict[str, Any]]] = {}
    for s in new_sheets:
        key = re.sub(r"\s+", " ", s["name"].strip().lower())
        new_by_norm.setdefault(key, []).append(s)

    # Pass 1: exact sheet name match
    for osheet in old_sheets:
        oname = osheet["name"]
        if oname in new_by_exact and oname not in used_new:
            nsheet = new_by_exact[oname]
            used_old.add(oname)
            used_new.add(oname)
            is_hidden = bool(osheet.get("hidden")) or bool(nsheet.get("hidden"))
            matches.append(
                {
                    "old_sheet": oname,
                    "new_sheet": oname,
                    "matched": True,
                    "enabled": not is_hidden,
                    "match_reason": "同名自动匹配" if not is_hidden else "同名匹配（隐藏工作表，默认不勾选）",
                }
            )

    # Pass 2: case & whitespace insensitive match
    for osheet in old_sheets:
        oname = osheet["name"]
        if oname in used_old:
            continue
        norm_key = re.sub(r"\s+", " ", oname.strip().lower())
        candidates = [ns for ns in new_by_norm.get(norm_key, []) if ns["name"] not in used_new]
        if candidates:
            nsheet = candidates[0]
            used_old.add(oname)
            used_new.add(nsheet["name"])
            is_hidden = bool(osheet.get("hidden")) or bool(nsheet.get("hidden"))
            matches.append(
                {
                    "old_sheet": oname,
                    "new_sheet": nsheet["name"],
                    "matched": True,
                    "enabled": not is_hidden,
                    "match_reason": "忽略大小写/空格匹配",
                }
            )

    # Pass 3: unmatched old sheets
    for osheet in old_sheets:
        oname = osheet["name"]
        if oname not in used_old:
            matches.append(
                {
                    "old_sheet": oname,
                    "new_sheet": None,
                    "matched": False,
                    "enabled": False,
                    "match_reason": "仅旧版存在（可手动指定对应新版 Sheet）",
                }
            )

    # Pass 4: unmatched new sheets
    for nsheet in new_sheets:
        nname = nsheet["name"]
        if nname not in used_new:
            matches.append(
                {
                    "old_sheet": None,
                    "new_sheet": nname,
                    "matched": False,
                    "enabled": False,
                    "match_reason": "仅新版存在（可手动指定对应旧版 Sheet）",
                }
            )

    return matches
