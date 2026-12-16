"""Standard and protocol library: ingest, latest-version guard, and FTS5 search."""
from __future__ import annotations

from difflib import SequenceMatcher
from pathlib import Path
import json
import re
import shutil
import uuid
from typing import Any

from app.db import LIBRARY_DIR, _connect, _now_iso, init_db
from app.doc_parser import parse_standard_document
from app.excel_parser import inspect_workbook

CODE_RE = re.compile(
    r"(?i)\b((?:EN\s+ISO|ISO/IEC|ISO|IEC|ASTM|GB/T|GB|BS\s+EN|BS|DIN|ANSI|UL)\s*"
    r"\d{2,6}(?:\s*[-‑–-]\s*\d{1,2})*)"
)


def code_from_match(match: re.Match, text: str) -> str:
    """Keep part numbers, but do not swallow a trailing edition year such as -2024."""
    code = normalize_code(match.group(1))
    tail = text[match.end():]
    if re.search(r"-(?:19|20)$", code) and re.match(r"\d{2}\b", tail):
        code = re.sub(r"-(?:19|20)$", "", code)
    return re.sub(r"-(?:19|20)\d{2}$", "", code)
YEAR_RE = re.compile(r"\b((?:19|20)\d{2})\b")
LABEL_RE = re.compile(r"(?i)(?:^|[^A-Za-z0-9])V\s*(\d+(?:\.\d+){0,2})\b")
CLAUSE_RE = re.compile(r"\b(\d{1,2}(?:\.\d{1,3}){1,5})\b")
CJK_RE = re.compile(r"[\u4e00-\u9fff]+")
FTS_TOKEN_RE = re.compile(r"[\w\u4e00-\u9fff.]+", re.UNICODE)


def normalize_code(raw: str) -> str:
    text = re.sub(r"\s+", " ", str(raw or "")).strip()
    text = text.replace("‑", "-").replace("–", "-")
    text = re.sub(r"\s*-\s*", "-", text)
    text = re.sub(r"(?i)^(en)\s+(iso)", r"EN ISO", text)
    text = re.sub(r"(?i)^(iso/iec)", "ISO/IEC", text)
    text = re.sub(r"(?i)^(iso|iec|astm|gb/t|gb|bs|din|ansi|ul)\b", lambda m: m.group(0).upper(), text)
    return text.strip()


def family_of(standard_code: str) -> str:
    code = normalize_code(standard_code)
    return re.sub(r"-\d+$", "", code)


def fts_fold(text: str) -> str:
    """Split each CJK run into single characters so unicode61 can match Chinese words."""
    folded = CJK_RE.sub(lambda m: " " + " ".join(m.group(0)) + " ", str(text or ""))
    return re.sub(r"\s+", " ", folded).strip()


def fts_match_query(text: str) -> str:
    folded = fts_fold(text)
    tokens = []
    for token in FTS_TOKEN_RE.findall(folded):
        cleaned = token.replace('"', "").strip(".")
        if cleaned:
            tokens.append(cleaned)
    if not tokens:
        return ""
    return " AND ".join(f'"{token}"' for token in tokens[:16])


PART_RE = re.compile(r"(?i)\bpart\s+(\d{1,2})\b|第\s*(\d{1,2})\s*部分")
SECTION_RE = re.compile(r"(?i)(?:§)\s*(\d+(?:\.\d+)+(?:\([a-z]\))?)")
SEE_CLAUSE_RE = re.compile(r"(?i)\b(?:see|clause)\s+(\d+(?:\.\d+){1,4})\b")
TRAILING_CLAUSE_RE = re.compile(r"(?i)^(?::\d{4})?\s*,?\s*(?:clause\s+)?(\d+(?:\.\d+){1,4})\b")


def _remember(found: list[str], code: str, clause: str = "") -> None:
    code = normalize_code(code)
    if not code:
        return
    if code not in found:
        found.append(code)
    if clause:
        token = f"{code}@{clause}"
        if token not in found:
            found.append(token)


def extract_references(text: str, self_code: str = "") -> list[str]:
    """Return cited standard codes. A '@clause' entry keeps the target clause for hop 2."""
    raw = str(text or "")
    own = normalize_code(self_code)
    family = family_of(own) if own else ""
    found: list[str] = []
    for match in CODE_RE.finditer(raw):
        code = code_from_match(match, raw)
        if not code or code == own:
            continue
        tail = raw[match.end(): match.end() + 32]
        clause_match = TRAILING_CLAUSE_RE.match(tail)
        _remember(found, code, clause_match.group(1) if clause_match else "")
    if family:
        for match in PART_RE.finditer(raw):
            part = match.group(1) or match.group(2)
            _remember(found, f"{family}-{int(part)}")
    for match in SECTION_RE.finditer(raw):
        _remember(found, f"§ {match.group(1)}")
    if own:
        for match in SEE_CLAUSE_RE.finditer(raw):
            _remember(found, f"{own}@{match.group(1)}")
    return found


def split_reference(token: str) -> tuple[str, str]:
    text = str(token or "")
    if "@" not in text:
        return text, ""
    code, clause = text.split("@", 1)
    return code, clause


def infer_metadata(filename: str, sample_text: str = "") -> dict[str, Any]:
    blob = f"{filename}\n{sample_text}"
    codes = [code_from_match(m, blob) for m in CODE_RE.finditer(blob)]
    codes = [c for c in codes if c]
    standard_code = codes[0] if codes else ""
    years = [int(m.group(1)) for m in YEAR_RE.finditer(blob)]
    label_match = LABEL_RE.search(filename) or LABEL_RE.search(sample_text)
    version_label = ""
    version_year = years[0] if years else None
    if label_match:
        version_label = f"V{label_match.group(1)}"
    elif version_year:
        version_label = str(version_year)
    title = Path(filename).stem.replace("_", " ")
    doc_type = "protocol" if Path(filename).suffix.lower() in {".xlsx", ".xlsm"} else "standard"
    return {
        "doc_type": doc_type,
        "family_code": family_of(standard_code) if standard_code else "",
        "standard_code": standard_code,
        "version_label": version_label,
        "version_year": version_year,
        "title": title[:180],
        "status": "active",
        "tags": [],
    }


def parse_search_query(q: str) -> dict[str, Any]:
    text = str(q or "").strip()
    codes = [code_from_match(m, text) for m in CODE_RE.finditer(text)]
    loose = re.findall(r"\b(\d{3,6}-\d{1,3})\b", text)
    clauses = CLAUSE_RE.findall(text)
    years = [int(m.group(1)) for m in YEAR_RE.finditer(text)]
    keywords = text
    for piece in codes + loose + clauses + [str(y) for y in years]:
        keywords = keywords.replace(piece, " ")
    return {
        "raw": text,
        "codes": codes or loose,
        "clauses": clauses,
        "years": years,
        "keywords": re.sub(r"\s+", " ", keywords).strip(),
    }


def _sample_text_from_clauses(clauses: list[dict[str, Any]]) -> str:
    parts = []
    for clause in clauses[:8]:
        parts.append(str(clause.get("clause_id") or ""))
        parts.append(str(clause.get("title") or ""))
        parts.append(str(clause.get("content") or "")[:400])
    return "\n".join(parts)


def clauses_from_standard(path: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    parsed = parse_standard_document(path)
    rows = []
    for clause in parsed.get("clauses") or []:
        rows.append(
            {
                "clause_no": str(clause.get("clause_id") or ""),
                "clause_title": str(clause.get("title") or ""),
                "content": str(clause.get("content") or ""),
                "page_start": clause.get("page_start"),
                "page_end": clause.get("page_end"),
            }
        )
    return parsed, rows


def clauses_from_workbook(path: Path) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    from app.excel_parser import parse_sheet_table

    info = inspect_workbook(path)
    rows = []
    for sheet in info.get("sheets") or []:
        if sheet.get("hidden"):
            continue
        table = parse_sheet_table(path, sheet["name"], header_row=sheet.get("detected_header_row"))
        for row in table.get("rows") or []:
            cells = row.get("cells") or {}
            bits = [f"{key}: {value}" for key, value in cells.items() if str(value or "").strip()]
            if not bits:
                continue
            title = next((str(v) for v in cells.values() if str(v or "").strip()), sheet.get("name") or "")
            rows.append(
                {
                    "clause_no": f"{sheet.get('name')}:R{row.get('excel_row')}",
                    "clause_title": title[:180],
                    "content": " | ".join(bits),
                    "page_start": None,
                    "page_end": None,
                }
            )
    return {"page_count": 0, "filename": path.name}, rows


def _recompute_latest(conn, standard_code: str) -> None:
    code = normalize_code(standard_code)
    if not code:
        return
    rows = conn.execute(
        """
        SELECT id, status, version_year, version_label, created_at
          FROM library_documents
         WHERE standard_code = ?
        """,
        (code,),
    ).fetchall()
    chosen = ""
    best = None
    for row in rows:
        if (row["status"] or "") != "active":
            continue
        year = int(row["version_year"] or 0)
        label = str(row["version_label"] or "")
        key = (year, label, row["created_at"] or "", row["id"])
        if best is None or key > best:
            best = key
            chosen = row["id"]
    conn.execute("UPDATE library_documents SET is_latest = 0 WHERE standard_code = ?", (code,))
    if chosen:
        conn.execute("UPDATE library_documents SET is_latest = 1 WHERE id = ?", (chosen,))


def _insert_fts(conn, clause_id: int, doc: dict[str, Any], clause: dict[str, Any]) -> None:
    conn.execute(
        """
        INSERT INTO library_clauses_fts (
            clause_id, doc_id, standard_code, version_label, clause_no, clause_title, content
        ) VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            str(clause_id),
            doc["id"],
            fts_fold(doc.get("standard_code") or ""),
            fts_fold(doc.get("version_label") or ""),
            fts_fold(clause.get("clause_no") or ""),
            fts_fold(clause.get("clause_title") or ""),
            fts_fold(clause.get("content") or ""),
        ),
    )


def _delete_fts_for_doc(conn, doc_id: str) -> None:
    conn.execute("DELETE FROM library_clauses_fts WHERE doc_id = ?", (doc_id,))


def ingest_file(
    file_path: str | Path,
    source_filename: str | None = None,
    overrides: dict[str, Any] | None = None,
    db_path: Path | None = None,
    copy_into_library: bool = True,
) -> dict[str, Any]:
    init_db(db_path)
    src = Path(file_path)
    filename = source_filename or src.name
    ext = src.suffix.lower()
    if ext in {".pdf", ".docx"}:
        parsed, clauses = clauses_from_standard(src)
        page_count = int(parsed.get("page_count") or 0)
    elif ext in {".xlsx", ".xlsm"}:
        parsed, clauses = clauses_from_workbook(src)
        page_count = 0
    else:
        raise ValueError("知识库只接收 .pdf / .docx / .xlsx / .xlsm")
    meta = infer_metadata(filename, _sample_text_from_clauses(clauses))
    if overrides:
        for key in ("doc_type", "family_code", "standard_code", "version_label", "title", "status"):
            if overrides.get(key):
                meta[key] = str(overrides[key]).strip()
        if overrides.get("version_year") not in (None, ""):
            meta["version_year"] = int(overrides["version_year"])
        if overrides.get("tags") is not None:
            meta["tags"] = overrides["tags"]
    meta["standard_code"] = normalize_code(meta.get("standard_code") or "")
    meta["family_code"] = normalize_code(meta.get("family_code") or "") or family_of(meta["standard_code"])
    doc_id = uuid.uuid4().hex[:12]
    LIBRARY_DIR.mkdir(parents=True, exist_ok=True)
    stored = LIBRARY_DIR / f"{doc_id}{ext}"
    if copy_into_library:
        if src.resolve() != stored.resolve():
            shutil.copy2(src, stored)
    else:
        stored = src
    now = _now_iso()
    with _connect(db_path) as conn:
        conn.execute(
            """
            INSERT INTO library_documents (
                id, doc_type, family_code, standard_code, version_label, version_year,
                title, status, is_latest, file_path, file_ext, page_count, tags_json,
                supersedes_doc_id, source_filename, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?, ?, NULL, ?, ?)
            """,
            (
                doc_id,
                meta["doc_type"] if meta["doc_type"] in {"standard", "protocol"} else "standard",
                meta["family_code"],
                meta["standard_code"],
                meta["version_label"],
                meta.get("version_year"),
                meta["title"],
                meta["status"] if meta["status"] in {"active", "obsolete", "draft"} else "active",
                str(stored),
                ext.lstrip("."),
                page_count,
                json.dumps(meta.get("tags") or [], ensure_ascii=False),
                filename,
                now,
            ),
        )
        doc_row = {
            "id": doc_id,
            "standard_code": meta["standard_code"],
            "version_label": meta["version_label"],
        }
        for clause in clauses:
            refs = extract_references(
                f"{clause['clause_title']}\n{clause['content']}",
                meta["standard_code"],
            )
            cur = conn.execute(
                """
                INSERT INTO library_clauses (
                    doc_id, clause_no, clause_title, content, page_start, page_end, references_json
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    doc_id,
                    clause["clause_no"],
                    clause["clause_title"],
                    clause["content"],
                    clause["page_start"],
                    clause["page_end"],
                    json.dumps(refs, ensure_ascii=False),
                ),
            )
            _insert_fts(conn, int(cur.lastrowid), doc_row, clause)
        _recompute_latest(conn, meta["standard_code"])
    return get_document(doc_id, db_path=db_path)


def list_documents(db_path: Path | None = None) -> list[dict[str, Any]]:
    init_db(db_path)
    with _connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT d.*,
                   (SELECT COUNT(*) FROM library_clauses c WHERE c.doc_id = d.id) AS clause_count
              FROM library_documents d
             ORDER BY d.family_code, d.standard_code, d.version_year DESC, d.created_at DESC
            """
        ).fetchall()
    return [_doc_dict(row) for row in rows]


def get_document(doc_id: str, db_path: Path | None = None) -> dict[str, Any]:
    with _connect(db_path) as conn:
        row = conn.execute("SELECT * FROM library_documents WHERE id = ?", (doc_id,)).fetchone()
        if row is None:
            raise KeyError(doc_id)
        count = conn.execute("SELECT COUNT(*) AS n FROM library_clauses WHERE doc_id = ?", (doc_id,)).fetchone()["n"]
    data = _doc_dict(row)
    data["clause_count"] = count
    return data


def _doc_dict(row) -> dict[str, Any]:
    return {
        "id": row["id"],
        "doc_type": row["doc_type"],
        "family_code": row["family_code"],
        "standard_code": row["standard_code"],
        "version_label": row["version_label"],
        "version_year": row["version_year"],
        "title": row["title"],
        "status": row["status"],
        "is_latest": bool(row["is_latest"]),
        "file_path": row["file_path"],
        "file_ext": row["file_ext"],
        "page_count": row["page_count"],
        "tags": json.loads(row["tags_json"] or "[]"),
        "supersedes_doc_id": row["supersedes_doc_id"],
        "source_filename": row["source_filename"],
        "created_at": row["created_at"],
        "clause_count": row["clause_count"] if "clause_count" in row.keys() else None,
    }


def update_document(doc_id: str, fields: dict[str, Any], db_path: Path | None = None) -> dict[str, Any]:
    current = get_document(doc_id, db_path=db_path)
    old_code = current["standard_code"]
    allowed = ("doc_type", "family_code", "standard_code", "version_label", "title", "status")
    updates = {}
    for key in allowed:
        if key in fields and fields[key] is not None:
            updates[key] = str(fields[key]).strip()
    if "version_year" in fields:
        updates["version_year"] = int(fields["version_year"]) if fields["version_year"] not in (None, "") else None
    if "standard_code" in updates:
        updates["standard_code"] = normalize_code(updates["standard_code"])
        if "family_code" not in updates:
            updates["family_code"] = family_of(updates["standard_code"])
    if "tags" in fields and fields["tags"] is not None:
        updates["tags_json"] = json.dumps(fields["tags"], ensure_ascii=False)
    if not updates:
        return current
    assignments = ", ".join(f"{key} = ?" for key in updates)
    with _connect(db_path) as conn:
        conn.execute(
            f"UPDATE library_documents SET {assignments} WHERE id = ?",
            (*updates.values(), doc_id),
        )
        doc = conn.execute("SELECT * FROM library_documents WHERE id = ?", (doc_id,)).fetchone()
        clauses = conn.execute("SELECT * FROM library_clauses WHERE doc_id = ?", (doc_id,)).fetchall()
        _delete_fts_for_doc(conn, doc_id)
        doc_row = {"id": doc_id, "standard_code": doc["standard_code"], "version_label": doc["version_label"]}
        for clause in clauses:
            _insert_fts(
                conn,
                clause["id"],
                doc_row,
                {
                    "clause_no": clause["clause_no"],
                    "clause_title": clause["clause_title"],
                    "content": clause["content"],
                },
            )
        _recompute_latest(conn, old_code)
        _recompute_latest(conn, doc["standard_code"])
    return get_document(doc_id, db_path=db_path)


def set_latest(doc_id: str, db_path: Path | None = None) -> dict[str, Any]:
    doc = get_document(doc_id, db_path=db_path)
    with _connect(db_path) as conn:
        conn.execute(
            "UPDATE library_documents SET is_latest = 0 WHERE standard_code = ?",
            (doc["standard_code"],),
        )
        conn.execute("UPDATE library_documents SET is_latest = 1 WHERE id = ?", (doc_id,))
    return get_document(doc_id, db_path=db_path)


def delete_document(doc_id: str, db_path: Path | None = None) -> None:
    doc = get_document(doc_id, db_path=db_path)
    with _connect(db_path) as conn:
        _delete_fts_for_doc(conn, doc_id)
        conn.execute("DELETE FROM library_documents WHERE id = ?", (doc_id,))
        _recompute_latest(conn, doc["standard_code"])
    path = Path(doc["file_path"])
    library_root = LIBRARY_DIR.resolve()
    try:
        if path.is_file() and path.resolve().parent == library_root:
            path.unlink()
    except Exception:
        pass


def _snippet(content: str, needles: list[str]) -> str:
    text = str(content or "")
    lower = text.lower()
    idx = -1
    hit = ""
    for needle in needles:
        if not needle:
            continue
        found = lower.find(needle.lower())
        if found >= 0 and (idx < 0 or found < idx):
            idx = found
            hit = needle
    if idx < 0:
        return text[:180]
    start = max(0, idx - 40)
    end = min(len(text), idx + len(hit) + 80)
    chunk = text[start:end]
    if hit:
        chunk = re.sub(re.escape(hit), lambda m: f"[[{m.group(0)}]]", chunk, count=1, flags=re.IGNORECASE)
    prefix = "…" if start else ""
    suffix = "…" if end < len(text) else ""
    return prefix + chunk + suffix


def _clause_prefix_ok(clause_no: str, wanted: str) -> bool:
    left = str(clause_no or "").strip()
    right = str(wanted or "").strip()
    if not right:
        return True
    tail = left.split(":")[-1]
    return left == right or left.startswith(right + ".") or tail == right or tail.startswith(right + ".")


def search_library(
    q: str,
    latest_only: bool = True,
    family: str = "",
    db_path: Path | None = None,
    limit: int = 30,
) -> list[dict[str, Any]]:
    init_db(db_path)
    parsed = parse_search_query(q)
    if not parsed["raw"]:
        return []
    where = ["1 = 1"]
    args: list[Any] = []
    if latest_only:
        where.append("d.is_latest = 1")
    if family:
        where.append("d.family_code = ?")
        args.append(normalize_code(family))
    code_sql = ""
    if parsed["codes"]:
        likes = []
        for code in parsed["codes"]:
            likes.append("(d.standard_code LIKE ? OR d.family_code LIKE ?)")
            args.extend([f"%{code}%", f"%{code}%"])
        code_sql = " AND (" + " OR ".join(likes) + ")"
    hits: dict[int, dict[str, Any]] = {}
    with _connect(db_path) as conn:
        if parsed["clauses"] or parsed["codes"]:
            rows = conn.execute(
                f"""
                SELECT c.*, d.standard_code, d.version_label, d.version_year, d.status,
                       d.is_latest, d.family_code, d.title AS doc_title, d.file_ext, d.doc_type
                  FROM library_clauses c
                  JOIN library_documents d ON d.id = c.doc_id
                 WHERE {' AND '.join(where)} {code_sql}
                """,
                args,
            ).fetchall()
            for row in rows:
                if parsed["clauses"] and not any(_clause_prefix_ok(row["clause_no"], cno) for cno in parsed["clauses"]):
                    continue
                hits[row["id"]] = _hit(row, parsed)
        match = fts_match_query(parsed["keywords"] or ("" if parsed["clauses"] else parsed["raw"]))
        if match and (parsed["keywords"] or not parsed["clauses"]):
            fts_args = list(args)
            try:
                fts_rows = conn.execute(
                    f"""
                    SELECT c.*, d.standard_code, d.version_label, d.version_year, d.status,
                           d.is_latest, d.family_code, d.title AS doc_title, d.file_ext, d.doc_type
                      FROM library_clauses_fts f
                      JOIN library_clauses c ON c.id = CAST(f.clause_id AS INTEGER)
                      JOIN library_documents d ON d.id = c.doc_id
                     WHERE library_clauses_fts MATCH ?
                       AND {' AND '.join(where)} {code_sql}
                     LIMIT ?
                    """,
                    [match, *fts_args, limit],
                ).fetchall()
            except Exception:
                fts_rows = []
            for row in fts_rows:
                hits.setdefault(row["id"], _hit(row, parsed))
    ordered = list(hits.values())
    ordered.sort(key=lambda item: (not item["exact_clause"], item["standard_code"], item["clause_no"]))
    return ordered[:limit]


def _hit(row, parsed: dict[str, Any]) -> dict[str, Any]:
    exact = bool(parsed["clauses"]) and any(_clause_prefix_ok(row["clause_no"], cno) for cno in parsed["clauses"])
    needles = parsed["clauses"] + parsed["codes"] + [parsed["keywords"]]
    return {
        "clause_id": row["id"],
        "doc_id": row["doc_id"],
        "doc_type": row["doc_type"],
        "family_code": row["family_code"],
        "standard_code": row["standard_code"],
        "version_label": row["version_label"],
        "version_year": row["version_year"],
        "status": row["status"],
        "is_latest": bool(row["is_latest"]),
        "file_ext": row["file_ext"],
        "doc_title": row["doc_title"],
        "clause_no": row["clause_no"],
        "clause_title": row["clause_title"],
        "content": row["content"],
        "page_start": row["page_start"],
        "page_end": row["page_end"],
        "references": json.loads(row["references_json"] or "[]"),
        "snippet": _snippet(row["content"], [n for n in needles if n]),
        "exact_clause": exact,
        "citation": _citation(row),
    }


def _citation(row) -> str:
    year = row["version_label"] or (str(row["version_year"]) if row["version_year"] else "")
    code = row["standard_code"] or row["doc_title"] or "文档"
    label = f"{code}:{year}" if year and year not in code else code
    page = row["page_start"] or row["page_end"]
    page_bit = f"P.{page}" if page else "无页码"
    return f"{label} · {row['clause_no']} · {page_bit}"


def _title_sim(a: str, b: str) -> float:
    return SequenceMatcher(None, (a or "").lower(), (b or "").lower()).ratio()


def retrieve_for_question(question: str, db_path: Path | None = None) -> dict[str, Any]:
    parsed = parse_search_query(question)
    years = parsed["years"]
    latest_only = not years
    hits = search_library(
        question,
        latest_only=latest_only,
        db_path=db_path,
        limit=40,
    )
    if years:
        hits = [
            hit for hit in hits
            if int(hit.get("version_year") or 0) in years or any(str(y) in str(hit.get("version_label") or "") for y in years)
        ]
        if parsed["clauses"] and len({hit["doc_id"] for hit in hits}) >= 1:
            hits = _fill_shifted_clauses(hits, parsed, years, db_path)
    obsolete = [hit for hit in hits if hit.get("status") == "obsolete"]
    return {
        "intent": parsed,
        "latest_only": latest_only,
        "hits": hits[:12],
        "used_obsolete": bool(obsolete),
    }


def _fill_shifted_clauses(hits, parsed, years, db_path) -> list[dict[str, Any]]:
    """If a requested version has no same-number clause, recall by the sibling title."""
    if not hits or not parsed["clauses"]:
        return hits
    titles = [hit["clause_title"] for hit in hits if hit.get("clause_title")]
    if not titles:
        return hits
    extra_query = " ".join(titles[:2])
    more = search_library(extra_query, latest_only=False, db_path=db_path, limit=20)
    seen = {hit["clause_id"] for hit in hits}
    for hit in more:
        if hit["clause_id"] in seen:
            continue
        if years and int(hit.get("version_year") or 0) not in years and not any(str(y) in str(hit.get("version_label") or "") for y in years):
            continue
        if max(_title_sim(hit["clause_title"], title) for title in titles) < 0.45:
            continue
        if any(_clause_prefix_ok(hit["clause_no"], cno) for cno in parsed["clauses"]):
            continue
        hits.append(hit)
        seen.add(hit["clause_id"])
    return hits


def reextract_references(doc_id: str, db_path: Path | None = None) -> int:
    """Recompute references_json from stored clause text after parser rules change."""
    doc = get_document(doc_id, db_path=db_path)
    updated = 0
    with _connect(db_path) as conn:
        rows = conn.execute(
            "SELECT id, clause_title, content FROM library_clauses WHERE doc_id = ?",
            (doc_id,),
        ).fetchall()
        for row in rows:
            refs = extract_references(f"{row['clause_title']}\n{row['content']}", doc["standard_code"])
            conn.execute(
                "UPDATE library_clauses SET references_json = ? WHERE id = ?",
                (json.dumps(refs, ensure_ascii=False), row["id"]),
            )
            updated += 1
    return updated


def _known_codes(conn) -> set[str]:
    rows = conn.execute("SELECT DISTINCT standard_code FROM library_documents").fetchall()
    return {normalize_code(row["standard_code"]) for row in rows if row["standard_code"]}


def _latest_doc_id(conn, standard_code: str, years: list[int] | None = None) -> str:
    code = normalize_code(standard_code)
    if years:
        row = conn.execute(
            """
            SELECT id FROM library_documents
             WHERE standard_code = ? AND version_year IN ({})
             ORDER BY is_latest DESC, version_year DESC
             LIMIT 1
            """.format(",".join("?" for _ in years)),
            (code, *years),
        ).fetchone()
        return row["id"] if row else ""
    row = conn.execute(
        """
        SELECT id FROM library_documents
         WHERE standard_code = ? AND is_latest = 1
         LIMIT 1
        """,
        (code,),
    ).fetchone()
    return row["id"] if row else ""


def _hit_from_id(conn, clause_id: int) -> dict[str, Any] | None:
    row = conn.execute(
        """
        SELECT c.*, d.standard_code, d.version_label, d.version_year, d.status,
               d.is_latest, d.family_code, d.title AS doc_title, d.file_ext, d.doc_type
          FROM library_clauses c
          JOIN library_documents d ON d.id = c.doc_id
         WHERE c.id = ?
        """,
        (clause_id,),
    ).fetchone()
    if row is None:
        return None
    return _hit(row, {"clauses": [], "codes": [], "keywords": ""})


def penetrate_question(question: str, db_path: Path | None = None, char_budget: int = 10000) -> dict[str, Any]:
    """Two-hop lookup. Hop 2 reads only is_latest targets unless the question names a year."""
    bundle = retrieve_for_question(question, db_path=db_path)
    parsed = bundle["intent"]
    hops = list(bundle["hits"])
    seen = {hit["clause_id"] for hit in hops}
    missing: list[str] = []
    used = sum(len(hit.get("content") or "") for hit in hops)
    with _connect(db_path) as conn:
        known = _known_codes(conn)
        for hit in list(hops):
            if used >= char_budget:
                break
            stored = hit.get("references") or []
            live = extract_references(f"{hit.get('clause_title')}\n{hit.get('content')}", hit.get("standard_code") or "")
            tokens = []
            for item in list(stored) + live:
                if isinstance(item, str):
                    tokens.append(item)
            for token in tokens:
                code, clause = split_reference(token)
                if not code or code == hit.get("standard_code"):
                    if clause:
                        code = hit.get("standard_code") or ""
                    else:
                        continue
                if code not in known:
                    if code not in missing and not code.startswith(hit.get("standard_code") or "___"):
                        missing.append(code)
                    continue
                doc_id = _latest_doc_id(conn, code, parsed["years"] or None)
                if not doc_id:
                    if code not in missing:
                        missing.append(code)
                    continue
                rows = conn.execute(
                    """
                    SELECT id, clause_no, clause_title, content
                      FROM library_clauses
                     WHERE doc_id = ?
                    """,
                    (doc_id,),
                ).fetchall()
                chosen = []
                if clause:
                    chosen = [row for row in rows if _clause_prefix_ok(row["clause_no"], clause)]
                if not chosen and parsed["keywords"]:
                    words = [w.lower() for w in parsed["keywords"].split() if len(w) > 1]
                    chosen = [
                        row for row in rows
                        if any(word in f"{row['clause_title']} {row['content']}".lower() for word in words)
                    ][:2]
                for row in chosen[:3]:
                    if row["id"] in seen or used >= char_budget:
                        continue
                    extra = _hit_from_id(conn, row["id"])
                    if extra is None:
                        continue
                    extra["hop"] = 2
                    hops.append(extra)
                    seen.add(row["id"])
                    used += len(extra.get("content") or "")
        family_codes = {family_of(hit.get("standard_code") or "") for hit in hops if hit.get("standard_code")}
        for family in family_codes:
            term_code = f"{family}-1" if family and not family.endswith("-1") else ""
            if not term_code or term_code not in known:
                continue
            doc_id = _latest_doc_id(conn, term_code, None)
            if not doc_id:
                continue
            row = conn.execute(
                """
                SELECT id, content FROM library_clauses
                 WHERE doc_id = ? AND (clause_no = '3' OR clause_no LIKE '3.%')
                 ORDER BY id LIMIT 1
                """,
                (doc_id,),
            ).fetchone()
            if row and row["id"] not in seen and used < char_budget:
                extra = _hit_from_id(conn, row["id"])
                if extra:
                    extra["hop"] = 2
                    extra["role"] = "terms"
                    hops.append(extra)
                    seen.add(row["id"])
                    used += len(row["content"] or "")
    for hit in hops:
        hit.setdefault("hop", 1)
        hit.setdefault("role", "requirement" if hit["hop"] == 1 else "method")
    return {
        "intent": parsed,
        "latest_only": bundle["latest_only"],
        "hits": hops,
        "missing_standards": missing,
        "used_obsolete": any(hit.get("status") == "obsolete" for hit in hops),
    }


def build_aggregate_card(penetration: dict[str, Any]) -> dict[str, Any]:
    hits = penetration.get("hits") or []
    requirement = next((hit for hit in hits if hit.get("hop", 1) == 1), None)
    method = next((hit for hit in hits if hit.get("role") == "method" and hit is not requirement), None)
    terms = next((hit for hit in hits if hit.get("role") == "terms"), None)

    def block(hit):
        if not hit:
            return None
        return {
            "text": (hit.get("content") or "")[:1200],
            "title": hit.get("clause_title") or "",
            "citation": hit.get("citation") or "",
            "doc_id": hit.get("doc_id") or "",
            "page": hit.get("page_start"),
            "file_ext": hit.get("file_ext") or "",
            "standard_code": hit.get("standard_code") or "",
            "version_label": hit.get("version_label") or "",
        }

    return {
        "requirement": block(requirement),
        "method": block(method),
        "terms": block(terms),
    }


def parse_aggregate_card(text: str) -> dict[str, Any]:
    """Accept a model JSON card. Missing or broken JSON becomes empty blocks, not an exception."""
    from app.llm import parse_json_object

    empty = {"text": "", "citation": ""}
    try:
        data = parse_json_object(text)
    except Exception:
        return {"ok": False, "requirement": dict(empty), "method": dict(empty), "terms": dict(empty)}

    def block(key: str) -> dict[str, str]:
        raw = data.get(key) or {}
        if isinstance(raw, str):
            raw = {"text": raw, "citation": ""}
        if not isinstance(raw, dict):
            raw = {}
        return {"text": str(raw.get("text") or ""), "citation": str(raw.get("citation") or "")}

    return {
        "ok": True,
        "requirement": block("requirement"),
        "method": block("method"),
        "terms": block("terms"),
    }


def _numbers(text: str) -> list[float]:
    cleaned = CODE_RE.sub(" ", text or "")
    forces = re.findall(r"\b(\d+(?:\.\d+)?)\s*N\b", cleaned, flags=re.IGNORECASE)
    if forces:
        return [float(item) for item in forces]
    return [float(item) for item in re.findall(r"\b(\d+(?:\.\d+)?)\b", cleaned)]


def compare_documents(doc_ids: list[str], query: str, db_path: Path | None = None) -> dict[str, Any]:
    if not 2 <= len(doc_ids) <= 4:
        raise ValueError("请选择 2 到 4 份标准或协议")
    columns = []
    missing_by_doc: dict[str, list[str]] = {}
    cells_clause = {}
    cells_text = {}
    forces: dict[str, float] = {}
    for doc_id in doc_ids:
        doc = get_document(doc_id, db_path=db_path)
        columns.append(
            {
                "doc_id": doc_id,
                "standard_code": doc["standard_code"],
                "version_label": doc["version_label"],
                "is_latest": doc["is_latest"],
                "title": doc["title"],
            }
        )
        scoped = [
            hit for hit in search_library(query, latest_only=False, db_path=db_path, limit=20)
            if hit["doc_id"] == doc_id
        ]
        penetration = penetrate_question(f"{doc['standard_code']} {query}", db_path=db_path)
        own_hits = [hit for hit in penetration["hits"] if hit["doc_id"] == doc_id] or scoped
        missing_by_doc[doc_id] = [
            code for code in penetration["missing_standards"] if code != doc["standard_code"]
        ]
        top = own_hits[0] if own_hits else None
        cells_clause[doc_id] = top["citation"] if top else "未检索到"
        cells_text[doc_id] = (top["content"] if top else "")[:400]
        nums = _numbers(top["content"] if top else "")
        if nums:
            forces[doc_id] = max(nums)
    worst_id = max(forces, key=forces.get) if forces else ""
    worst = None
    if worst_id:
        label = next(col["standard_code"] for col in columns if col["doc_id"] == worst_id)
        worst = {
            "doc_id": worst_id,
            "standard_code": label,
            "value": forces[worst_id],
            "reason": f"{label} 的数值 {forces[worst_id]:g} 在本次命中条款中最高，先按更严的一侧安排测试。",
        }
    return {
        "query": query,
        "columns": columns,
        "rows": [
            {"dimension": "命中条款", "cells": cells_clause},
            {"dimension": "要求摘录", "cells": cells_text},
        ],
        "missing_by_doc": missing_by_doc,
        "worst_case": worst,
    }


def list_clauses(doc_id: str, db_path: Path | None = None) -> list[dict[str, Any]]:
    with _connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT id, doc_id, clause_no, clause_title, content, page_start, page_end, references_json
              FROM library_clauses
             WHERE doc_id = ?
             ORDER BY id
            """,
            (doc_id,),
        ).fetchall()
    return [
        {
            "id": row["id"],
            "doc_id": row["doc_id"],
            "clause_no": row["clause_no"],
            "clause_title": row["clause_title"],
            "content": row["content"],
            "page_start": row["page_start"],
            "page_end": row["page_end"],
            "references": json.loads(row["references_json"] or "[]"),
        }
        for row in rows
    ]
