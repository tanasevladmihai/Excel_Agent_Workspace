"""Local hybrid search (SQLite FTS5 + structural metadata) and batch intake."""

from __future__ import annotations

import json
import re
import unicodedata
import uuid
from collections.abc import Sequence
from dataclasses import asdict, dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from .catalog import connect
from .config import Workspace
from .ingest import import_files

_TOKEN_RE = re.compile(r"[^\W_]+", re.UNICODE)


@dataclass(frozen=True)
class SearchHit:
    source_id: str
    file_name: str
    sheet: str
    column_name: str
    inferred_type: str
    score: float
    match_reason: str
    is_unique: bool
    has_leading_zeros: bool
    null_count: int
    non_null_count: int
    distinct_count: int
    sample_values: list[str]
    min_value: str | None = None
    max_value: str | None = None


def _fold_text(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", value.lower())
    return "".join(ch for ch in decomposed if not unicodedata.combining(ch))


def _query_tokens(query: str) -> list[str]:
    folded = _fold_text(query)
    return [tok for tok in _TOKEN_RE.findall(folded) if tok]


def _build_fts_query(tokens: list[str]) -> str:
    if not tokens:
        return ""
    return " OR ".join(f'"{tok}"*' for tok in tokens)


def search_catalog(
    query: str,
    *,
    ws: Workspace | None = None,
    source_id: str | None = None,
    sheet: str | None = None,
    data_type: str | None = None,
    top_k: int = 20,
) -> list[SearchHit]:
    """Run local hybrid search (FTS5 BM25 + structural metadata match) over cataloged sheets."""
    ws = ws or Workspace.at()
    tokens = _query_tokens(query)
    if not tokens or top_k <= 0:
        return []
    folded_query = _fold_text(query).strip()
    fts_expr = _build_fts_query(tokens)

    filters: list[str] = []
    params: list[Any] = []
    if source_id:
        filters.append("cp.source_id = ?")
        params.append(source_id)
    if sheet:
        filters.append("cp.sheet = ?")
        params.append(sheet)
    if data_type:
        filters.append("cp.inferred_type = ?")
        params.append(data_type)
    where_clause = f"WHERE {' AND '.join(filters)}" if filters else ""

    fts_scores: dict[tuple[str, str, str], float] = {}
    with connect(ws, write=False) as db:
        fts_filters = ["catalog_fts MATCH ?"]
        fts_params: list[Any] = [fts_expr]
        if source_id:
            fts_filters.append("source_id = ?")
            fts_params.append(source_id)
        if sheet:
            fts_filters.append("sheet = ?")
            fts_params.append(sheet)
        if data_type:
            fts_filters.append("inferred_type = ?")
            fts_params.append(data_type)
        # bm25() in SQLite returns lower (more negative) values for stronger matches.
        fts_rows = db.execute(
            f"""SELECT source_id, sheet, column_name,
                       bm25(catalog_fts, 0.0, 2.0, 5.0, 1.5, 1.0, 3.0) AS rank
                FROM catalog_fts
                WHERE {' AND '.join(fts_filters)}
                ORDER BY rank
                LIMIT ?""",
            (*fts_params, max(top_k * 4, 50)),
        ).fetchall()
        for row in fts_rows:
            key = (row["source_id"], row["sheet"], row["column_name"])
            # Convert negative BM25 rank to positive relevance in (0, 1].
            raw_rank = abs(float(row["rank"]))
            fts_scores[key] = raw_rank / (1.0 + raw_rank)

        profile_rows = db.execute(
            f"""SELECT cp.*, s.original_name AS file_name
                FROM column_profiles cp
                JOIN sources s ON s.id = cp.source_id
                {where_clause}""",
            params,
        ).fetchall()

    hits: list[SearchHit] = []
    for row in profile_rows:
        key = (row["source_id"], row["sheet"], row["column_name"])
        samples = json.loads(row["sample_values_json"])
        col_folded = _fold_text(row["column_name"])
        sheet_folded = _fold_text(row["sheet"])
        file_folded = _fold_text(row["file_name"])
        samples_folded = _fold_text(" ".join(str(v) for v in samples))

        structural = 0.0
        reasons: list[str] = []
        if col_folded == folded_query:
            structural += 1.0
            reasons.append("exact_column")
        elif folded_query in col_folded:
            structural += 0.75
            reasons.append("column_substring")
        else:
            col_token_hits = sum(1 for tok in tokens if tok in col_folded)
            if col_token_hits:
                structural += 0.6 * (col_token_hits / len(tokens))
                reasons.append("column_tokens")

        if any(folded_query == _fold_text(str(s)) for s in samples):
            structural += 0.65
            reasons.append("exact_sample")
        elif folded_query in samples_folded:
            structural += 0.4
            reasons.append("sample_substring")
        else:
            sample_tok_hits = sum(1 for tok in tokens if tok in samples_folded)
            if sample_tok_hits:
                structural += 0.3 * (sample_tok_hits / len(tokens))
                reasons.append("sample_tokens")

        if folded_query in sheet_folded or any(tok in sheet_folded for tok in tokens):
            sheet_tok_hits = sum(1 for tok in tokens if tok in sheet_folded)
            structural += 0.35 * (sheet_tok_hits / len(tokens))
            reasons.append("sheet_match")

        if folded_query in file_folded or any(tok in file_folded for tok in tokens):
            file_tok_hits = sum(1 for tok in tokens if tok in file_folded)
            structural += 0.2 * (file_tok_hits / len(tokens))
            reasons.append("file_match")

        fts_score = fts_scores.get(key, 0.0)
        if fts_score > 0.0:
            reasons.append("fts_bm25")

        if structural == 0.0 and fts_score == 0.0:
            continue

        combined = round(min(1.0, structural) * 0.65 + fts_score * 0.35, 4)
        hits.append(
            SearchHit(
                source_id=row["source_id"],
                file_name=row["file_name"],
                sheet=row["sheet"],
                column_name=row["column_name"],
                inferred_type=row["inferred_type"],
                score=combined,
                match_reason="+".join(reasons),
                is_unique=bool(row["is_unique"]),
                has_leading_zeros=bool(row["has_leading_zeros"]),
                null_count=int(row["null_count"]),
                non_null_count=int(row["non_null_count"]),
                distinct_count=int(row["distinct_count"]),
                sample_values=samples,
                min_value=row["min_value"],
                max_value=row["max_value"],
            )
        )

    hits.sort(key=lambda h: (-h.score, h.file_name, h.sheet, h.column_name))
    return hits[:top_k]


def get_source_summary(source_id: str, *, ws: Workspace | None = None) -> dict[str, Any]:
    """Return compact structured metadata and column profiles for an imported source."""
    ws = ws or Workspace.at()
    with connect(ws, write=False) as db:
        source = db.execute("SELECT * FROM sources WHERE id=?", (source_id,)).fetchone()
        if source is None:
            raise ValueError(f"Source not found in catalog: {source_id}")
        sheet_rows = db.execute(
            "SELECT * FROM sheets WHERE source_id=? ORDER BY rowid", (source_id,)
        ).fetchall()
        col_rows = db.execute(
            "SELECT * FROM column_profiles WHERE source_id=? ORDER BY rowid", (source_id,)
        ).fetchall()

    cols_by_sheet: dict[str, list[dict[str, Any]]] = {}
    for col in col_rows:
        cols_by_sheet.setdefault(col["sheet"], []).append(
            {
                "name": col["column_name"],
                "type": col["inferred_type"],
                "non_null": col["non_null_count"],
                "nulls": col["null_count"],
                "distinct": col["distinct_count"],
                "is_unique": bool(col["is_unique"]),
                "has_leading_zeros": bool(col["has_leading_zeros"]),
                "samples": json.loads(col["sample_values_json"]),
                "min": col["min_value"],
                "max": col["max_value"],
            }
        )

    sheets_out = []
    for sh in sheet_rows:
        col_profiles = cols_by_sheet.get(sh["name"], [])
        candidate_keys = [c["name"] for c in col_profiles if c["is_unique"]]
        leading_zero_cols = [c["name"] for c in col_profiles if c["has_leading_zeros"]]
        sheets_out.append(
            {
                "sheet": sh["name"],
                "row_count": sh["row_count"],
                "columns": json.loads(sh["columns_json"]),
                "warnings": json.loads(sh["warnings_json"]),
                "candidate_keys": candidate_keys,
                "leading_zero_columns": leading_zero_cols,
                "column_profiles": col_profiles,
            }
        )

    return {
        "source_id": source["id"],
        "file_name": source["original_name"],
        "path": str(ws.root / source["path"]),
        "format": source["format"],
        "size_bytes": source["size"],
        "sha256": source["sha256"],
        "encoding": source["encoding"],
        "delimiter": source["delimiter"],
        "sheets": sheets_out,
    }


def batch_intake(
    paths: Sequence[str | Path],
    *,
    ws: Workspace | None = None,
    max_workers: int = 4,
    encoding: str | None = None,
    delimiter: str | None = None,
) -> list[dict[str, Any]]:
    """Import and deep-profile multiple files in parallel, returning compact summaries."""
    ws = ws or Workspace.at()
    records = import_files(
        paths, ws=ws, max_workers=max_workers, encoding=encoding, delimiter=delimiter
    )
    return [get_source_summary(rec.id, ws=ws) for rec in records]


def init_run_workspace(
    name: str = "task",
    *,
    ws: Workspace | None = None,
) -> dict[str, Any]:
    """Create an isolated run directory under work/<run_id>/ for multi-agent handoffs."""
    ws = ws or Workspace.at()
    clean = "".join(c if c.isalnum() or c in "-_" else "_" for c in name).strip("_")[:40] or "task"
    stamp = datetime.now(UTC).strftime("%Y%m%dT%H%M%SZ")
    run_id = f"{stamp}_{clean}_{uuid.uuid4().hex[:6]}"
    run_dir = ws.root / "work" / run_id
    profiles_dir = run_dir / "profiles"
    scripts_dir = run_dir / "scripts"
    profiles_dir.mkdir(parents=True, exist_ok=True)
    scripts_dir.mkdir(parents=True, exist_ok=True)
    plan_path = run_dir / "plan.json"
    verification_path = run_dir / "verification.json"
    plan_template = {
        "run_id": run_id,
        "created_at": datetime.now(UTC).isoformat(),
        "goal": "",
        "sources": [],
        "filters": [],
        "column_mapping": {},
        "text_columns": [],
        "output": {
            "name": clean,
            "sheets": [],
            "style": {},
            "include_audit_sheet": True,
        },
        "invariants": {
            "expected_totals": {},
            "unique_keys": [],
            "required_columns": [],
        },
        "ambiguities": [],
    }
    plan_path.write_text(json.dumps(plan_template, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "run_id": run_id,
        "run_dir": str(run_dir),
        "profiles_dir": str(profiles_dir),
        "scripts_dir": str(scripts_dir),
        "plan_path": str(plan_path),
        "verification_path": str(verification_path),
    }


def search_hits_as_dicts(hits: Sequence[SearchHit]) -> list[dict[str, Any]]:
    return [asdict(hit) for hit in hits]
