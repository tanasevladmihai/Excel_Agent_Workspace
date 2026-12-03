---
name: spreadsheet-pipeline
description: Adaptive multi-agent pipeline for fast, accurate Excel and CSV centralization, filtering, rationalization, structured multi-sheet reporting, and independent verification in Antigravity and ChatGPT Codex.
---

# Spreadsheet Multi-Agent Pipeline

Use this skill whenever a task involves **centralizing multiple Excel/CSV files**, processing **large `.xlsx` workbooks**, **filtering and rationalizing columns/rows**, producing a **structured/formatted multi-sheet report**, or creating a **reusable tool in `agent_tools/`**.

## 1. Adaptive Routing Decision

Choose the lightest path that guarantees accuracy:

- **Fast-Path (1 agent, no subagents)**:
  - Single small input file, clear rules, straightforward filter/aggregation/export.
  - Still use `uv run sheets batch-intake <file> --json` and `write_report()` / `write_table()` + `verify_output()`.
- **Multi-Agent Pipeline (4 roles)**:
  - ≥2 input files, OR multi-sheet/large `.xlsx`, OR user asks to rationalize/select relevant fields & build a structured report, OR task requires a new reusable tool in `agent_tools/` + tests.

---

## 2. Pipeline Stages & Roles

### Stage 0 — Run Isolation & Level-1 Parallel Python Intake (Coordinator)
When the `spreadsheet-workspace` MCP server (`sheets-mcp`) is connected, prefer calling its `init_run_workspace`, `batch_intake`, `search_catalog`, `query_table`, and `verify_report` MCP tools directly (falling back seamlessly to the CLI commands below when MCP is not attached).

Run both steps first so every file is imported, deep-profiled (`calamine`), and indexed in SQLite FTS5 in **one single turn**:

```powershell
uv run sheets run-init --name <short_slug> --json
uv run python agent_tools/batch_intake.py <file1> <file2> ... --run-dir <run_dir> --json
```

Use `uv run sheets search "<termen>" --json` whenever you need to locate columns, sheets, or sample values across workbooks (diacritic-insensitive).

### Stage 1 — Parallel Data Scouts (Fast Model, Read-Only)
When inputs have multiple sheets, messy schemas, or ambiguous fields, spawn **one Data Scout per input file (in parallel)** on a fast model:
- **Inputs given to each Scout**: its `work/<run_id>/profiles/<source_id>.json` path, the `source_id`, and the user's goal.
- **Scout responsibilities**:
  - Identify relevant sheets vs. noise/archive sheets.
  - Recommend columns to keep vs. drop (with concise reasoning).
  - Flag join keys, leading-zero `text_columns`, duplicate keys, nulls, mixed types/dates, and unsafe OOXML warnings.
  - Return a **compact JSON brief** (never paste raw spreadsheet tables into chat!).

### Stage 2 — Coordinator Synthesis & Ambiguity Gate
The Coordinator merges the Scout briefs and evaluates ambiguity:
- **Clear rules**: write `work/<run_id>/plan.json` directly and proceed to Stage 3 without interrupting the user.
- **Real business ambiguity** (e.g., conflicting join keys, unclear inclusion/exclusion rule, ambiguous metric definition): pause **once** and present a short Romanian mapping table + 1 concise question before writing `plan.json` and launching Builder.

`work/<run_id>/plan.json` MUST record:
- `sources` (`source_id`, selected `sheet`, `text_columns`)
- `filters` (exact column, operator, value, rationale)
- `column_mapping` (source → target names, excluded columns)
- `output` (`name`, target `sheets`, `style`, `sheet_styles`, `include_audit_sheet`)
- `invariants` (`required_columns`, `unique_keys`, `expected_totals`)

### Stage 3 — Builder (+ Optional Parallel Test Worker)
Spawn the **Builder** with `work/<run_id>/plan.json`:
- Writes a deterministic script in `work/<run_id>/scripts/run.py` (or a new reusable tool in `agent_tools/<tool>.py` when requested/reusable).
- Reads inputs via `read_table(..., text_columns=...)` (uses `calamine` automatically).
- Publishes structured multi-sheet Excel outputs via `write_report(...)` with:
  - Executive defaults OR user-dictated `style` / `sheet_styles` (see Section 3 below).
  - `audit={...}` dictionary documenting filters, excluded columns, and rationalization decisions.
  - `expected_totals`, `unique_keys`, and `text_columns` passed directly to `write_report(...)`.
- If creating a new tool in `agent_tools/`, a **Test Worker** may run in parallel to author synthetic tests in `tests/agent_tools/test_<tool>.py` against the CLI contract in `plan.json`.
- **Single-writer rule**: only the Coordinator updates shared index files such as `agent_tools/README.md`.

### Stage 4 — Independent Verifier (Clean Context, Read-Only)
Spawn a **fresh, read-only Verifier** subagent (never the Builder!) with ONLY:
1. Original user request (verbatim).
2. `work/<run_id>/plan.json`.
3. Published `output_id` and output path.

The Verifier runs:
```powershell
uv run python agent_tools/verify_report.py <output_id> --plan work/<run_id>/plan.json --write-report work/<run_id>/verification.json --json
```
And independently cross-checks source totals/row counts against filtered output totals and formatting requirements.
- On **PASS**: Coordinator delivers the final Romanian response with clickable file link, key counts, totals, and rationalization summary.
- On **FAIL**: Coordinator sends the structured defect list back to Builder (max 2 fix iterations), then re-runs Verifier.

---

## 3. Translating User-Dictated Formatting to `write_report()`

When the user specifies formatting in Romanian, map their instructions into `style` (workbook-wide) and `sheet_styles[sheet_name]` (per-sheet):

| Cerință utilizator (exemple) | Cheie în `style` / `sheet_styles` |
|---|---|
| „antet verde / albastru închis” | `"header_fill": "#2E7D32"`, `"header_font_color": "#FFFFFF"` |
| „font Arial mărime 10” | `"font_name": "Arial"`, `"font_size": 10` |
| „titlu sus pe foaie” | `"title": "Raport Centralizat"`, `"subtitle": "Perioada ..."` |
| „îngheață capul de tabel” | `"freeze_panes": "auto"` (sau celulă explicită `"B3"`) |
| „fără zebra / cu zebra gri” | `"zebra_fill": None` sau `"zebra_fill": "#F2F2F2"` |
| „rând de total jos” | `"totals_row": True` sau `["valoare_ron", "cantitate"]` |
| „coloana X format RON / procent / dată” | `"columns": {"X": {"number_format": '#,##0.00 "RON"'}}` |
| „lățime fixă / centrat / bold pe coloana X” | `"columns": {"X": {"width": 20, "align": "center", "bold": True}}` |
| „evidențiază cu roșu rândurile Anulate” | `"highlight_rules": [{"column": "status", "operator": "eq", "value": "Anulată", "fill": "#FCE4D6", "font_color": "#9C0006", "scope": "row"}]` |
| „tab colorat” | `"tab_color": "#1F4E78"` |

---

## 4. Platform Mapping (Antigravity vs. ChatGPT Codex App)

- **Antigravity**:
  - Use `invoke_subagent` in parallel for Scouts (`Model="flash"`, `Workspace="inherit"`), Builder (`Model="inherit"`), and Verifier (`Model="flash"`, `Workspace="inherit"`).
  - If Builder and Test Worker edit tracked repository files simultaneously, use `Workspace="share"` for isolation.
- **ChatGPT Codex App**:
  - Invoke the matching declarative roles defined in `.codex/agents/` (`scout.toml`, `builder.toml`, `verifier.toml`).
  - Use git worktree isolation if parallel workers modify tracked repo files; data files under `data/` and `work/<run_id>/` remain shared via WAL-safe SQLite catalog and isolated `run_id` folders.
