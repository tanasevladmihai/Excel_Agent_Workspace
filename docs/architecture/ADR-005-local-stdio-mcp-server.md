# ADR-005: Local `stdio` MCP Server (`sheets-mcp`)

## Status
Accepted

## Context
Coding agents in Antigravity and ChatGPT Codex App currently invoke `uv run sheets ...` or `uv run python ...` via shell subprocesses on every turn. Each invocation pays cold Python + `pandas`/`openpyxl`/`calamine` startup overhead and encourages ad-hoc Python snippets for routine metadata discovery, previewing, and verification.

We want a warm, local-first Model Context Protocol (MCP) server that exposes core workspace capabilities cleanly over JSON-RPC 2.0 while preserving data isolation, Windows file-handle safety, and deterministic script execution for complex multi-step data pipelines.

## Decision
1. **Local `stdio` Transport via Official Python MCP SDK (`mcp>=2.3.0`)**:
   - Use `MCPServer` (from `mcp.server.mcpserver`, the `mcp` v2 replacement for `FastMCP`) with `transport="stdio"` and entry point `sheets-mcp`.
   - Route all diagnostics and logs strictly to `sys.stderr` so `stdout` carries only JSON-RPC frames.
2. **Pydantic Validation & Offloaded Concurrency**:
   - Validate structured tool arguments (filters, cell edits) with Pydantic v2 models (`mcp_schemas.py`).
   - Offload blocking `pandas`, `calamine`, `openpyxl`, and SQLite operations to `asyncio.to_thread(...)` bounded by an `asyncio.Semaphore` so concurrent calls do not stall the event loop or exhaust RAM.
3. **Path Sandboxing (`security.py`)**:
   - Enforce workspace boundary checks (`resolve_input_path`, `resolve_output_path`, `resolve_work_path`, `validate_safe_segment`) configured in `config/workspace.toml` (`[security]`) before invoking core functions over MCP, keeping direct CLI/Python usage unaffected.
4. **Simple v1 Scope (10 Tools, 5 Resources, 2 Prompts)**:
   - Expose intake, discovery, FTS5 search, bounded `query_table`, run workspace init, targeted `edit_workbook`, independent `verify_report`, output listing, and catalog recovery.
   - Keep complex multi-file `pandas` joins/aggregations and custom `write_report()` formatting in deterministic Python scripts under `work/<run_id>/scripts/` instead of inventing a custom JSON transform DSL.

## Alternatives Considered
- **Streamable HTTP / SSE Daemon**: Adds open local ports, lifecycle management, and auth token concerns unnecessary for a single-user local workspace spawned by Antigravity or Codex.
- **Full Declarative Transform DSL over MCP**: Increases schema surface and maintenance cost while still falling short for arbitrary Romanian business logic and custom conditional styling.

## Consequences
- **Positive**: Eliminates per-turn Python/pandas startup overhead for discovery, search, preview, and audit; validates inputs strictly via Pydantic; works natively in Antigravity and ChatGPT Codex App.
- **Negative**: Adds `mcp` (and transitive Starlette/Pydantic/AnyIO dependencies) to `pyproject.toml` and `uv.lock`; custom multi-table joins still run via Python scripts in `work/<run_id>/scripts/`.
