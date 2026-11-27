# Agent-created tools

This folder is reserved for **new, reusable Python tools** created by coding agents. Existing Python tools in `src/spreadsheet_workspace/`, `examples/`, and this folder are read-only for later spreadsheet tasks. When a capability is missing, add a new, uniquely named `.py` file here; do not patch an earlier tool.

Each tool should accept explicit inputs and options, reuse the core `spreadsheet_workspace` API where possible, and write validated results through its publishing functions. Add a new synthetic test file under `tests/agent_tools/` and document the command here. Run with `uv run python agent_tools/<tool_name>.py ...`.

Task-specific scripts that are not reusable belong in the ignored `work/` folder.

## Tool index

- `agent_tools/batch_intake.py` — Import și profilare profundă paralelă pentru mai multe fișiere CSV/XLSX, cu export de profiluri JSON în `work/<run_id>/profiles/`.
  - Comandă: `uv run python agent_tools/batch_intake.py data/inbox/a.xlsx data/inbox/b.xlsx --run-dir work/<run_id> --json`
- `agent_tools/verify_report.py` — Auditor independent read-only pentru verificarea rapoartelor publicate față de `plan.json` (hash, sidecar, rânduri, coloane obligatorii, chei unice, totaluri, protecție anti-formula-injection).
  - Comandă: `uv run python agent_tools/verify_report.py <output_id_sau_cale> --plan work/<run_id>/plan.json --write-report work/<run_id>/verification.json --json`
