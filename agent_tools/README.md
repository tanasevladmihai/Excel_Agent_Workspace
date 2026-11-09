# Agent-created tools

This folder is reserved for **new, reusable Python tools** created by coding agents. Existing Python tools in `src/spreadsheet_workspace/`, `examples/`, and this folder are read-only for later spreadsheet tasks. When a capability is missing, add a new, uniquely named `.py` file here; do not patch an earlier tool.

Each tool should accept explicit inputs and options, reuse the core `spreadsheet_workspace` API where possible, and write validated results through its publishing functions. Add a new synthetic test file under `tests/agent_tools/` and document the command here. Run with `uv run python agent_tools/<tool_name>.py ...`.

Task-specific scripts that are not reusable belong in the ignored `work/` folder.

## Tool index

No agent-created tools yet.
