# Profile Multi-Agent pentru ChatGPT Codex App

Acest director conține definițiile declarative de roluri pentru executarea pipeline-ului din [`.agents/skills/spreadsheet-pipeline/SKILL.md`](../.agents/skills/spreadsheet-pipeline/SKILL.md) în **ChatGPT Codex App**:

- `scout.toml` (`spreadsheet-scout`) — profilare read-only în paralel pe surse.
- `builder.toml` (`spreadsheet-builder`) — transformare deterministă și generare de rapoarte formatate prin `write_report()`.
- `verifier.toml` (`spreadsheet-verifier`) — audit independent read-only pe rezultatul publicat (`agent_tools/verify_report.py`).

Toate rolurile împart același contract de handoff pe disc (`work/<run_id>/`) și aceleași unelte Python (`spreadsheet_workspace` + `agent_tools/`) ca și execuția din **Antigravity**.
