# Ghid de configurare MCP Server (`sheets-mcp`)

Acest proiect expune un server local **Model Context Protocol (MCP)** pe `stdio` prin comanda `sheets-mcp`, permițând agenților din **Antigravity** și **ChatGPT Codex App** să apeleze uneltele de lucru direct fără porniri repetate de procese Python.

## Punct de intrare

```powershell
uv run sheets-mcp --help
```

Pentru rulare din orice director de client MCP:

```powershell
uv run --directory d:\Proiecte\Excel_Agent_Workspace sheets-mcp
```

Opțiuni CLI disponibile:
- `--root <cale>` — suprascrie directorul rădăcină al workspace-ului.
- `--max-concurrency <N>` — numărul maxim de operații concurente blocate pe semafor (implicit `4`).
- `--debug` — activează logarea de diagnostic pe `stderr` (fără a afecta `stdout`).

---

## Configurare pentru Antigravity (JSON)

Adăugați serverul în configurația MCP a clientului (`mcp_config.json` / setări MCP):

```json
{
  "mcpServers": {
    "spreadsheet-workspace": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "d:\\Proiecte\\Excel_Agent_Workspace",
        "sheets-mcp"
      ]
    }
  }
}
```

## Configurare pentru ChatGPT Codex App (TOML)

Adăugați în `~/.codex/config.toml` (sau `.codex/config.toml`):

```toml
[mcp_servers.spreadsheet-workspace]
command = "uv"
args = [
  "run",
  "--directory",
  "d:\\Proiecte\\Excel_Agent_Workspace",
  "sheets-mcp",
]
```

---

## Capabilități expuse

- **10 Unelte (Tools)**: `batch_intake`, `list_sources`, `get_source_summary`, `search_catalog`, `query_table`, `init_run_workspace`, `edit_workbook`, `verify_report`, `list_outputs`, `recover_catalog`.
- **5 Resurse read-only (Resources & Templates)**:
  - `workspace://config`
  - `workspace://catalog/sources`
  - `workspace://sources/{source_id}/summary`
  - `workspace://outputs/{output_id}`
  - `workspace://runs/{run_id}/plan`
- **2 Șabloane de prompt (Prompts)**: `centralize_workbooks`, `audit_report`.

---

## Securitate și limite (`config/workspace.toml`)

```toml
[limits]
max_input_mb = 200
preview_rows = 10
max_query_rows = 100

[security]
allow_external_reads = false
allowed_read_dirs = []
```

- Implicit (`allow_external_reads = false`), uneltele MCP permit citirea doar din rădăcina workspace-ului (`data/`, `work/`) și directoarele listate în `allowed_read_dirs`.
- Scrierea destinațiilor `edit_workbook` este restricționată la `data/outputs/` și `work/`, iar `verify_report` acceptă fișiere `plan.json` și `verification.json` doar sub `work/`.

---

## Verificare manuală cu MCP Inspector

```powershell
npx @modelcontextprotocol/inspector uv run sheets-mcp
```
