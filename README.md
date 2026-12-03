# Spațiu de lucru pentru Excel și CSV

> This tool was made for a friend who works in accounting. It is specifically tailored for his needs.

Acest proiect ajută un agent de programare (sau un pipeline multi-agent în **Antigravity** / **ChatGPT Codex App**) să organizeze, centralizeze și prelucreze local fișiere Excel și CSV rapid și cu verificare independentă. Scrieți cererea în română — de exemplu: „Centralizează datele din cele două fișiere Excel, păstrează doar contractele active și structurează-le într-un raport nou cu antet verde și foaie de sumar.”

## Pornire

Instalați [uv](https://docs.astral.sh/uv/) o singură dată. În directorul proiectului:

```powershell
uv sync --locked
uv run sheets init
uv run sheets --help
```

Puneți fișierele în `data/inbox/` sau indicați agentului calea lor.

### Import paralel, profilare și căutare hibridă locală (FTS5)

Pentru mai multe fișiere mari, folosiți o singură comandă batch (cu citire rapidă `python-calamine` și indexare automată SQLite FTS5 fără diacritice):

```powershell
uv run sheets batch-intake data/inbox/fisier_a.xlsx data/inbox/fisier_b.xlsx --json
uv run sheets search "valoare ron" --json
uv run sheets inspect ID_DIN_IMPORT --deep --json
```

Pentru un singur fișier CSV cu separator sau codificare neclară:

```powershell
uv run sheets import data/inbox/vanzari.csv --delimiter ';' --encoding cp1250 --json
uv run sheets list vanzari --json
```

Importul creează o copie imuabilă în `data/sources/`; originalul nu este modificat.

### Izolare pe sesiune, rapoarte formatate și verificare

```powershell
uv run sheets run-init --name centralizare --json
uv run python agent_tools/batch_intake.py data/inbox/a.xlsx data/inbox/b.xlsx --run-dir work/<run_id> --json
uv run python agent_tools/verify_report.py OUTPUT_ID --plan work/<run_id>/plan.json --write-report work/<run_id>/verification.json --json
uv run sheets outputs --json
uv run sheets verify --catalog --json
uv run sheets recover --json
```

Rezultatele validate se află în `data/outputs/`, fiecare cu un fișier JSON care descrie sursele, operația, stilizarea aplicată și verificările.

## Pipeline Multi-Agent & Formatare Rapoarte

- **Arhitectură & ADR-uri**: `docs/architecture/multi_agent_pipeline.md`
- **Skill portabil (Antigravity + Codex)**: `.agents/skills/spreadsheet-pipeline/SKILL.md`
- **Roluri declarative pentru ChatGPT Codex App**: `.codex/agents/` (`scout.toml`, `builder.toml`, `verifier.toml`)
- **Report Builder multi-sheet (`write_report`)**: generează rapoarte `.xlsx` multi-sheet cu formatare executivă implicită (antete stilizate, freeze panes, AutoFilter, autofit coloane, formate numerice/dată, foaie opțională `Audit`), dar permite utilizatorului să dicteze orice formatare personalizată prin `style` / `sheet_styles` (culori, fonturi, titluri, rând de totaluri, reguli de evidențiere pe condiții).
- **Rutare adaptivă**: sarcinile simple rulează pe *Fast-Path* (1 agent), iar sarcinile multi-fișier sau complexe folosesc pipeline-ul în 4 roluri (*Coordinator* → *Data Scouts* în paralel → *Builder* → *Independent Verifier* read-only) cu *Ambiguity Gate* (pauză unică în română doar la ambiguități reale).

## Server MCP (`sheets-mcp`)

Workspace-ul include un server MCP local pe `stdio` (`uv run sheets-mcp`) compatibil cu **Antigravity** și **ChatGPT Codex App**, care expune uneltele de ingestie paralelă, căutare hibridă FTS5, interogare paginată (`query_table`), editare sigură și audit independent. Vezi ghidul de configurare în [`docs/mcp_setup.md`](docs/mcp_setup.md).

## Limite cunoscute

- Citirea și scrierea vizează CSV și XLSX obișnuite. Fișierele XLSM, XLS, XLSB și cele criptate necesită alt flux.
- Editarea XLSX este refuzată dacă sunt detectate elemente precum macrocomenzi, conexiuni externe, tabele pivot, grafice sau desene care pot fi pierdute la salvare.
- Formulele sunt păstrate ca text; biblioteca nu calculează rezultatele formulelor Excel (rândurile de total generate de `write_report` folosesc sume precalculate astfel încât valorile să fie imediat disponibile).
- Limita implicită a fișierelor de intrare este 200 MB (`config/workspace.toml`).

## Verificări pentru dezvoltare

```powershell
uv run ruff check .
uv run pytest
uv run python examples/benchmark.py
uv run python examples/benchmark_pipeline.py
```
