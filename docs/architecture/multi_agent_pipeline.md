# Arhitectura Pipeline-ului Multi-Agent pentru Excel & CSV

## 1. Rezumat și Obiective

Acest document definește arhitectura pipeline-ului hibrid (paralelism determinist Python + orchestrare multi-agent) pentru `Excel_Agent_Workspace`, proiectat să ruleze nativ atât în **Antigravity**, cât și în **ChatGPT Codex App**.

### Cerințe Funcționale (FR)
- **FR-1 (Ingestie & Profilare Rapidă)**: Import paralel imuabil și profilare profundă (coloane, tipuri, null-uri, cardinalitate, zerouri inițiale, mostre, avertismente OOXML) pentru fișiere `.xlsx` mari și `.csv`.
- **FR-2 (Indexare & Căutare Hibridă Locală)**: Căutare rapidă pe foi, antete, metadate de coloană și mostre de valori folosind SQLite FTS5 + filtrare pe metadate, fără servicii externe sau API keys.
- **FR-3 (Pipeline Multi-Agent Adaptiv)**: Rutare automată între *Fast-Path* (1 agent pentru sarcini simple) și pipeline-ul în 4 roluri (*Coordinator*, *Data Scout*, *Builder*, *Independent Verifier*) cu handoff-uri structurate în `work/<run_id>/`.
- **FR-4 (Ambiguity Gate)**: Execuție autonomă când regulile de filtrare și mapare sunt clare; o singură pauză de clarificare în română doar la ambiguități reale de business.
- **FR-5 (Report Builder Multi-Sheet cu Stilizare Configurabilă)**: Export multi-sheet cu formatare executivă implicită și suport complet pentru reguli de formatare dictate de utilizator, plus foaie opțională `Audit`/`Sumar`.
- **FR-6 (Verificare Independentă)**: Audit automat read-only al rezultatului față de surse, invarianți, totaluri, chei unice, zerouri inițiale și escapare anti-formula-injection.

### Cerințe Non-Funcționale (NFR)
- **Latență**: Reducerea turelor LLM secvențiale prin comenzi batch și citire `.xlsx` accelerată cu `python-calamine` (țintă: 3x–10x mai rapid față de `openpyxl` la citire/profilare).
- **Concurență**: Zero erori `database is locked` sau `IntegrityError` la rularea concurentă a 2–8 agenți/procese împotriva aceluiași `data/catalog.sqlite3`.
- **Integritate & Local-First**: Datele rămân 100% locale; fișierele sursă rămân imuabile; scrierile sunt atomice (`tmp` → validare → `os.replace`) cu sidecar JSON de proveniență.
- **Portabilitate**: Logica și contractele trăiesc în repo (`src/`, `agent_tools/`, `.agents/skills/`, `AGENTS.md`), iar platformele (Antigravity / Codex) adaugă doar un strat subțire de mapare a rolurilor.

---

## 2. Diagrama de Arhitectură

```mermaid
flowchart TD
    User["Utilizator (Cerere în română)"] --> Coord["Coordinator Agent\n(Model principal)"]

    Coord -->|"Sarcină simplă\n(1 fișier, reguli clare)"| Fast["Fast-Path\n(Batch Intake -> Script -> Verify)"]
    Coord -->|"Sarcină complexă\n(>=2 fișiere / Excel mare / raționalizare)"| RunInit["sheets run-init\nwork/<run_id>/"]

    RunInit --> Intake["Nivel 1: Paralelism Python\nbatch-intake (calamine + Process/ThreadPool)"]
    Intake --> Catalog[("SQLite WAL Catalog\nsources + sheets + column_profiles + FTS5")]

    Intake --> Scout1["Data Scout 1\n(Model rapid, Fișier A)"]
    Intake --> Scout2["Data Scout 2\n(Model rapid, Fișier B)"]
    Scout1 -->|"profiles/src_a.json"| Coord
    Scout2 -->|"profiles/src_b.json"| Coord

    Coord -->|"Căutare coloane/valori"| Search["sheets search\n(Hybrid FTS5 + Metadata)"]
    Search --> Catalog

    Coord --> Gate{"Ambiguități de\nbusiness?"}
    Gate -->|"Da (o singură pauză)"| User
    Gate -->|"Nu"| Plan["work/<run_id>/plan.json\n(Mapare, filtre, stil, invarianți)"]

    Plan --> Builder["Builder Agent\n(Transformare + write_report)"]
    Plan -->|"Dacă e tool nou"| TestW["Test Worker\n(tests/agent_tools/)"]

    Builder --> Output["data/outputs/<raport>.xlsx\n+ sidecar .json"]
    Output --> Verifier["Independent Verifier\n(Context curat, read-only)"]
    Catalog --> Verifier
    Verifier -->|"verification.json\nPASS"| Coord
    Verifier -->|"FAIL (max 2 iterații)"| Builder
    Coord --> Final["Răspuns final în română\ncu link și rezumat audit"]
```

---

## 3. Protocolul de Handoff (`work/<run_id>/`)

Fiecare rulare complexă își izolează artefactele intermediare sub `work/<run_id>/` (ignorat de Git):

| Fișier | Cine scrie | Cine citește | Rol |
|---|---|---|---|
| `profiles/<source_id>.json` | `batch_intake` / Data Scout | Coordinator, Builder | Profil profund (coloane, tipuri, null-uri, zerouri inițiale, mostre, avertismente) |
| `plan.json` | Coordinator | Builder, Test Worker, Verifier | Contractul de execuție: surse, filtre, mapare coloane, formatare dictată, invarianți |
| `scripts/run.py` | Builder | Builder | Script determinist reproductibil pentru sarcina curentă |
| `verification.json` | Independent Verifier | Coordinator | Rezultatul auditului: hash, rânduri, totaluri, chei unice, probleme |

---

## 4. Moduri de Eșec și Mitigări

| Mod de eșec | Impact | Mitigare |
|---|---|---|
| `database is locked` sub agenți paraleli | Eșec la citire/scriere catalog | `connect()` nu mai rulează DDL la citire; WAL + `busy_timeout=30000` + `BEGIN IMMEDIATE` doar la scriere |
| Import simultan al aceluiași fișier (`sha256` duplicat) | `IntegrityError` neprevăzut | Tratare idempotentă a `IntegrityError` în `ingest.py` cu re-citirea înregistrării existente și curățarea folderului temporar |
| Verifier contaminat de presupunerile Builder-ului | Erori logice ratate | Verifier rulează în subagent separat cu context curat, read-only, verificând output-ul față de surse și `plan.json` |
| Eroare pe Excel corupt sau neacceptat de `calamine` | Blocaj ingestie | Fallback controlat la `openpyxl` + raportare clară a părților OOXML nesigure (`preflight_xlsx`) |
| Coliziuni pe `agent_tools/README.md` | Conflicte de editare | Regula de ownership unic: doar Coordinatorul actualizează fișierele index partajate |

---

## 5. Index ADR

- [ADR-001: Index Hibrid Local (SQLite FTS5) și Citire Rapidă cu `python-calamine`](ADR-001-local-hybrid-index-and-calamine.md)
- [ADR-002: Pipeline Multi-Agent Adaptiv în 4 Roluri și Handoff-uri pe Disc](ADR-002-adaptive-multi-agent-pipeline.md)
- [ADR-003: Report Builder Multi-Sheet cu Stilizare Configurabilă](ADR-003-configurable-report-builder.md)
- [ADR-004: Concurență Sigură în Catalogul SQLite și Ingestie Idempotentă](ADR-004-sqlite-concurrency-and-idempotency.md)
