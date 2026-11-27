# ADR-004: Concurență Sigură în Catalogul SQLite și Ingestie Idempotentă

## Status
Accepted

## Context
Auditul codului existent a identificat 3 riscuri concrete sub execuție paralelă (multi-agent sau worker pool):
1. `catalog.py:connect()` executa DDL (`CREATE TABLE IF NOT EXISTS`), `PRAGMA journal_mode=WAL`, `PRAGMA user_version=1` și `commit()` la fiecare deschidere, transformând inclusiv citirile în tranzacții de scriere și generând contenție pe lock-uri SQLite.
2. `ingest.py:import_file()` verifica existența `sha256` într-un `SELECT` urmat de copiere și `INSERT` fără tratarea concurentă a `sqlite3.IntegrityError`.
3. `publish.py:_publish()` folosea un fișier temporar cu nume determinist pentru sidecar (`.tmp` fără UUID).

## Decision
1. Separăm inițializarea/migrarea schemei (`ensure_schema(ws)` cu versiunea 2 și verificare rapidă read-only înainte de a lua un lock de scriere) de conexiunile normale (`connect(ws, write=False)`), setând `PRAGMA busy_timeout=30000` și `PRAGMA synchronous=NORMAL`.
2. Facem `import_file()` complet idempotent la concurență: la `sqlite3.IntegrityError` pe `sha256`, curățăm folderul temporar și re-citim înregistrarea existentă, adăugând originea prin `INSERT OR IGNORE`.
3. Folosim nume temporare cu UUID pentru sidecar staging în `publish.py` și recomandăm `verify_output(output_id)` în fluxurile concurente (rezervând `verify_catalog()` pentru audit global la final).

## Alternatives Considered
- **Lock global pe fișier (filelock extern) pentru întregul workspace**: Ar serializa inutil citirile paralele ale Data Scout-ilor.
- **Migrare la PostgreSQL / server DB**: Încalcă principiul local-first, single-user fără infrastructură externă.

## Consequences
- **Pozitive**: Citiri concurente fără blocaje sub SQLite WAL, ingestie paralelă sigură pe Windows, zero dependențe suplimentare.
- **Negative**: Migrarea de la `user_version=1` la `user_version=2` necesită o tranzacție `BEGIN IMMEDIATE` scurtă la prima deschidere a unui catalog existent (testată automat).
