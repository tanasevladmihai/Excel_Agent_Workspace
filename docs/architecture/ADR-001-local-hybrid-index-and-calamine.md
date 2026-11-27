# ADR-001: Index Hibrid Local (SQLite FTS5) și Citire Rapidă cu `python-calamine`

## Status
Accepted

## Context
Sarcinile reale ale utilizatorului implică centralizarea datelor din mai multe fișiere `.xlsx` mari, identificarea foilor și coloanelor relevante și raționalizarea lor fără a trimite conținutul brut în fereastra de context a LLM-ului.
Citirea și profilarea cu `openpyxl` pe fișiere `.xlsx` mari este relativ lentă (XML parsing în Python pur), iar lipsa unui index de căutare obligă agentul să scrie scripturi ad-hoc repetitive pentru a descoperi unde apar anumite câmpuri sau valori.

## Decision
1. Adăugăm `python-calamine` (motor Rust rapid pentru Excel) ca motor implicit de citire/profilare `.xlsx`, cu fallback automat la `openpyxl` dacă este necesar.
2. Extindem catalogul local SQLite cu tabele structurate de profil pe coloane (`column_profiles`) și un tabel virtual `FTS5` (`catalog_fts`) care indexează idempotent numele fișierelor, foilor, coloanelor, tipurile inferate și mostrele reprezentative de valori textuale.
3. Expunem o interfață de căutare hibridă (`search_catalog` / `sheets search`) care combină potrivirea exactă/structurală (metadate + coloane) cu scorul lexical `BM25` din FTS5 și filtrare pe metadate (`source_id`, `sheet`, `data_type`).

## Alternatives Considered
- **RAG semantic complet cu embeddings locale (sentence-transformers + Qdrant/Chroma)**: Ar necesita 500 MB – 2 GB de dependențe ML, timp semnificativ de indexare pe CPU și versionare de modele, fără un câștig clar pe date preponderent tabulare unde numele coloanelor și valorile distincte sunt structurate.
- **Păstrarea strictă a `pandas` + `openpyxl` fără indexare**: Zero dependențe noi, dar păstrează latența mare la citirea `.xlsx` mari și forțează mai multe ture LLM pentru explorarea schemelor.

## Consequences
- **Pozitive**: 100% local și offline, zero API keys, amprentă mică de dependențe (`python-calamine` este un singur wheel precompilat), citire `.xlsx` semnificativ mai rapidă, căutare sub-10ms în catalogul SQLite existent.
- **Negative**: Nu face similaritate vectorială pură pentru sinonime complet diferite fără suprapunere lexicală (acest rol rămâne în sarcina LLM-ului Coordinator/Scout care vede profilurile compacte).
- **Migrare viitoare**: Tabelul `column_profiles` păstrează `source_id`, `sheet` și `column_name` ca chei deterministe; dacă pe viitor apar coloane masive cu text liber, se poate adăuga un strat de embeddings peste aceleași ID-uri fără a schimba API-ul de căutare.
