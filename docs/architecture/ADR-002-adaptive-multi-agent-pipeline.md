# ADR-002: Pipeline Multi-Agent Adaptiv în 4 Roluri și Handoff-uri pe Disc

## Status
Accepted

## Context
Într-o sesiune cu un singur agent, toate etapele (descoperire, profilare, planificare, codare, rulare, verificare) rulează secvențial în același context. Pe sarcini multi-fișier, asta duce la latență mare și scăderea acurateței (autoverificarea suferă de confirmation bias).
În același timp, sistemul trebuie să funcționeze identic în **Antigravity** și în **ChatGPT Codex App**, fără dependență de un daemon extern sau un framework proprietar.

## Decision
1. Adoptăm o **rutare adaptivă**:
   - **Fast-Path (1 agent)**: 1 fișier mic, transformare directă, fără ambiguități.
   - **Pipeline Multi-Agent (4 roluri)**: ≥2 fișiere, `.xlsx` mari/multi-sheet, cerințe de raționalizare/centralizare sau crearea unui tool nou în `agent_tools/`.
2. Definim 4 roluri cu responsabilități disjuncte:
   - **Coordinator**: rutare, rezolvarea ambiguităților (maxim 1 pauză la ambiguități reale — *Ambiguity Gate*), redactarea `work/<run_id>/plan.json`, sinteza finală.
   - **Data Scout**: profilare paralelă pe fișiere (model rapid), livrând JSON compact în `work/<run_id>/profiles/`.
   - **Builder**: implementarea transformării/raportului (+ Test Worker paralel când se creează un tool nou în `agent_tools/`).
   - **Independent Verifier**: audit read-only din context curat asupra output-ului, surselor și invarianților, scriind `work/<run_id>/verification.json`.
3. Păstrăm contractele portabile în `.agents/skills/spreadsheet-pipeline/SKILL.md` + `AGENTS.md`, cu adaptori subțiri pentru Antigravity (`invoke_subagent` + model tiering) și Codex (`.codex/agents/*.toml`).

## Alternatives Considered
- **Multi-agent obligatoriu pe orice cerere**: Crește nejustificat latența pentru operații banale de 1 fișier.
- **Orchestrator extern Python care apelează direct API-uri LLM**: Ar încălca modelul local fără API keys și nu s-ar integra nativ cu interfața Antigravity / Codex App.

## Consequences
- **Pozitive**: Paralelism real acolo unde contează, context curat per rol, acuratețe superioară prin verificare independentă, portabilitate între Antigravity și Codex.
- **Negative**: Necesită disciplină strictă pe izolarea `work/<run_id>/` și ownership unic pe fișierele partajate (`agent_tools/README.md`).
