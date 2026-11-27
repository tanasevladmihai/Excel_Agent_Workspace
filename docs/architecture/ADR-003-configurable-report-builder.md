# ADR-003: Report Builder Multi-Sheet cu Stilizare Configurabilă

## Status
Accepted

## Context
API-ul existent `write_table()` generează doar un singur tab neformatat (`Date`) prin `pandas.to_excel()`, iar `edit_workbook()` presupune editări punctuale pe celule deja existente. Când utilizatorul cere „centralizează datele și structurează-le ca lumea” — eventual cu cerințe specifice de formatare (culori, fonturi, formate numerice, foaie de sumar, înghețare antet, lățimi automate) — fluxul actual necesită fie formatare ad-hoc nevalidată, fie un ciclu lent în doi pași.

## Decision
Introducem un API dedicat `write_report()` în `src/spreadsheet_workspace/reports.py` care:
1. Exportă un workbook `.xlsx` multi-sheet cu **formatare executivă curată implicită**: antet stilizat (bold, fundal contrastant, text alb), freeze panes, AutoFilter, lățimi de coloane autofit cu limite de siguranță, formatare automată numerică/dată și protecție anti-formula-injection.
2. Acceptă o **specificație declarativă de stil (`style`)** la nivel de workbook, foaie și coloană (culori, font, mărime, aliniere, lățime explicită, `number_format`, zebra striping, rând de titlu, rând de totaluri, reguli de evidențiere), permițând utilizatorului să dicteze exact aspectul dorit.
3. Poate genera automat o foaie `Audit` / `Sumar` cu metadate de proveniență, decizii de filtrare/raționalizare, număr de rânduri și totaluri de control.
4. Re-deschide și validează fișierul staged (foi, coloane, rânduri, totaluri, chei unice) înainte de publicarea atomică cu sidecar JSON.

## Alternatives Considered
- **Păstrarea doar a `write_table()` + scripturi `openpyxl` manuale în `work/`**: Cod repetitiv, risc de omitere a escapării formulelor sau a validării la redeschidere.
- **Adăugarea `xlsxwriter`**: Viteză ușor mai mare la scriere extremă, dar adaugă încă o dependență și necesită oricum `openpyxl` pentru redeschidere și validare.

## Consequences
- **Pozitive**: Rapoarte Excel gata de livrat dintr-un singur apel validat; utilizatorul poate lăsa stilul implicit sau dicta propriul format; provenance complet în sidecar și în foaia `Audit`.
- **Negative**: Pentru workbook-uri foarte mari (>100k rânduri cu stilizare celulă cu celulă), stilizarea granulară în `openpyxl` adaugă cost CPU — mitigat prin aplicarea stilurilor pe intervale/coloane și opțiune de dezactivare a zebra striping la tabele mari.
