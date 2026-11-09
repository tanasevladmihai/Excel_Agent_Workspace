# Spațiu de lucru pentru Excel și CSV

Acest proiect ajută un agent de programare să organizeze și să prelucreze local fișiere Excel și CSV. Scrieți cererea în română, de exemplu: „Unește vânzările din cele două fișiere după cod produs și creează un Excel nou cu totalul pe lună.” Agentul citește `AGENTS.md`, inspectează datele, folosește biblioteca Python și verifică rezultatul.

## Pornire

Instalați [uv](https://docs.astral.sh/uv/) o singură dată. În directorul proiectului:

```powershell
uv sync --locked
uv run sheets init
uv run sheets --help
```

Puneți fișierele în `data/inbox/` sau indicați agentului calea lor. Un fișier se poate importa și inspecta astfel:

```powershell
uv run sheets import data/inbox/vanzari.csv --json
uv run sheets list vanzari --json
uv run sheets inspect ID_DIN_IMPORT --json
```

Pentru un CSV cu separator sau codificare neclară, precizați `--delimiter ';'` sau `--encoding cp1250`. Importul creează o copie în `data/sources/`; originalul nu este modificat.

Rezultatele validate se află în `data/outputs/`, fiecare cu un fișier JSON care descrie sursele, operația și verificările. Verificați-le cu:

```powershell
uv run sheets outputs --json
uv run sheets verify --catalog --json
uv run sheets recover --json
```

## Pentru agentul de programare

Folosiți funcțiile publice din `spreadsheet_workspace` într-un script temporar din `work/`. Exemplul `examples/combine_sales.py` arată importul, citirea, agregarea și exportul. Rulați scriptul cu `uv run python examples/combine_sales.py ...`. Nu modificați sursele gestionate direct.

Codul existent din `src/spreadsheet_workspace/` și instrumentele Python deja create rămân neschimbate. Dacă lipsește o funcție, agentul creează un instrument **nou** în `agent_tools/`, cu nume unic, documentație în `agent_tools/README.md` și teste noi în `tests/agent_tools/`. Scripturile din `work/` rămân doar pentru o cerere punctuală. Instrucțiunile permanente pentru agent sunt în `AGENTS.md`.

## Limite cunoscute

- Citirea și scrierea vizează CSV și XLSX obișnuite. Fișierele XLSM, XLS, XLSB și cele criptate necesită alt flux.
- Editarea XLSX este refuzată dacă sunt detectate elemente precum macrocomenzi, conexiuni externe, tabele pivot, grafice sau desene care pot fi pierdute la salvare.
- Formulele sunt păstrate ca text; biblioteca nu calculează rezultatele formulelor Excel.
- Limita implicită a fișierelor de intrare este 200 MB; o sarcină cu date mai mari poate necesita procesare pe bucăți.

Măsurare locală (Python 3.12, acest calculator): un CSV sintetic cu 100.000 de rânduri / 1,39 MB a fost inspectat în 0,038 s și citit în 0,021 s; un XLSX sintetic cu 10.000 de rânduri / 0,14 MB a fost inspectat în 0,143 s și citit în 0,159 s. Comanda `uv run python examples/benchmark.py` repetă măsurarea. Timpul și memoria depind de fișier și de calculator; limita de 200 MB este o protecție, nu o promisiune că orice fișier de acea dimensiune încape în memorie.

## Verificări pentru dezvoltare

```powershell
uv run pytest
uv run ruff check .
uv run sheets verify --catalog
```

Datele utilizatorului, catalogul, cache-ul `uv` și planul privat de dezvoltare sunt excluse din Git.
