# Account Lookup Assistant — Customer Queries & Formal Requests

![Before and after](docs/portada.png)

> Answers internal account questions and external formal requests without opening multi-hundred-MB files: fast local copy of master data, invoice explained line by line, response letter drafted with evidence.

## Impact

| KPI | Before | After |
|---|---|---|
| Time per account query | ~20 min (est.) | **~2 min (−90 %)** |
| Opening multi-hundred-MB files in Excel | every query | **never (incremental local copy)** |
| Formal response (letter + annex + e-mails) | written from scratch | **generated in one step** |
| Deadlines | from memory | **business days with 🟢🟡🔴 status** |
| Functions in one menu | — | **9** |

## What it does
- Converts master data and billing extracts into a **fast local copy** (updates incrementally).
- **Account profile:** status, history and the last invoices explained line by line (what adds, what subtracts).
- Search by address, name or list; duplicate check.
- Reads a formal request (e-mail or PDF), drafts the **Word response letter** with evidence and the approval e-mails.
- Prorates credit notes by calendar month and tracks every request's deadline.

## KPIs this unlocks
Queries answered per week · response time to formal requests · requests near deadline · recurring causes of complaints.

## Run it
```bat
instalar.bat          :: creates an isolated virtual environment (first time only)
buscador.bat              :: opens the menu
```
Copy `config_ejemplo.py` to `config.py` and point it to your folders.
Tests: `python -m pytest -q`

---

## About this repository
Built by **Andrés Felipe Galvis** (Industrial Engineer · Data Analyst & Automation Lead) for the commercial area of a
regulated public-services company, and published in **sanitized form with the employer's permission**: no company names,
no customer data, no credentials. Every account number, e-mail and figure in the code is synthetic. Code comments and
the console menu are in Spanish (the team's language); a Spanish write-up is in [`docs/README.es.md`](docs/README.es.md).

**Design principles used across all my tools:** drafts, never auto-send · never edit the original files ·
every run leaves an audit trail · doubtful values are flagged for a human, not guessed.

📫 [LinkedIn](https://linkedin.com/in/andresgalvis99) · [All projects](https://github.com/afgalvis29)
