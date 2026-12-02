# DocFlow Automator — Bulk Document Download & Reporting

![Before and after](docs/portada.png)

> Python pipeline that reads notification e-mails, downloads every linked document in bulk, extracts the key fields from the PDFs, cross-checks them against master data and delivers a validated daily report.

## Impact

| KPI | Before | After |
|---|---|---|
| Manual steps in the daily process | 20 | **1 menu (7 steps)** |
| Daily processing time | ~2 h (est.) | **~15 min (−88 %)** |
| Tools replaced | Excel macro + screen-coordinate RPA + 2 scripts | **1 pipeline** |
| Copy-paste / VLOOKUP | many | **0** |
| Join accuracy | by row position | **100 % by case ID** |
| Failed downloads | redo everything | **retry only what is pending** |
| PC blocked while downloading | yes | **no (isolated browser)** |

## What it does
1. **Verify** the environment and today's inputs.
2. **Read Outlook** and register every new link (no duplicates).
3. **Download in bulk with Selenium**, classify each PDF and keep a pending list for retries.
4. **Extract fields** with pdfplumber and **cross-check by case ID** against master data.
5. **Categorize** with a business-editable rules table (no code changes needed).
6. **Deliver** the report, the zipped evidence and the e-mail draft.

```mermaid
flowchart LR
  A[Outlook links] --> B[Download control]
  B --> C[Selenium bulk download]
  C --> D[PDF extraction + ID match]
  D --> E[Rules table]
  E --> F[Report + zip + e-mail draft]
```

## KPIs this unlocks
Daily volume received · on-time delivery rate · documents per category and trend · download failure rate ·
average processing time per document.

## Run it
```bat
instalar.bat          :: creates an isolated virtual environment (first time only)
menu.bat              :: opens the menu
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
