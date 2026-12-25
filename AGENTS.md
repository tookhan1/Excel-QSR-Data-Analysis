# AGENTS.md — Excel-QSR-Data-Analysis

## 1. Project Context
- One Excel workbook, `Excel - QSR Data Analysis.xlsx`, that cleans, checks and reports quick-service restaurant sales. There are no v1/v2 copies. Older versions are in Git history.
- Flow: `Raw_Data` -> `Power_Query_Clean` -> `Data_Checks` -> `Analysis_Pivots` -> `Executive_Summary`.

## 2. Data & File Safety Rules
1. **Change the source, then rebuild:** Edit `data/`, `power_query/` or `scripts/`, then run `scripts/run_bi_pipeline.ps1`. It builds in a temp file and replaces the workbook only if its checks pass.
2. **Protect PivotTables & Slicers:** NEVER use `openpyxl` to open and save over the `.xlsx` (it strips them out). Use Excel COM, or read-only inspection.
3. **Leave the raw file as received:** Never correct `data/raw_qsr_transactions.csv`. Fix rows in Power Query so each fix shows on `Data_Checks`.
4. **Public/synthetic data only:** Never request or ingest proprietary employer/client data.
5. **Preserve IDs as text:** Keep order IDs formatted as text (`@` in Excel, `str` in pandas).
6. **Tie out every change:** raw total + listed fixes = clean total = PivotTable total. Run `scripts/verify_workbook.ps1`.
7. **No margin analysis:** The source has no cost data. Do not use the `Cost` column.
8. **Compare months per trading day:** The file covers 24 days of November and 29 of December.
9. **Ignored files:** Ignore Office lock files (`~$*.xlsx`), `.venv/`, and `.env`.

## Teacher Mode
When writing or modifying code/SQL/DAX/M/config, end with a brief **Topic Spotlight** tagging the relevant topic(s), explaining 2 key lines using Excel/BI analogies, and noting 1 silent bug prevented:
1. Coding Basics (types, conditionals, loops, functions, OOP, pandas, basic SQL)
2. Software Architecture (project layout, APIs/JSON, ETL, JOINs, testing, deployment)
3. Version Control & GitHub (git history, branching, PRs, `.gitignore`, rollbacks)
4. Privacy & Security (auth, secrets/`.env`, permissions, data governance, audit logs)
5. Microservices & Containerization [OPTIONAL] (Docker, sandboxing, CI/CD)