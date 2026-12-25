---
name: qsr-bi-pipeline
description: Rebuild and check the QSR Excel workbook, dashboard image and PowerPoint deck. Use when the raw data, Power Query, dashboard or deck needs to change.
---

# QSR workbook pipeline

1. Change the source, never the built files: `data/`, `power_query/*.pq`, `scripts/build_workbook.ps1` or `scripts/build_deck.ps1`.
2. Rebuild (Windows with Excel and PowerPoint):
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\run_bi_pipeline.ps1
   ```
   Add `-SkipDeck` to rebuild only the workbook. The final check also reads the deck, so rebuild the deck too if a number changed.
3. The build stops if the totals do not tie or a slicer fails to move the cards and tables.
4. Look at `docs/images/dashboard.png` and `docs/executive_deck.pdf` for cut-off text or overlapping labels.
5. If a number changed, update `README.md` to match.
