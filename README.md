# Excel QSR Operations Analysis

[![Check the numbers](https://github.com/tookhan1/Excel-QSR-Data-Analysis/actions/workflows/qsr_audit.yml/badge.svg)](https://github.com/tookhan1/Excel-QSR-Data-Analysis/actions/workflows/qsr_audit.yml)

**The raw sales data has five rows with wrong prices, and they make one store look far ahead of the others.** This Excel workbook uses Power Query to catch and correct them, shows what each correction changed, and reports the corrected sales for five quick-service restaurants.

![Excel dashboard with revenue cards, store, category, month and channel tables, charts and slicers](docs/images/dashboard.png)

**Open it:** [Excel workbook](Excel%20-%20QSR%20Data%20Analysis.xlsx) (Microsoft 365) · [6-slide deck](presentation/QSR_Executive_Deck.pptx) · [Dashboard PDF](docs/dashboard.pdf) · [Deck PDF](docs/executive_deck.pdf)

## What was wrong with the data

Five Lisbon rows were priced at 2 to 11 times the usual price, such as a $2.95 beverage entered at $33.22. Three of them also repeated an order that was already in the file.

| | As received | Corrected |
| :--- | ---: | ---: |
| Total revenue | $812,135 | **$752,889** |
| Orders | 257 | **254** |
| Lisbon's lead over London | $72,032 | **$12,787** |
| December vs November, revenue per day | -3.1% | **+15.1%** |

A check that totals match from tab to tab would have passed with these rows still in place. It proves no rows were lost, not that the prices are right.

## What the corrected data shows

- **Lisbon and London are nearly level**, at 30% and 28% of revenue with 75 orders each.
- **Revenue per day rose 15.1% in December**, mostly because orders were larger. The file covers 24 days of November and 29 of December, so comparing monthly totals (+39.1%) overstates the growth.
- **Burgers bring in half of revenue** from a fifth of orders.
- **Stores stop reporting on different dates.** Madrid has no sales after Nov 25 and Paris none after Dec 3. That needs an answer before anyone ranks the stores or treats December as a trend.

## How the workbook works

| Tab | What it does |
| :--- | :--- |
| `Raw_Data` | The file as received. Prices that differ from the usual price turn red. |
| `Power_Query_Clean` | Power Query trims the text, finds each product's usual price, and fixes or removes the rows that don't match. |
| `Data_Checks` | Steps from the raw total to the corrected total, what each fix changed, and the judgement calls. |
| `Analysis_Pivots` | The PivotTables behind the dashboard. |
| `Executive_Summary` | The dashboard. All five slicers update every card, table and chart. |

**Excel features used:** Power Query (a staging query feeding two tables), PivotTables and PivotCharts, slicers, `GETPIVOTDATA`, `XLOOKUP`, `LET`, `FILTER`, `UNIQUE`, `SORTBY`, reusable `LAMBDA` functions, data validation and conditional formatting.

**To add data:** paste rows into the table on `Raw_Data`, choose **Data > Refresh All**, and check that `Data_Checks` says "All checks pass".

## Judgement calls and limits

- The three repeated rows are not in the source dataset, so they were removed. The other two odd prices **are** in the source, so resetting them is a judgement call. If they were real, revenue would be $770,636 and Lisbon would lead London by $30,533.
- The source has no cost data, so there is no margin analysis. The `Cost` column in the raw file is not used.
- Orders average 461 units, so each row is more likely a batch of sales than one customer's order.
- Quantities in the raw file are the source's decimal quantities rounded up to whole units.

## Rebuild and check

[`scripts/run_bi_pipeline.ps1`](scripts/run_bi_pipeline.ps1) rebuilds the workbook, dashboard image and deck from the raw CSV. It needs Windows with Excel and PowerPoint.

[`scripts/verify_workbook.ps1`](scripts/verify_workbook.ps1) recalculates the results from the CSV without Excel and compares them with the workbook and deck. GitHub runs it on every push.

## Source

[Restaurant Sales Data](https://www.kaggle.com/datasets/rohitgrewal/restaurant-sales-data) by rohitgrewal on Kaggle, under the Open Database License. The file used here adds country and cost columns and the three repeated rows described above.

## License

The scripts, Power Query code, formulas and documents are under the [MIT license](LICENSE), so you are welcome to use, change and share them.

The sales data is not covered by MIT. It stays under the [Open Database License](https://opendatacommons.org/licenses/odbl/1-0/), like the source above. That includes the CSV in `data/` and the copy inside the workbook. If you share a changed version of the data, credit the source and keep the same license.
