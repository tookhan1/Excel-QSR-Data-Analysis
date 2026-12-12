# Quick-Service Restaurant (QSR) Sales & Manager Performance Analysis

An end-to-end commercial sales analysis built in Microsoft Excel examining **257 QSR transactions** across **5 store managers**, **5 menu categories**, and **3 ordering channels** from November to December 2022 ($812,135 in total revenue).

## Key Business Findings
* **Beverages Lead Unit Volume, Burgers Drive Revenue:** Beverages are the highest-volume item at **35,666 units sold** (30.1% of all 118,539 units), followed by Fries (32,067 units). However, **Burgers generate $392,000.28 in revenue (48.3% of total sales)** due to higher unit pricing ($12.99).
* **Credit Cards Account for Nearly Half of Sales:** Credit Card transactions represent **49.7%** of total revenue, outpacing Cash (**29.5%**) and Gift Cards (**20.8%**).
* **Digital & Drive-Thru Ordering Outpace In-Store Traffic:** Online orders (107 transactions) and Drive-thru orders (61 transactions) together represent **65.4% of order volume**, highlighting strong reliance on off-premise channels.
* **Manager-Level Revenue Concentration:** Top-performing store managers Joao Silva (78 orders) and Tom Jackson (75 orders; $211,522.88 in revenue) account for nearly 60% of total transaction volume.

## Excel Techniques & Workbook Architecture
* **`Cleaned Data + Analysis`:** Formatted the raw transaction log as a dynamic Excel Table (`Table2`) with structured reference formulas (`Revenue = Quantity * Price`) and generated **Analysis ToolPak Descriptive Statistics** (mean, median, mode, standard deviation, skewness, and range) for unit pricing and order quantities.
* **`Analysis Questions`:** Built **Pivot Tables** and percentage-of-total breakdowns to evaluate product unit volume, aggregate revenue, and payment method mix.
* **`Findings` (Interactive Manager Lookup):** Built a dynamic manager selector using **`XLOOKUP`** and multi-criteria **`SUMIFS`** formulas paired with a category revenue chart (*Set Product Prices Per Managers*) to compare menu performance by manager.

## Repository Contents
* `Excel - QSR Data Analysis.xlsx` — Complete multi-tab workbook containing the structured dataset, descriptive statistics, pivot tables, and interactive manager lookup.
* `README.md` — Project overview, analytical methodology, and commercial takeaways.
