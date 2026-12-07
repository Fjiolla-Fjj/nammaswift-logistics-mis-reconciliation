# NammaSwift Logistics: Karnataka Monthly MIS Report (November 2026)

A compact, end-to-end **MIS and reporting** portfolio project for a fictional Karnataka logistics company. It takes a messy Operations ERP extract and a Finance invoice ledger, cleans and reconciles them, and produces a **formula-driven Excel scorecard**. The same logic is also written as a PostgreSQL SQL script and as Power BI DAX measures.

This is a teaching-scale sample (10 unique orders), not a live company extract. Every figure in the findings below was recalculated from the CSVs and from the Excel formulas.

## Business problem

Deliver a November 2026 Operations and Finance MIS pack for three Karnataka hubs (**Bengaluru, Mysuru, Hubballi**) that answers:

1. Did Karnataka hit its monthly revenue target, and what was the operating margin?
2. Which hub is below the **95% Delivery SLA** (on-time = delivery within 2 calendar days)?
3. Do Operations dispatches reconcile to Finance billing, and can every difference be explained?

## Dataset

Three small CSV files in `01_Raw_Data/`:

| File | Rows | What it contains |
|---|---:|---|
| `raw_orders.csv` | 11 (10 unique `order_id`s) | Operations ERP export: order id, order date, delivery date, city, status, amount |
| `finance_invoices.csv` | 7 | Finance ledger: order id, invoice date, invoice amount |
| `city_targets.csv` | 3 | Monthly revenue target, COGS %, fixed operating expense, and a 95% SLA target per city |

The raw operations file is deliberately messy, the way an ERP export often is:

- City text with spaces and mixed case (` bengaluru `)
- Amount stored as text currency on one row (`INR 18000`) and as a bare number on the others
- An exact duplicate of `ORD-104`
- A cancelled order (`ORD-106`) with a blank delivery date
- Finance is missing `ORD-109` (unbilled) and bills `ORD-105` at INR 15,000 against an Operations amount of INR 16,000

## Approach

```mermaid
flowchart LR
  A[Raw CSVs] --> B[Python ETL<br/>pandas]
  B --> C[Excel MIS workbook<br/>live formulas]
  A --> D[PostgreSQL SQL script]
  E[DAX measures text] -.-> F[Power BI model<br/>not in this repo]
```

1. **Python ETL** (`03_Python/mis_pipeline.py`): trim and title-case city names, strip the `INR` prefix, drop duplicate `order_id`s, compute turnaround days and an SLA flag, outer-join Operations (delivered only) to Finance, then write the Excel workbook with live formulas, formatting, conditional formatting and a column chart.
2. **SQL** (`02_SQL/reconciliation_and_kpis.sql`): written for **PostgreSQL** (`DISTINCT ON`, `INITCAP`, `FULL OUTER JOIN`, `DENSE_RANK()`). It audits duplicates, lists unmatched or mismatched invoices, and builds a city scorecard. The script is included as source; it has not been executed against a live database in this repository. The same cleaning and recon logic is what the Python pipeline runs.
3. **Power BI** (`04_PowerBI/dax_measures.dax`): DAX measure definitions only. There is **no `.pbix`** in this repo. The file assumes a star schema (`Dim_Date` and `Dim_City` filtering `Fact_Orders` and `Fact_Targets`) and includes `CALCULATE`, `DIVIDE`, `ALL`, an Indian fiscal-year YTD measure (`TOTALYTD` with a 31 March year-end), and a commented dynamic RLS filter (`[Manager_Email] = USERPRINCIPALNAME()`).

There is no Power Query script and no PivotTable in the workbook. The scorecard is built with worksheet formulas.

## Excel workbook

`05_Excel_Output/NammaSwift_Nov2026_MIS_Report.xlsx` has three sheets:

| Sheet | Contents |
|---|---|
| `01_Executive_Summary` | City scorecard (target vs actual revenue, attainment, variance, delivered and on-time counts, SLA %, COGS, gross profit, fixed OpEx, operating profit and margin), a clustered column chart (**Target vs. Actual Revenue by City (Nov 2026)**), and a 3-number control-total reconciliation block |
| `02_Reconciliation` | One row per delivered order: Operations amount, Finance amount, variance formula, and recon status |
| `03_Clean_Orders` | Deduplicated orders after cleaning, including the cancelled row, TAT days, and SLA flag |

Scorecard and recon values are **formulas**, not pasted numbers: `SUMIFS`, `COUNTIFS`, `SUMIF`, `SUM`, `IFERROR`, and `IF(ABS(...)<=0.01, "RECONCILED", "MISMATCH")`. Conditional formatting highlights SLA below 95% and a negative revenue variance. Open the file in Excel (or another spreadsheet that calculates formulas) to see the results; formula cells were not pre-cached in the file.

COGS is a city-level percentage from `city_targets.csv` applied to actual revenue (Bengaluru 60%, Mysuru 62%, Hubballi 65%). There is no line-item cost file.

## Key findings (November 2026)

Recalculated from the cleaned CSVs and the workbook formulas:

| City | Target (INR) | Actual Rev (INR) | Attainment | Variance (INR) | Delivered orders | Delivery SLA | Operating profit (INR) |
|---|---:|---:|---:|---:|---:|---:|---:|
| Bengaluru | 50,000 | 55,000 | 110.0% | +5,000 | 3 | 100.0% | 14,000 (25.5%) |
| Mysuru | 30,000 | 30,000 | 100.0% | 0 | 2 | 100.0% | 6,400 (21.3%) |
| Hubballi | 35,000 | 30,000 | 85.7% | -5,000 | 3 | **33.3%** | 5,000 (16.7%) |
| **Total** | **1,15,000** | **1,15,000** | **100.0%** | **0** | **8** | **75.0%** | **25,400 (22.1%)** |

Karnataka hit the revenue plan in total (Bengaluru's surplus offsets Hubballi's shortfall), but statewide Delivery SLA is 75.0% against a 95% benchmark. The SLA breach is Hubballi: 2 of 3 delivered orders took 4 days (`ORD-107`, `ORD-108`).

### Two-way reconciliation (3-number control total)

- **Ops delivered:** 8 unique orders, **INR 1,15,000** (duplicate `ORD-104` removed; cancelled `ORD-106` excluded)
- **Finance billed:** 7 invoices, **INR 1,06,000**
- **Explained bridge:** unbilled `ORD-109` (INR 8,000) + `ORD-105` amount mismatch (INR 1,000) = **INR 9,000**
- **Unexplained variance:** **INR 0 (RECONCILED)**

## How to run

```bash
pip install -r requirements.txt
python 03_Python/mis_pipeline.py
```

This regenerates `05_Excel_Output/NammaSwift_Nov2026_MIS_Report.xlsx` from the CSVs. Run it from the repository root so the relative `01_Raw_Data` and `05_Excel_Output` paths resolve.

To try the SQL, load the three CSVs into PostgreSQL as `raw_orders`, `finance_invoices` and `city_targets`, then run `02_SQL/reconciliation_and_kpis.sql`.

`06_Executive_Delivery/bluf_email_template.txt` is a ready-to-adapt BLUF email that states the same findings for a leadership audience. It is a template, not a sent message.

## Skills demonstrated

Excel reporting with live `SUMIFS` / `COUNTIFS` / `IFERROR` formulas, number formats, freeze panes, conditional formatting and a native column chart · operations-vs-finance reconciliation and a 3-number control total · data cleaning (duplicates, text currency, padded city names, cancelled rows) · SQL (CTEs, `FULL OUTER JOIN`, `ROW_NUMBER()`, `DENSE_RANK()`, `DISTINCT ON`) · Python (pandas ETL, openpyxl workbook generation) · Power BI DAX measure design (including Indian FY YTD) · executive BLUF communication

## Repository structure

```text
01_Raw_Data/raw_orders.csv
01_Raw_Data/finance_invoices.csv
01_Raw_Data/city_targets.csv
02_SQL/reconciliation_and_kpis.sql
03_Python/mis_pipeline.py
04_PowerBI/dax_measures.dax
05_Excel_Output/NammaSwift_Nov2026_MIS_Report.xlsx
06_Executive_Delivery/bluf_email_template.txt
requirements.txt
```

---
**Author: Vasanth M**, Data Analyst, Bengaluru · [GitHub](https://github.com/Fjiolla-Fjj)
