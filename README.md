# NammaSwift Logistics: Karnataka MIS Reporting & Ops-vs-Finance Reconciliation

An end-to-end **MIS reporting** project for a fictional Karnataka logistics company, NammaSwift Logistics. It takes a messy Operations ERP export (**1,230 rows, 1,200 orders, 5 cities, Sep to Nov 2026**) and a Finance invoice ledger (**1,047 invoices**), cleans and de-duplicates the orders, reconciles Operations against Finance to **zero unexplained variance**, and produces a **formula-driven Excel MIS pack** built on Excel Tables. The same logic is implemented three times (pandas, Excel formulas, DuckDB SQL) and a script checks that all three agree.

![Executive summary](images/01_executive_summary.png)

> The company and data are fictional. `scripts/generate_data.py` creates the data with a fixed seed and plants known data-quality problems and Finance exceptions, so every count below can be checked.

## Business problem
The Karnataka regional head needs a monthly Operations & Finance pack for five hubs (**Bengaluru, Mysuru, Hubballi, Mangaluru, Belagavi**) that answers:
1. Did each city hit its monthly revenue plan, and what is the operating margin after COGS and fixed OpEx?
2. Which hubs miss the **95% delivery SLA** (delivered within 2 calendar days), and is it getting worse?
3. Does revenue that Operations delivered match what Finance invoiced? If not, can every rupee of difference be explained?
4. How clean is the ERP export, and what was done about each problem?

## Dataset
| File | Rows | Contents |
|---|---:|---|
| `data/raw/orders_raw.csv` | 1,230 | ERP export: order id, order date, delivery date, city, status, amount |
| `data/raw/finance_invoices.csv` | 1,047 | Finance ledger: invoice no, order id, invoice date, amount |
| `data/reference/city_targets.csv` | 15 | Monthly revenue plan per city (5 cities x 3 months) |
| `data/reference/city_assumptions.csv` | 5 | COGS % and fixed OpEx per month for each city |
| `data/reference/kpi_parameters.csv` | 2 | SLA days (2) and SLA target (95%) |
| `data/generation_manifest.json` | | Seed and the exact number of each planted issue |

Unique orders by status: 1,061 Delivered, 77 Cancelled, 62 RTO (returned to origin). Revenue counts only Delivered orders with a valid amount (1,053 orders).

### Planted data-quality issues (all found)
| Issue in the ERP export | Rows | Action |
|---|---:|---|
| Exact duplicate rows (re-export) | 30 | Removed, first copy kept |
| City with extra spaces or wrong case (` mysuru `, `BENGALURU`) | 40 | Trimmed and title-cased |
| City under an old name (Bangalore, Mysore, Hubli, Mangalore, Belgaum) | 30 | Mapped to the current name |
| Amount stored as text (`INR 12340`, `INR 12,340`) | 45 | Stripped `INR` and commas, converted to number |
| Delivered order with no delivery date | 14 | Revenue kept; SLA counted as not met ("Unverified") |
| Delivery date before order date | 6 | Revenue kept; TAT blanked; SLA counted as not met |
| Zero amount | 4 | Quarantined: out of revenue, SLA and reconciliation |
| Negative amount | 4 | Quarantined |

### Planted Finance exceptions
| Exception | Count | What happened |
|---|---:|---|
| Unbilled in Finance | 18 orders | Delivered, never invoiced |
| Amount mismatch | 22 orders | Invoiced 2%, 5% or 10% below the order value (discounts) |
| Invoice not in Ops | 5 invoices | Invoice for an order id that Operations has no record of |
| Duplicate invoice | 7 orders | Same order invoiced twice |

## Approach
```mermaid
flowchart LR
  G[generate_data.py<br/>seed 2026] --> R[Raw CSVs<br/>orders + invoices]
  R --> P[mis_pipeline.py<br/>pandas: clean, dedupe,<br/>reconcile, KPIs]
  P --> X[Excel MIS pack<br/>Tables + live formulas]
  R --> S[run_sql.py<br/>DuckDB SQL]
  P --> V{verify_outputs.py}
  X --> V
  S --> V
  P --> E[BLUF email<br/>reports/]
```
1. **Generate** (`scripts/generate_data.py`): seeded, reproducible data; writes the manifest of planted issues.
2. **Clean and reconcile** (`scripts/mis_pipeline.py`, pandas): de-duplicate, standardise cities, parse amounts and dates, compute turnaround (TAT) and SLA flags, quarantine invalid amounts, then outer-join Operations to Finance at order level and classify every difference.
3. **Excel MIS pack** (written by the same script with openpyxl): clean data as Excel Tables, every KPI a live formula with structured references, assumptions in input cells.
4. **SQL** (`sql/*.sql`, run by `scripts/run_sql.py`): the cleaning, reconciliation and KPI logic again in **DuckDB SQL**, plus business queries.
5. **Verify** (`scripts/verify_outputs.py`): 84 checks that the Excel values (after recalculation) and the SQL results equal the pandas results, and that every planted issue was found.

## Excel MIS pack
`excel/NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx`, 10 sheets and 2,567 formulas:

| Sheet | Contents |
|---|---|
| Executive_Summary | City scorecard with a **month filter** (All, Sep, Oct, Nov): target, actual, attainment, variance, delivered and on-time orders, SLA %, COGS, gross profit, fixed OpEx, operating profit, margin. Two charts and the reconciliation status |
| City_Month | All 15 city x month rows (`tblCityMonth`) |
| Monthly_Trend | Karnataka totals by month, revenue vs target column chart, SLA vs target line chart, Finance billed by invoice month |
| Reconciliation | 3-number control total, explained bridge by exception type, audit status, list of all 52 exceptions |
| Data_Quality | Each issue, rows found, rows planted, PASS/CHECK, detection rule and action |
| Assumptions | SLA days, SLA target, COGS %, fixed OpEx, monthly targets (yellow input cells, named `SLA_Days`, `SLA_Target`, tables `tblAssumptions`, `tblTargets`) |
| Clean_Orders | `tblOrders`, 1,200 cleaned orders; `SLA_Flag` is a live formula on `SLA_Days` |
| Finance_Invoices / Recon_Detail | `tblInvoices` as received; `tblRecon`, one row per order id from either side |

Design choices:
- **No hardcoded constants in formulas.** COGS % and OpEx come from `tblAssumptions` with `INDEX`/`MATCH`; SLA uses the named cells. Change an input and the whole pack recalculates.
- **Structured references, not fixed ranges**, for example `=SUMIFS(tblOrders[Amount_INR],tblOrders[City],$A7,tblOrders[Month],MonthCrit,tblOrders[Revenue_Flag],1)`. New rows added to a table are picked up automatically.
- Conditional formatting flags SLA below target, negative variance and attainment below 100%.
- The file is saved with calculated values (recalculated in LibreOffice), so it shows numbers even in viewers that do not calculate.

![Monthly trend](images/02_monthly_trend.png)

## Key findings (verified)
All figures below are the same in pandas, the Excel formulas and the DuckDB SQL.

**Sep to Nov 2026 by city**
| City | Target (INR) | Actual (INR) | Attainment | Delivered orders | Delivery SLA | Operating profit (INR) | Op margin |
|---|---:|---:|---:|---:|---:|---:|---:|
| Bengaluru | 30,20,000 | 30,18,740 | 100.0% | 417 | 97.6% | 3,67,496 | 12.2% |
| Mysuru | 10,00,000 | 9,66,830 | 96.7% | 155 | 94.2% | 1,12,395 | 11.6% |
| Hubballi | 10,50,000 | 10,57,360 | 100.7% | 174 | **78.2%** | 85,076 | 8.0% |
| Mangaluru | 9,90,000 | 11,24,290 | 113.6% | 167 | 91.0% | 1,68,473 | 15.0% |
| Belagavi | 7,55,000 | 7,09,360 | 94.0% | 140 | 88.6% | 45,370 | 6.4% |
| **Total** | **68,15,000** | **68,76,580** | **100.9%** | **1,053** | **91.6%** | **7,78,810** | **11.3%** |

**By month (Karnataka)**
| Month | Target (INR) | Actual (INR) | Attainment | SLA | Op margin |
|---|---:|---:|---:|---:|---:|
| Sep 2026 | 22,45,000 | 23,67,500 | 105.5% | 92.5% | 12.0% |
| Oct 2026 | 23,25,000 | 23,59,400 | 101.5% | 92.1% | 12.1% |
| Nov 2026 | 22,45,000 | 21,49,680 | 95.8% | 90.2% | 9.7% |

What the numbers say:
1. **The quarter hit plan (100.9%) but the trend is down.** November revenue fell INR 2,09,720 from October and missed plan (95.8%); SLA slipped each month (92.5% to 90.2%).
2. **Hubballi is the problem hub.** Its SLA was the lowest in all three months, and in November it fell to **67.4%** (29 of 43 delivered orders on time). November revenue was 75.6% of plan and the hub made an **operating loss of INR 3,752** (use the month filter on Executive_Summary to see it).
3. **Only Bengaluru meets the 95% SLA** over the quarter (97.6%). Mysuru (94.2%) is just below it.
4. **Mangaluru over-delivered** (113.6% of plan, best margin at 15.0%); Belagavi has the thinnest margin (6.4%).

### Reconciliation proof (3-number control total, Sep to Nov)
| | INR | Count |
|---|---:|---:|
| 1. Ops delivered revenue | 68,76,580 | 1,053 orders |
| 2. Finance invoiced | 68,55,570 | 1,047 invoices |
| Gross variance (1 - 2) | +21,010 | |
| Unbilled in Finance | +96,950 | 18 |
| Amount mismatch (discounts) | +6,670 | 22 |
| Invoice not in Ops | -30,680 | 5 |
| Duplicate invoice | -51,930 | 7 |
| Total explained | +21,010 | 52 |
| **3. Unexplained variance** | **0 (RECONCILED)** | |

The other 1,006 orders match exactly. The net gap is only INR 21,010, but it hides INR 96,950 of revenue that was never billed and INR 82,610 of over-billing (duplicate invoices plus invoices with no order). A net-total check alone would miss both. `outputs/sql_top_exceptions.csv` lists the 10 largest exceptions for Finance to clear first.

![Reconciliation](images/03_reconciliation.png)
![Data-quality log](images/04_data_quality_log.png)
![City x month](images/05_city_month.png)

## SQL
`sql/` is written for **DuckDB** (`strftime`, `date_diff`, `regexp_replace`, `FULL OUTER JOIN`, window functions). `scripts/run_sql.py` loads the CSVs into an in-memory DuckDB database, runs the three files in order and saves each named query to `outputs/sql_*.csv`.

| File | Queries |
|---|---|
| `01_clean_orders.sql` | Duplicate audit, cleaned `clean_orders` table, count of each data-quality issue |
| `02_reconciliation.sql` | Order-level `recon` table, control total, bridge by exception type, top 10 exceptions |
| `03_kpis.sql` | City scorecard with `DENSE_RANK`, monthly trend with `LAG` month-on-month change, city-months below SLA target, worst first |

## Executive email
`reports/bluf_email_nov2026.txt` is generated by the pipeline from the verified numbers, in BLUF form (what happened, why, action), with the reconciliation proof. It is a template; it was not sent to anyone.

## How to run
```bash
pip install -r requirements.txt
python scripts/generate_data.py    # data/raw, data/reference, manifest (same output every run)
python scripts/mis_pipeline.py     # outputs/*.csv, excel/*.xlsx, reports/bluf_email_nov2026.txt
python scripts/run_sql.py          # DuckDB: outputs/sql_*.csv
# recalculate the workbook (Excel: open and save; or LibreOffice headless, see verify_outputs.py)
python scripts/verify_outputs.py   # 84 checks: Excel and SQL vs pandas, planted vs found
python scripts/render_images.py    # images/*.png (needs LibreOffice and poppler)
```

## Power BI and Power Query (untested)
- `power_bi/dax_measures.dax`: DAX **measure definitions only** for a star schema over the workbook tables (revenue, attainment, SLA, COGS by city, operating profit, Indian FY YTD with a 31 March year end, MoM change, reconciliation measures, an optional RLS rule). **They have not been run in Power BI, and no `.pbix` is included.**
- `power_query/clean_orders.m`: the order cleaning written as a Power Query (M) script, step for step like the Python. **Not tested in Excel or Power BI.** The verified implementation is the Python pipeline.

## Limitations
- The data is synthetic. Order volumes, amounts, targets and cost assumptions are made up and only meant to be plausible for a regional logistics business.
- COGS is a flat percentage of revenue per city; there are no cost line items.
- The workbook was calculated and checked in LibreOffice, not in Microsoft Excel. It uses only standard functions (`SUMIFS`, `COUNTIFS`, `INDEX`/`MATCH`, `IFERROR`, `DATE`) and Excel Tables, so it should behave the same in Excel. Screenshots are LibreOffice renderings, so fonts and chart styling may differ slightly from Excel.
- Invoices dated in December 2026 (INR 1,23,950, for late-November deliveries) are part of the reconciliation but fall outside the three month rows of the Finance-billed column on Monthly_Trend.

## Skills demonstrated
MIS reporting and KPI design · Ops-vs-Finance reconciliation with a 3-number control total and an explained bridge · data-quality auditing with a documented log · Excel (Excel Tables and structured references, named ranges, `SUMIFS`/`COUNTIFS`, `INDEX`/`MATCH`, data-validation month filter, conditional formatting, native charts, assumption-driven model) · SQL (DuckDB: CTEs, `FULL OUTER JOIN`, `DENSE_RANK`, `LAG`) · Python (pandas, openpyxl, reproducible data generation, automated cross-checks) · DAX measure design · executive BLUF communication

## Repository structure
```
data/raw/orders_raw.csv, finance_invoices.csv     raw inputs (synthetic)
data/reference/city_targets.csv, city_assumptions.csv, kpi_parameters.csv
data/generation_manifest.json                     seed and planted-issue counts
scripts/generate_data.py                          step 1: reproducible data
scripts/mis_pipeline.py                           step 2: clean, reconcile, Excel pack, email
scripts/run_sql.py                                step 3: DuckDB SQL
scripts/verify_outputs.py                         step 4: cross-checks
scripts/render_images.py                          step 5: README screenshots
sql/01_clean_orders.sql, 02_reconciliation.sql, 03_kpis.sql
excel/NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx   the MIS pack
outputs/*.csv                                     pandas and SQL results
reports/bluf_email_nov2026.txt                    leadership email
power_bi/dax_measures.dax                         DAX measures (untested, no .pbix)
power_query/clean_orders.m                        Power Query version (untested)
images/*.png                                      screenshots
```

---
**Author: Vasanth M**, Data Analyst, Bengaluru · [GitHub](https://github.com/Fjiolla-Fjj)
