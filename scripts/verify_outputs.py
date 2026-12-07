"""Cross-check the three implementations: pandas (outputs/*.csv), Excel formulas, DuckDB SQL.

Usage (from the repository root), after mis_pipeline.py and run_sql.py:
    python scripts/verify_outputs.py
The workbook must contain calculated values. mis_pipeline.py writes formulas only, so
recalculate first: open and save it in Excel, or run LibreOffice headless, e.g.
    soffice --headless --convert-to xlsx --outdir excel excel/NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx
Exits with an error if any figure differs by more than 0.5 INR (or 0.0001 for ratios).
"""
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs"
XLSX = ROOT / "excel" / "NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx"
CITIES = ["Bengaluru", "Mysuru", "Hubballi", "Mangaluru", "Belagavi"]
fails = []


def check(label, a, b, tol=0.5):
    ok = a is not None and b is not None and abs(float(a) - float(b)) <= tol
    print(f"{'PASS' if ok else 'FAIL'}  {label}: {a} vs {b}")
    if not ok:
        fails.append(label)


def main():
    k = pd.read_csv(OUT / "kpi_city_month.csv", dtype={"Month": str})
    city = k.groupby("City")[["Target_INR", "Actual_INR", "Delivered", "On_Time", "Operating_Profit_INR"]].sum()
    month = k.groupby("Month")[["Target_INR", "Actual_INR", "Delivered", "On_Time"]].sum()
    rs = pd.read_csv(OUT / "reconciliation_summary.csv").set_index("Status")
    dq = pd.read_csv(OUT / "data_quality_log.csv").set_index("Manifest_Key")

    wb = load_workbook(XLSX, data_only=True)
    e = wb["Executive_Summary"]
    if e["C12"].value is None:
        sys.exit("Workbook has no calculated values. Recalculate it first (see docstring).")
    print("--- Excel vs pandas ---")
    check("Excel month selector is 'All'", 1 if e["B4"].value == "All" else 0, 1)
    for r, c in enumerate(CITIES, start=7):
        assert e[f"A{r}"].value == c
        check(f"{c} actual revenue", e[f"C{r}"].value, city.loc[c, "Actual_INR"])
        check(f"{c} target", e[f"B{r}"].value, city.loc[c, "Target_INR"])
        check(f"{c} delivered orders", e[f"F{r}"].value, city.loc[c, "Delivered"])
        check(f"{c} on-time orders", e[f"G{r}"].value, city.loc[c, "On_Time"])
        check(f"{c} operating profit", e[f"L{r}"].value, city.loc[c, "Operating_Profit_INR"], tol=1)
    check("Total revenue", e["C12"].value, k["Actual_INR"].sum())
    check("Total SLA %", e["H12"].value, k["On_Time"].sum() / k["Delivered"].sum(), tol=1e-4)
    mt = wb["Monthly_Trend"]
    for r in range(4, 7):
        m = mt[f"A{r}"].value
        check(f"{m} revenue", mt[f"C{r}"].value, month.loc[m, "Actual_INR"])
        check(f"{m} on-time", mt[f"F{r}"].value, month.loc[m, "On_Time"])
    rc = wb["Reconciliation"]
    check("Ops control total", rc["B4"].value, rs["Variance_INR"].sum() + rc["B5"].value)
    for r in range(9, 13):
        s = rc[f"A{r}"].value
        check(f"Bridge {s} INR", rc[f"B{r}"].value, rs.loc[s, "Variance_INR"])
        check(f"Bridge {s} count", rc[f"C{r}"].value, rs.loc[s, "Orders"])
    check("Unexplained variance", rc["B14"].value, 0)
    check("Audit status RECONCILED", 1 if rc["B17"].value == "RECONCILED" else 0, 1)
    d = wb["Data_Quality"]
    for r in range(5, 13):
        check(f"DQ check {d[f'A{r}'].value}", 1 if d[f"D{r}"].value == "PASS" else 0, 1)

    print("--- SQL (DuckDB) vs pandas ---")
    sc = pd.read_csv(OUT / "sql_city_scorecard.csv").set_index("city")
    for c in CITIES:
        check(f"SQL {c} revenue", sc.loc[c, "actual_inr"], city.loc[c, "Actual_INR"])
        check(f"SQL {c} delivered", sc.loc[c, "delivered"], city.loc[c, "Delivered"])
        check(f"SQL {c} SLA %", sc.loc[c, "sla_pct"], round(100 * city.loc[c, "On_Time"] / city.loc[c, "Delivered"], 1), tol=0.05)
    ct = pd.read_csv(OUT / "sql_control_total.csv").iloc[0]
    check("SQL ops control total", ct["ops_delivered_inr"], rc["B4"].value)
    check("SQL finance control total", ct["finance_invoiced_inr"], rc["B5"].value)
    check("SQL unexplained", ct["unexplained_inr"], 0)
    br = pd.read_csv(OUT / "sql_recon_bridge.csv").set_index("status")
    for s in rs.index:
        check(f"SQL bridge {s}", br.loc[s, "variance_inr"], rs.loc[s, "Variance_INR"])
    sq = pd.read_csv(OUT / "sql_dq_issue_counts.csv").iloc[0]
    dup = pd.read_csv(OUT / "sql_dq_duplicate_rows.csv").iloc[0]["duplicate_rows"]
    check("SQL duplicate rows", dup, dq.loc["duplicate_rows", "Rows_Found"])
    for key in dq.index.drop("duplicate_rows"):
        check(f"SQL {key}", sq[key], dq.loc[key, "Rows_Found"])

    print(f"\n{'ALL CHECKS PASSED' if not fails else str(len(fails)) + ' CHECK(S) FAILED'}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
