"""NammaSwift Karnataka MIS pipeline: clean -> dedupe -> reconcile -> Excel MIS pack.

Reads data/raw and data/reference, writes:
  outputs/*.csv                                  pandas results (used to verify Excel and SQL)
  excel/NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx formula-driven workbook (Excel Tables)
  reports/bluf_email_nov2026.txt                  leadership email with the verified numbers

Usage (from the repository root):
    python scripts/mis_pipeline.py
The workbook is written by openpyxl without cached values. Excel calculates it on open;
scripts/verify_outputs.py recalculates it with LibreOffice and checks it against pandas.
"""
import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
RAW, REF, OUT = ROOT / "data" / "raw", ROOT / "data" / "reference", ROOT / "outputs"
XLSX = ROOT / "excel" / "NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx"
CITIES = ["Bengaluru", "Mysuru", "Hubballi", "Mangaluru", "Belagavi"]
LEGACY = {"Bangalore": "Bengaluru", "Mysore": "Mysuru", "Hubli": "Hubballi",
          "Mangalore": "Mangaluru", "Belgaum": "Belagavi"}
STATUS_ORDER = ["Unbilled in Finance", "Amount mismatch", "Invoice not in Ops", "Duplicate invoice"]


# ----------------------------------------------------------------------------- clean
def load():
    raw = pd.read_csv(RAW / "orders_raw.csv", dtype=str, keep_default_na=False)
    inv = pd.read_csv(RAW / "finance_invoices.csv", dtype={"invoice_amount": float, "order_id": str})
    targets = pd.read_csv(REF / "city_targets.csv", dtype={"month": str})
    assump = pd.read_csv(REF / "city_assumptions.csv")
    params = pd.read_csv(REF / "kpi_parameters.csv").set_index("parameter")["value"].astype(float).to_dict()
    return raw, inv, targets, assump, params


def clean_orders(raw, sla_days):
    dq = []
    dedup = raw.drop_duplicates().reset_index(drop=True)
    n_dup = len(raw) - len(dedup)
    assert dedup["order_id"].is_unique, "non-identical rows share an order_id"
    dq.append(("Exact duplicate rows (ERP re-export)", n_dup, "duplicate_rows",
               "All six columns identical", "Removed; first copy kept"))

    c = dedup["city"].str.strip().str.replace(r"\s+", " ", regex=True).str.title()
    spacing = (dedup["city"] != c) & c.isin(CITIES)
    legacy = c.isin(LEGACY.keys())
    dq.append(("City with extra spaces or wrong case", int(spacing.sum()), "city_spacing_or_case",
               "Raw city differs from TRIM + PROPER", "Trimmed and title-cased"))
    dq.append(("City under old name (Bangalore, Mysore, Hubli, Mangalore, Belgaum)", int(legacy.sum()),
               "city_legacy_name", "Name in legacy mapping", "Mapped to current name"))
    city = c.replace(LEGACY)
    assert city.isin(CITIES).all(), sorted(set(city) - set(CITIES))

    inr = dedup["amount"].str.contains("INR")
    dq.append(("Amount stored as text with 'INR' / thousands comma", int(inr.sum()), "amount_with_inr_text",
               "Amount contains 'INR'", "Stripped 'INR' and commas, converted to number"))
    amount = dedup["amount"].str.replace("INR", "").str.replace(",", "").str.strip().astype(float)

    od = pd.to_datetime(dedup["order_date"])
    dd = pd.to_datetime(dedup["delivery_date"].replace("", None))
    delivered = dedup["status"] == "Delivered"
    missing = delivered & dd.isna()
    before = delivered & dd.notna() & (dd < od)
    dq.append(("Delivered order with no delivery date", int(missing.sum()), "delivered_missing_delivery_date",
               "Status Delivered and delivery date blank", "Revenue kept; SLA counted as not met (Unverified)"))
    dq.append(("Delivery date before order date", int(before.sum()), "delivery_before_order_date",
               "delivery_date < order_date", "Revenue kept; TAT blanked; SLA counted as not met (Unverified)"))
    zero, neg = amount == 0, amount < 0
    dq.append(("Zero amount", int(zero.sum()), "zero_amount", "Amount = 0",
               "Quarantined: excluded from revenue, SLA and reconciliation"))
    dq.append(("Negative amount", int(neg.sum()), "negative_amount", "Amount < 0",
               "Quarantined: excluded from revenue, SLA and reconciliation"))

    tat = (dd - od).dt.days.where(delivered & ~before)
    revenue_flag = (delivered & (amount > 0)).astype(int)
    notes = []
    for i in range(len(dedup)):
        n = []
        if spacing[i]: n.append("city spacing/case")
        if legacy[i]: n.append("legacy city name")
        if inr[i]: n.append("INR text amount")
        if missing[i]: n.append("missing delivery date")
        if before[i]: n.append("delivery before order")
        if zero[i] or neg[i]: n.append("invalid amount - quarantined")
        notes.append("; ".join(n))
    clean = pd.DataFrame({
        "Order_ID": dedup["order_id"], "Order_Date": od.dt.date, "Month": od.dt.strftime("%Y-%m"),
        "Delivery_Date": dd.dt.date.where(dd.notna(), None), "City": city, "Status": dedup["status"],
        "Amount_INR": amount, "TAT_Days": tat, "Revenue_Flag": revenue_flag, "DQ_Notes": notes})
    clean["SLA_Flag"] = [
        "n/a" if s != "Delivered" else ("Unverified" if pd.isna(t) else ("On-Time" if t <= sla_days else "Late"))
        for s, t in zip(clean["Status"], clean["TAT_Days"])]
    dq_df = pd.DataFrame(dq, columns=["Issue", "Rows_Found", "Manifest_Key", "Detection_Rule", "Action"])
    return clean, dq_df


# ----------------------------------------------------------------------------- reconcile
def reconcile(clean, inv):
    ops = clean[clean["Revenue_Flag"] == 1][["Order_ID", "City", "Month", "Amount_INR"]]
    fin = inv.groupby("order_id").agg(Finance_INR=("invoice_amount", "sum"),
                                      Invoice_Count=("invoice_no", "count"),
                                      Inv_Month=("invoice_date", lambda s: s.min()[:7])).reset_index()
    rec = ops.merge(fin, left_on="Order_ID", right_on="order_id", how="outer")
    rec["Order_ID"] = rec["Order_ID"].fillna(rec["order_id"])
    rec["City"] = rec["City"].fillna("Not in Ops")
    rec["Month"] = rec["Month"].fillna(rec["Inv_Month"])
    rec = rec.rename(columns={"Amount_INR": "Ops_INR"})
    rec["Ops_INR"] = rec["Ops_INR"].fillna(0)
    rec["Finance_INR"] = rec["Finance_INR"].fillna(0)
    rec["Invoice_Count"] = rec["Invoice_Count"].fillna(0).astype(int)

    def status(r):
        if r.Invoice_Count == 0: return "Unbilled in Finance"
        if r.Ops_INR == 0: return "Invoice not in Ops"
        if r.Invoice_Count > 1: return "Duplicate invoice"
        if r.Ops_INR != r.Finance_INR: return "Amount mismatch"
        return "Matched"
    rec["Status"] = rec.apply(status, axis=1)
    rec["Variance_INR"] = rec["Ops_INR"] - rec["Finance_INR"]
    rec = rec[["Order_ID", "City", "Month", "Ops_INR", "Finance_INR", "Invoice_Count", "Variance_INR", "Status"]]
    return rec.sort_values("Order_ID").reset_index(drop=True)


def kpis(clean, targets, assump, sla_days):
    base = clean[clean["Revenue_Flag"] == 1]
    g = base.groupby(["City", "Month"]).agg(Actual_INR=("Amount_INR", "sum"), Delivered=("Order_ID", "count"),
                                            On_Time=("TAT_Days", lambda s: int((s <= sla_days).sum()))).reset_index()
    t = targets.rename(columns={"city": "City", "month": "Month", "target_rev": "Target_INR"})
    k = t.merge(g, on=["City", "Month"], how="left").merge(
        assump.rename(columns={"city": "City", "cogs_pct": "COGS_Pct", "fixed_opex_per_month": "Fixed_OpEx"}), on="City")
    k["COGS_INR"] = k["Actual_INR"] * k["COGS_Pct"]
    k["Gross_Profit_INR"] = k["Actual_INR"] - k["COGS_INR"]
    k["Operating_Profit_INR"] = k["Gross_Profit_INR"] - k["Fixed_OpEx"]
    k["City"] = pd.Categorical(k["City"], CITIES, ordered=True)
    return k.sort_values(["Month", "City"]).reset_index(drop=True)


def summarise(k, group):
    s = k.groupby(group, observed=True)[["Target_INR", "Actual_INR", "Delivered", "On_Time", "COGS_INR",
                                         "Gross_Profit_INR", "Fixed_OpEx", "Operating_Profit_INR"]].sum()
    s["Attainment"] = s["Actual_INR"] / s["Target_INR"]
    s["SLA"] = s["On_Time"] / s["Delivered"]
    s["Op_Margin"] = s["Operating_Profit_INR"] / s["Actual_INR"]
    return s


# ----------------------------------------------------------------------------- excel helpers
NAVY = PatternFill("solid", fgColor="1F3864")
SUB = PatternFill("solid", fgColor="D9E1F2")
INPUT = PatternFill("solid", fgColor="FFF2CC")
RED = PatternFill("solid", fgColor="FCE4D6")
GREEN = PatternFill("solid", fgColor="E2EFDA")
HFONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True, color="1F3864")
TITLE = Font(bold=True, size=14, color="1F3864")
NOTE = Font(italic=True, size=9, color="595959")
BORDER = Border(*(Side(style="thin", color="D0D7DE"),) * 4)
INR, PCT = "#,##0", "0.0%"


def header(ws, row, cols, start=1):
    for j, h in enumerate(cols, start=start):
        c = ws.cell(row, j, h)
        c.font, c.fill, c.border = HFONT, NAVY, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def write_table(ws, name, df, start_row=1, start_col=1, formats=None, style="TableStyleMedium2"):
    """Write a DataFrame as an Excel Table. Values that start with '=' are formulas."""
    formats = formats or {}
    for j, col in enumerate(df.columns, start=start_col):
        ws.cell(start_row, j, col).font = Font(bold=True)
    for i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, v in enumerate(row, start=start_col):
            if v is None or (not isinstance(v, str) and pd.isna(v)):
                v = None
            c = ws.cell(i, j, v)
            if df.columns[j - start_col] in formats:
                c.number_format = formats[df.columns[j - start_col]]
    ref = f"{ws.cell(start_row, start_col).coordinate}:{ws.cell(start_row + len(df), start_col + len(df.columns) - 1).coordinate}"
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    return t


def widths(ws, w):
    for col, width in w.items():
        ws.column_dimensions[col].width = width


def landscape(ws, area):
    ws.print_area = area
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ----------------------------------------------------------------------------- workbook
def build_workbook(clean, inv, rec, dq, targets, assump, params, manifest):
    wb = Workbook()
    about = wb.active
    about.title = "About"
    names = ["Executive_Summary", "City_Month", "Monthly_Trend", "Reconciliation", "Data_Quality",
             "Assumptions", "Clean_Orders", "Finance_Invoices", "Recon_Detail"]
    ws = {n: wb.create_sheet(n) for n in names}

    # ---- Assumptions (inputs in yellow) ----
    a = ws["Assumptions"]
    a["A1"], a["A1"].font = "Assumptions and plan (inputs: change yellow cells, every report updates)", TITLE
    a["A3"], a["B3"], a["C3"] = "SLA days (on time if delivered within)", params["sla_days"], "days"
    a["A4"], a["B4"], a["C4"] = "SLA target (share of delivered orders on time)", params["sla_target"], ""
    a["B4"].number_format = PCT
    for c in ("B3", "B4"):
        a[c].fill = INPUT
    wb.defined_names["SLA_Days"] = DefinedName("SLA_Days", attr_text="Assumptions!$B$3")
    wb.defined_names["SLA_Target"] = DefinedName("SLA_Target", attr_text="Assumptions!$B$4")
    a["A6"], a["A6"].font = "City cost assumptions", BOLD
    write_table(a, "tblAssumptions", assump.rename(columns={"city": "City", "cogs_pct": "COGS_Pct",
                                                            "fixed_opex_per_month": "Fixed_OpEx_Month"}),
                start_row=7, formats={"COGS_Pct": PCT, "Fixed_OpEx_Month": INR})
    a["A14"], a["A14"].font = "Monthly revenue targets (plan)", BOLD
    write_table(a, "tblTargets", targets.rename(columns={"city": "City", "month": "Month", "target_rev": "Target_INR"}),
                start_row=15, formats={"Target_INR": INR})
    a["E6"], a["E6"].font = "Reporting months", BOLD
    months = sorted(clean["Month"].unique())
    write_table(a, "tblMonths", pd.DataFrame({"Month": months}), start_row=7, start_col=5)
    for r in list(range(8, 13)) + list(range(16, 31)):
        for col in "BC":
            if a[f"{col}{r}"].value is not None:
                a[f"{col}{r}"].fill = INPUT
    widths(a, {"A": 44, "B": 14, "C": 18, "E": 12})

    # ---- Clean_Orders (tblOrders) with live SLA_Flag column ----
    co = clean.copy()
    co["SLA_Flag"] = [f'=IF(F{i}<>"Delivered","n/a",IF(H{i}="","Unverified",IF(H{i}<=SLA_Days,"On-Time","Late")))'
                      for i in range(2, len(co) + 2)]
    co = co[["Order_ID", "Order_Date", "Month", "Delivery_Date", "City", "Status", "Amount_INR", "TAT_Days",
             "Revenue_Flag", "SLA_Flag", "DQ_Notes"]]
    write_table(ws["Clean_Orders"], "tblOrders", co,
                formats={"Order_Date": "yyyy-mm-dd", "Delivery_Date": "yyyy-mm-dd", "Amount_INR": INR})
    widths(ws["Clean_Orders"], {"A": 12, "B": 12, "C": 9, "D": 13, "E": 12, "F": 11, "G": 12, "H": 9,
                                "I": 13, "J": 11, "K": 34})
    ws["Clean_Orders"].freeze_panes = "A2"

    fi = inv.rename(columns={"invoice_no": "Invoice_No", "order_id": "Order_ID",
                             "invoice_date": "Invoice_Date", "invoice_amount": "Invoice_INR"})
    fi["Invoice_Date"] = pd.to_datetime(fi["Invoice_Date"]).dt.date
    write_table(ws["Finance_Invoices"], "tblInvoices", fi, formats={"Invoice_Date": "yyyy-mm-dd", "Invoice_INR": INR})
    widths(ws["Finance_Invoices"], {"A": 14, "B": 12, "C": 13, "D": 12})
    ws["Finance_Invoices"].freeze_panes = "A2"

    rd = rec.copy()
    rd["Variance_INR"] = [f"=D{i}-E{i}" for i in range(2, len(rd) + 2)]
    write_table(ws["Recon_Detail"], "tblRecon", rd, formats={"Ops_INR": INR, "Finance_INR": INR, "Variance_INR": INR})
    widths(ws["Recon_Detail"], {"A": 12, "B": 12, "C": 9, "D": 12, "E": 13, "F": 13, "G": 13, "H": 22})
    ws["Recon_Detail"].freeze_panes = "A2"

    # ---- Executive_Summary with month selector ----
    e = ws["Executive_Summary"]
    e.sheet_view.showGridLines = False
    e["A1"], e["A1"].font = "NammaSwift Logistics: Karnataka MIS Scorecard (Sep to Nov 2026)", TITLE
    e["A2"], e["A2"].font = "Fictional data. Revenue = delivered orders with a valid amount. On time = delivered within SLA_Days.", NOTE
    e["A4"], e["A4"].font = "Month filter:", BOLD
    e["B4"], e["B4"].fill = "All", INPUT
    dv = DataValidation(type="list", formula1='"All,' + ",".join(months) + '"', allow_blank=False)
    e.add_data_validation(dv)
    dv.add("B4")
    e["C4"], e["C4"].font = "(pick All or a month)", NOTE
    e["O4"] = '=IF($B$4="All","*",$B$4)'   # helper: SUMIFS criteria, column O is hidden
    e.column_dimensions["O"].hidden = True
    wb.defined_names["MonthCrit"] = DefinedName("MonthCrit", attr_text="Executive_Summary!$O$4")
    e["F4"], e["F4"].font = "Ops vs Finance:", BOLD
    e["G4"] = "=Reconciliation!B17"
    e["G4"].font = Font(bold=True, color="006100")
    e["G4"].alignment = Alignment(horizontal="left", indent=1)
    cols = ["City", "Target (INR)", "Actual Rev (INR)", "Attainment %", "Variance (INR)", "Delivered Orders",
            "On-Time Orders", "Delivery SLA %", "COGS (INR)", "Gross Profit (INR)", "Fixed OpEx (INR)",
            "Operating Profit (INR)", "Op Margin %"]
    header(e, 6, cols)
    for k, city in enumerate(CITIES):
        r = 7 + k
        e[f"A{r}"] = city
        e[f"B{r}"] = f"=SUMIFS(tblTargets[Target_INR],tblTargets[City],$A{r},tblTargets[Month],MonthCrit)"
        e[f"C{r}"] = f"=SUMIFS(tblOrders[Amount_INR],tblOrders[City],$A{r},tblOrders[Month],MonthCrit,tblOrders[Revenue_Flag],1)"
        e[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
        e[f"E{r}"] = f"=C{r}-B{r}"
        e[f"F{r}"] = f"=COUNTIFS(tblOrders[City],$A{r},tblOrders[Month],MonthCrit,tblOrders[Revenue_Flag],1)"
        e[f"G{r}"] = f'=COUNTIFS(tblOrders[City],$A{r},tblOrders[Month],MonthCrit,tblOrders[Revenue_Flag],1,tblOrders[SLA_Flag],"On-Time")'
        e[f"H{r}"] = f"=IFERROR(G{r}/F{r},0)"
        e[f"I{r}"] = f"=C{r}*INDEX(tblAssumptions[COGS_Pct],MATCH($A{r},tblAssumptions[City],0))"
        e[f"J{r}"] = f"=C{r}-I{r}"
        e[f"K{r}"] = f"=INDEX(tblAssumptions[Fixed_OpEx_Month],MATCH($A{r},tblAssumptions[City],0))*COUNTIFS(tblMonths[Month],MonthCrit)"
        e[f"L{r}"] = f"=J{r}-K{r}"
        e[f"M{r}"] = f"=IFERROR(L{r}/C{r},0)"
    t = 12
    e[f"A{t}"] = "TOTAL KARNATAKA"
    for col in "BCEFGIJKL":
        e[f"{col}{t}"] = f"=SUM({col}7:{col}11)"
    e[f"D{t}"], e[f"H{t}"], e[f"M{t}"] = f"=IFERROR(C{t}/B{t},0)", f"=IFERROR(G{t}/F{t},0)", f"=IFERROR(L{t}/C{t},0)"
    for r in range(7, 13):
        for j in range(1, 14):
            c = e.cell(r, j)
            c.border = BORDER
            c.number_format = PCT if j in (4, 8, 13) else ("+#,##0;-#,##0;0" if j == 5 else INR)
            if r == t:
                c.font, c.fill = BOLD, SUB
    e.conditional_formatting.add("H7:H12", FormulaRule(formula=["H7<SLA_Target"], fill=RED, font=Font(bold=True, color="9C0006")))
    e.conditional_formatting.add("H7:H12", FormulaRule(formula=["H7>=SLA_Target"], fill=GREEN))
    e.conditional_formatting.add("E7:E12", CellIsRule(operator="lessThan", formula=["0"], fill=RED, font=Font(bold=True, color="9C0006")))
    e.conditional_formatting.add("D7:D12", CellIsRule(operator="lessThan", formula=["1"], font=Font(bold=True, color="9C0006")))
    e["A13"], e["A13"].font = "Red SLA = below SLA_Target on the Assumptions sheet. Fixed OpEx = monthly OpEx x months selected.", NOTE
    widths(e, {"A": 18, **{c: 13 for c in "BCDEFGHIJKLM"}})
    e.freeze_panes = "B7"

    ch = BarChart(); ch.type = "col"; ch.title = "Target vs Actual Revenue by City (INR)"
    ch.add_data(Reference(e, min_col=2, max_col=3, min_row=6, max_row=11), titles_from_data=True)
    ch.set_categories(Reference(e, min_col=1, min_row=7, max_row=11))
    ch.y_axis.title = "INR"; ch.y_axis.numFmt = "#,##0"; ch.width, ch.height = 17, 8.5
    ch.y_axis.delete = False; ch.x_axis.delete = False
    e.add_chart(ch, "A15")
    ch2 = BarChart(); ch2.type = "col"; ch2.title = "Delivery SLA % by City (target on Assumptions)"
    ch2.add_data(Reference(e, min_col=8, min_row=6, max_row=11), titles_from_data=True)
    ch2.set_categories(Reference(e, min_col=1, min_row=7, max_row=11))
    ch2.y_axis.numFmt = "0%"; ch2.y_axis.scaling.min = 0.5; ch2.y_axis.scaling.max = 1.0
    ch2.width, ch2.height = 14, 8.5; ch2.legend = None
    ch2.y_axis.delete = False; ch2.x_axis.delete = False
    e.add_chart(ch2, "H15")
    landscape(e, "A1:M32")

    # ---- City_Month (all 15 city x month rows) ----
    cm = ws["City_Month"]
    cm["A1"], cm["A1"].font = "City x Month scorecard (all formulas)", TITLE
    cmcols = ["Month", "City", "Target_INR", "Actual_INR", "Attainment", "Delivered", "On_Time", "SLA_Pct",
              "COGS_INR", "Gross_Profit_INR", "Fixed_OpEx_INR", "Operating_Profit_INR", "Op_Margin"]
    rows = []
    r = 4
    for m in months:
        for city in CITIES:
            rows.append([m, city,
                f"=SUMIFS(tblTargets[Target_INR],tblTargets[City],B{r},tblTargets[Month],A{r})",
                f"=SUMIFS(tblOrders[Amount_INR],tblOrders[City],B{r},tblOrders[Month],A{r},tblOrders[Revenue_Flag],1)",
                f"=IFERROR(D{r}/C{r},0)",
                f"=COUNTIFS(tblOrders[City],B{r},tblOrders[Month],A{r},tblOrders[Revenue_Flag],1)",
                f'=COUNTIFS(tblOrders[City],B{r},tblOrders[Month],A{r},tblOrders[Revenue_Flag],1,tblOrders[SLA_Flag],"On-Time")',
                f"=IFERROR(G{r}/F{r},0)",
                f"=D{r}*INDEX(tblAssumptions[COGS_Pct],MATCH(B{r},tblAssumptions[City],0))",
                f"=D{r}-I{r}",
                f"=INDEX(tblAssumptions[Fixed_OpEx_Month],MATCH(B{r},tblAssumptions[City],0))",
                f"=J{r}-K{r}", f"=IFERROR(L{r}/D{r},0)"])
            r += 1
    fm = {c: INR for c in ["Target_INR", "Actual_INR", "COGS_INR", "Gross_Profit_INR", "Fixed_OpEx_INR", "Operating_Profit_INR"]}
    fm.update({"Attainment": PCT, "SLA_Pct": PCT, "Op_Margin": PCT})
    write_table(cm, "tblCityMonth", pd.DataFrame(rows, columns=cmcols), start_row=3, formats=fm)
    cm.conditional_formatting.add("H4:H18", FormulaRule(formula=["H4<SLA_Target"], fill=RED, font=Font(color="9C0006")))
    cm.conditional_formatting.add("E4:E18", CellIsRule(operator="lessThan", formula=["1"], font=Font(bold=True, color="9C0006")))
    widths(cm, {"A": 10, "B": 12, **{c: 14 for c in "CDEFGH"}, **{c: 21 for c in "IJKL"}, "M": 12})
    landscape(cm, "A1:M18")

    # ---- Monthly_Trend ----
    mt = ws["Monthly_Trend"]
    mt.sheet_view.showGridLines = False
    mt["A1"], mt["A1"].font = "Monthly trend, Karnataka total", TITLE
    header(mt, 3, ["Month", "Target (INR)", "Actual Rev (INR)", "Attainment %", "Delivered Orders", "On-Time Orders",
                   "Delivery SLA %", "Operating Profit (INR)", "Op Margin %", "Finance Billed (INR, by invoice month)"])
    for k, m in enumerate(months):
        r = 4 + k
        mt[f"A{r}"] = m
        mt[f"B{r}"] = f"=SUMIFS(tblCityMonth[Target_INR],tblCityMonth[Month],$A{r})"
        mt[f"C{r}"] = f"=SUMIFS(tblCityMonth[Actual_INR],tblCityMonth[Month],$A{r})"
        mt[f"D{r}"] = f"=IFERROR(C{r}/B{r},0)"
        mt[f"E{r}"] = f"=SUMIFS(tblCityMonth[Delivered],tblCityMonth[Month],$A{r})"
        mt[f"F{r}"] = f"=SUMIFS(tblCityMonth[On_Time],tblCityMonth[Month],$A{r})"
        mt[f"G{r}"] = f"=IFERROR(F{r}/E{r},0)"
        mt[f"H{r}"] = f"=SUMIFS(tblCityMonth[Operating_Profit_INR],tblCityMonth[Month],$A{r})"
        mt[f"I{r}"] = f"=IFERROR(H{r}/C{r},0)"
        mt[f"J{r}"] = (f'=SUMIFS(tblInvoices[Invoice_INR],tblInvoices[Invoice_Date],">="&DATE(LEFT($A{r},4),RIGHT($A{r},2),1),'
                     f'tblInvoices[Invoice_Date],"<"&DATE(LEFT($A{r},4),RIGHT($A{r},2)+1,1))')
    tr = 4 + len(months)
    mt[f"A{tr}"] = "TOTAL"
    for col in "BCEFHJ":
        mt[f"{col}{tr}"] = f"=SUM({col}4:{col}{tr - 1})"
    mt[f"D{tr}"], mt[f"G{tr}"], mt[f"I{tr}"] = f"=IFERROR(C{tr}/B{tr},0)", f"=IFERROR(F{tr}/E{tr},0)", f"=IFERROR(H{tr}/C{tr},0)"
    for r in range(4, tr + 1):
        for j in range(1, 11):
            c = mt.cell(r, j)
            c.border = BORDER
            c.number_format = PCT if j in (4, 7, 9) else INR
            if r == tr:
                c.font, c.fill = BOLD, SUB
    mt[f"A{tr + 1}"] = "Invoiced after Nov 2026 (late-Nov deliveries billed in Dec):"
    mt[f"J{tr + 1}"] = f"=SUM(tblInvoices[Invoice_INR])-J{tr}"
    mt[f"J{tr + 1}"].number_format = INR
    mt[f"A{tr + 1}"].font = NOTE
    mt.conditional_formatting.add(f"G4:G{tr}", FormulaRule(formula=["G4<SLA_Target"], fill=RED, font=Font(color="9C0006")))
    widths(mt, {"A": 10, **{c: 14 for c in "BCDEFGHI"}, "J": 20, "K": 11})
    mt["K3"] = "SLA Target"
    header(mt, 3, ["SLA Target"], start=11)
    for r in range(4, tr):
        mt[f"K{r}"] = "=SLA_Target"
        mt[f"K{r}"].number_format = PCT
        mt[f"K{r}"].border = BORDER
    lc = BarChart(); lc.type = "col"; lc.title = "Revenue vs Target by Month (INR)"
    lc.add_data(Reference(mt, min_col=2, max_col=3, min_row=3, max_row=tr - 1), titles_from_data=True)
    lc.set_categories(Reference(mt, min_col=1, min_row=4, max_row=tr - 1))
    lc.y_axis.numFmt = "#,##0"; lc.y_axis.scaling.min = 0; lc.width, lc.height = 16, 8
    lc.y_axis.delete = False; lc.x_axis.delete = False
    mt.add_chart(lc, "A11")
    lc2 = LineChart(); lc2.title = "Delivery SLA % by Month vs Target"
    lc2.add_data(Reference(mt, min_col=7, min_row=3, max_row=tr - 1), titles_from_data=True)
    lc2.add_data(Reference(mt, min_col=11, min_row=3, max_row=tr - 1), titles_from_data=True)
    for sr in lc2.series:
        sr.smooth = False
        sr.marker.symbol = "circle"
    lc2.set_categories(Reference(mt, min_col=1, min_row=4, max_row=tr - 1))
    lc2.y_axis.numFmt = "0%"; lc2.y_axis.scaling.min = 0.8; lc2.y_axis.scaling.max = 1.0
    lc2.width, lc2.height = 13, 8; lc2.legend.position = "b"
    lc2.y_axis.delete = False; lc2.x_axis.delete = False
    mt.add_chart(lc2, "G11")
    landscape(mt, "A1:K27")

    # ---- Reconciliation (3-number control total + bridge) ----
    rc = ws["Reconciliation"]
    rc.sheet_view.showGridLines = False
    rc["A1"], rc["A1"].font = "Operations vs Finance reconciliation (3-number control total)", TITLE
    header(rc, 3, ["Control total", "INR", "Count"])
    rc["A4"], rc["B4"], rc["C4"] = "1. Ops delivered revenue (valid amounts)", "=SUMIFS(tblOrders[Amount_INR],tblOrders[Revenue_Flag],1)", "=COUNTIFS(tblOrders[Revenue_Flag],1)"
    rc["A5"], rc["B5"], rc["C5"] = "2. Finance invoiced", "=SUM(tblInvoices[Invoice_INR])", "=COUNTA(tblInvoices[Invoice_No])"
    rc["A6"], rc["B6"] = "Gross variance (1 - 2)", "=B4-B5"
    header(rc, 8, ["Explained bridge, by exception type", "Variance INR", "Orders"])
    for k, s in enumerate(STATUS_ORDER):
        r = 9 + k
        rc[f"A{r}"] = s
        rc[f"B{r}"] = f'=SUMIFS(tblRecon[Variance_INR],tblRecon[Status],A{r})'
        rc[f"C{r}"] = f'=COUNTIFS(tblRecon[Status],A{r})'
    rc["A13"], rc["B13"], rc["C13"] = "Total explained", "=SUM(B9:B12)", "=SUM(C9:C12)"
    rc["A14"], rc["B14"] = "3. Unexplained variance (gross - explained)", "=B6-B13"
    rc["A15"], rc["B15"], rc["C15"] = "Check: variance on Matched rows", '=SUMIFS(tblRecon[Variance_INR],tblRecon[Status],"Matched")', '=COUNTIFS(tblRecon[Status],"Matched")'
    rc["A16"], rc["B16"] = "Check: Ops total in recon detail = control total 1", "=SUM(tblRecon[Ops_INR])-B4"
    rc["A17"], rc["B17"] = "Audit status", '=IF(AND(ABS(B14)<0.5,ABS(B15)<0.5,ABS(B16)<0.5),"RECONCILED","CHECK")'
    for r in range(4, 18):
        for j in (1, 2, 3):
            c = rc.cell(r, j)
            if r not in (7, 8):
                c.border = BORDER
            if j > 1:
                c.number_format = "+#,##0;-#,##0;0" if (j == 2 and r > 5) else "#,##0"
    for r in (6, 13, 14, 17):
        for j in (1, 2, 3):
            rc.cell(r, j).font, rc.cell(r, j).fill = BOLD, SUB
    rc.conditional_formatting.add("B17", CellIsRule(operator="equal", formula=['"RECONCILED"'], fill=GREEN, font=Font(bold=True, color="006100")))
    rc.conditional_formatting.add("B17", CellIsRule(operator="equal", formula=['"CHECK"'], fill=RED, font=Font(bold=True, color="9C0006")))
    rc["A19"], rc["A19"].font = "Sign: + means Ops > Finance (revenue not yet billed); - means Finance billed more than Ops delivered.", NOTE
    rc["A20"], rc["A20"].font = "Order-level detail is on Recon_Detail (tblRecon). Exceptions are listed below.", NOTE
    exc = rec[rec["Status"] != "Matched"].copy()
    exc["Status"] = pd.Categorical(exc["Status"], STATUS_ORDER, ordered=True)
    exc = exc.sort_values(["Status", "Order_ID"])
    exc["Status"] = exc["Status"].astype(str)
    write_table(rc, "tblExceptions", exc[["Status", "Order_ID", "City", "Month", "Ops_INR", "Finance_INR", "Invoice_Count", "Variance_INR"]],
                start_row=22, formats={"Ops_INR": INR, "Finance_INR": INR, "Variance_INR": "+#,##0;-#,##0;0"})
    widths(rc, {"A": 50, "B": 14, "C": 12, "D": 10, "E": 12, "F": 13, "G": 13, "H": 13})
    landscape(rc, "A1:C19")

    # ---- Data_Quality log ----
    d = ws["Data_Quality"]
    d["A1"], d["A1"].font = "Data-quality log: what was found and what was done", TITLE
    d["A2"], d["A2"].font = "Rows_Found is measured by the pipeline; Planted is what scripts/generate_data.py injected.", NOTE
    planted = manifest["planted_data_quality"]
    dql = dq.copy()
    dql["Planted"] = dql["Manifest_Key"].map(planted)
    dql["Check"] = [f'=IF(B{i}=C{i},"PASS","CHECK")' for i in range(5, 5 + len(dql))]
    dql = dql[["Issue", "Rows_Found", "Planted", "Check", "Detection_Rule", "Action"]]
    write_table(d, "tblDQ", dql, start_row=4)
    n = 4 + len(dql)
    d[f"A{n + 2}"], d[f"B{n + 2}"] = "Raw rows", len(clean) + int(dq.loc[0, "Rows_Found"])
    d[f"A{n + 3}"], d[f"B{n + 3}"] = "Unique orders after de-duplication", "=COUNTA(tblOrders[Order_ID])"
    d[f"A{n + 4}"], d[f"B{n + 4}"] = "Orders quarantined (invalid amount)", '=COUNTIFS(tblOrders[DQ_Notes],"*quarantined*")'
    d.conditional_formatting.add(f"D5:D{n}", CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN))
    d.conditional_formatting.add(f"D5:D{n}", CellIsRule(operator="notEqual", formula=['"PASS"'], fill=RED))
    widths(d, {"A": 64, "B": 12, "C": 10, "D": 9, "E": 38, "F": 58})
    for r in range(5, n + 1):
        d[f"D{r}"].alignment = Alignment(horizontal="center")
    landscape(d, f"A1:F{n + 4}")

    # ---- About ----
    about["A1"], about["A1"].font = "NammaSwift Logistics: Karnataka MIS pack, Sep to Nov 2026", TITLE
    lines = [
        "Fictional company and synthetic data, generated by scripts/generate_data.py (seed 2026). Built for a data/MIS analyst portfolio.",
        "",
        "Executive_Summary  City scorecard with a month selector (cell B4), 2 charts, reconciliation status",
        "City_Month         All 15 city x month rows (tblCityMonth)",
        "Monthly_Trend      Karnataka totals by month, 2 line charts",
        "Reconciliation     Ops vs Finance control total, explained bridge by exception type, exception list",
        "Data_Quality       Issues found in the raw ERP export, counts, and the action taken",
        "Assumptions        SLA days, SLA target, COGS %, fixed OpEx, monthly targets (inputs, yellow)",
        "Clean_Orders       tblOrders: cleaned, de-duplicated orders (SLA_Flag is a live formula)",
        "Finance_Invoices   tblInvoices: Finance ledger as received",
        "Recon_Detail       tblRecon: one row per order id from either side",
        "",
        "Every KPI is a formula on the Excel Tables; there are no pasted results. Change an assumption and the pack recalculates.",
    ]
    for i, line in enumerate(lines, start=3):
        about[f"A{i}"] = line
    about.column_dimensions["A"].width = 120
    wb.active = 1
    XLSX.parent.mkdir(exist_ok=True)
    wb.save(XLSX)


# ----------------------------------------------------------------------------- email
def inr(x):
    """Indian digit grouping: 1234567 -> 12,34,567."""
    s = f"{abs(round(x)):d}"
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        head = re.sub(r"(\d)(?=(\d{2})+$)", r"\1,", head)
        s = head + "," + tail
    return ("-" if x < 0 else "") + s


def write_email(k, rec, sla_target):
    nov = summarise(k[k["Month"] == "2026-11"], "City")
    tot = summarise(k.assign(All="All"), "All").loc["All"]
    nt = summarise(k[k["Month"] == "2026-11"].assign(All="All"), "All").loc["All"]
    by_m = summarise(k, "Month")
    worst = nov["SLA"].idxmin()
    w = nov.loc[worst]
    late = int(w["Delivered"] - w["On_Time"])
    below = [c for c in CITIES if nov.loc[c, "SLA"] < sla_target]
    miss = [c for c in CITIES if nov.loc[c, "Attainment"] < 1]
    ex = rec[rec["Status"] != "Matched"].groupby("Status")["Variance_INR"].agg(["count", "sum"])
    gross = rec["Variance_INR"].sum()
    def exl(s):
        unit = "invoices" if s == "Invoice not in Ops" else "orders"
        return f"{int(ex.loc[s, 'count'])} {unit}, INR {inr(ex.loc[s, 'sum'])}" if s in ex.index else "none"
    text = f"""Subject: [Monthly MIS] NammaSwift Karnataka | Nov 2026 | Rev INR {inr(nt['Actual_INR'])} ({nt['Attainment']:.1%} of plan) | SLA {nt['SLA']:.1%} vs {sla_target:.0%} target

Hi Leadership Team,

The reconciled Karnataka MIS pack for November 2026 is attached (NammaSwift_Karnataka_MIS_Sep-Nov2026.xlsx).

BLUF
1. What happened: November revenue was INR {inr(nt['Actual_INR'])} against a plan of INR {inr(nt['Target_INR'])} ({nt['Attainment']:.1%}), with an operating margin of {nt['Op_Margin']:.1%} (INR {inr(nt['Operating_Profit_INR'])}). Delivery SLA was {nt['SLA']:.1%} of delivered orders on time, against the {sla_target:.0%} target.
2. Why: {worst} had the lowest SLA in November at {w['SLA']:.1%} ({int(w['On_Time'])} of {int(w['Delivered'])} delivered orders on time, so {late} were late or had no valid delivery date). Cities below the SLA target in November: {', '.join(below) if below else 'none'}. Cities below revenue plan in November: {', '.join(miss) if miss else 'none'}.
3. Action needed: Operations to review {worst} hub dispatch and delivery-date capture this week. Finance to clear the billing exceptions below before month-end close.

Sep to Nov 2026 (quarter to date)
- Revenue INR {inr(tot['Actual_INR'])} vs plan INR {inr(tot['Target_INR'])} ({tot['Attainment']:.1%}); SLA {tot['SLA']:.1%}; operating margin {tot['Op_Margin']:.1%}
- By month, revenue: Sep INR {inr(by_m.loc['2026-09','Actual_INR'])}, Oct INR {inr(by_m.loc['2026-10','Actual_INR'])}, Nov INR {inr(by_m.loc['2026-11','Actual_INR'])}; SLA: Sep {by_m.loc['2026-09','SLA']:.1%}, Oct {by_m.loc['2026-10','SLA']:.1%}, Nov {by_m.loc['2026-11','SLA']:.1%}

Reconciliation, Sep to Nov (3-number control total)
- Ops delivered revenue: INR {inr(rec['Ops_INR'].sum())}
- Finance invoiced: INR {inr(rec['Finance_INR'].sum())}
- Gross variance: INR {inr(gross)}, fully explained by:
  - Unbilled in Finance: {exl('Unbilled in Finance')}
  - Amount mismatch (discounts): {exl('Amount mismatch')}
  - Invoice with no Ops order: {exl('Invoice not in Ops')}
  - Duplicate invoice: {exl('Duplicate invoice')}
- Unexplained variance: INR 0 (RECONCILED)

Regards,
MIS & Reporting Team
"""
    (ROOT / "reports" / "bluf_email_nov2026.txt").write_text(text)


def main():
    raw, inv, targets, assump, params = load()
    manifest = json.loads((ROOT / "data" / "generation_manifest.json").read_text())
    clean, dq = clean_orders(raw, params["sla_days"])
    rec = reconcile(clean, inv)
    k = kpis(clean, targets, assump, params["sla_days"])
    OUT.mkdir(exist_ok=True)
    dq.assign(Planted=dq["Manifest_Key"].map(manifest["planted_data_quality"])).to_csv(OUT / "data_quality_log.csv", index=False)
    k.to_csv(OUT / "kpi_city_month.csv", index=False, float_format="%.4f")
    rec[rec["Status"] != "Matched"].to_csv(OUT / "reconciliation_exceptions.csv", index=False)
    summ = rec.groupby("Status").agg(Orders=("Order_ID", "count"), Variance_INR=("Variance_INR", "sum")).reset_index()
    summ.to_csv(OUT / "reconciliation_summary.csv", index=False)
    build_workbook(clean, inv, rec, dq, targets, assump, params, manifest)
    write_email(k, rec, params["sla_target"])
    tot = summarise(k.assign(All="All"), "All").loc["All"]
    print(f"Raw rows {len(raw)} -> unique orders {len(clean)}; revenue orders {int(clean['Revenue_Flag'].sum())}")
    print(f"Revenue INR {tot['Actual_INR']:,.0f} vs target {tot['Target_INR']:,.0f} ({tot['Attainment']:.1%}); SLA {tot['SLA']:.1%}; op margin {tot['Op_Margin']:.1%}")
    print(f"Ops {rec['Ops_INR'].sum():,.0f} | Finance {rec['Finance_INR'].sum():,.0f} | gross variance {rec['Variance_INR'].sum():,.0f}")
    print(summ.to_string(index=False))
    print(f"Wrote {XLSX.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
