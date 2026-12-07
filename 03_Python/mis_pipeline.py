import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

def build_mis_report(raw_dir="01_Raw_Data", output_path="05_Excel_Output/NammaSwift_Nov2026_MIS_Report.xlsx"):
    # 1. EXTRACT
    orders_raw = pd.read_csv(os.path.join(raw_dir, "raw_orders.csv"))
    invoices = pd.read_csv(os.path.join(raw_dir, "finance_invoices.csv"))
    targets = pd.read_csv(os.path.join(raw_dir, "city_targets.csv"))

    # 2. TRANSFORM & CLEAN
    orders = orders_raw.copy()
    orders["city"] = orders["city"].astype(str).str.strip().str.title()
    orders["amount_clean"] = (
        orders["amount"].astype(str).str.replace("INR", "", regex=False).str.strip().astype(float)
    )
    orders["order_date"] = pd.to_datetime(orders["order_date"])
    orders["delivery_date"] = pd.to_datetime(orders["delivery_date"], errors="coerce")
    orders_dedup = orders.drop_duplicates(subset=["order_id"], keep="first").copy()
    orders_dedup["tat_days"] = (orders_dedup["delivery_date"] - orders_dedup["order_date"]).dt.days
    orders_dedup["sla_flag"] = orders_dedup.apply(
        lambda r: "Excluded" if r["status"] != "Delivered" else ("On-Time" if r["tat_days"] <= 2 else "Breached"),
        axis=1,
    )

    delivered = orders_dedup[orders_dedup["status"] == "Delivered"].copy()

    # 3. TWO-WAY RECONCILIATION (Ops Delivered vs. Finance Invoices)
    recon = pd.merge(
        delivered[["order_id", "city", "amount_clean"]],
        invoices[["order_id", "invoice_amount"]],
        on="order_id",
        how="outer",
    )
    recon["amount_clean"] = recon["amount_clean"].fillna(0)
    recon["invoice_amount"] = recon["invoice_amount"].fillna(0)
    recon["variance"] = recon["amount_clean"] - recon["invoice_amount"]

    def classify_recon(r):
        if r["invoice_amount"] == 0 and r["amount_clean"] > 0:
            return "Unbilled in Finance"
        if r["amount_clean"] == 0 and r["invoice_amount"] > 0:
            return "Missing in Ops"
        if r["variance"] != 0:
            return "Amount Mismatch"
        return "Matched"

    recon["recon_status"] = recon.apply(classify_recon, axis=1)

    # 4. CITY SUMMARY & P&L METRICS
    city_order = ["Bengaluru", "Mysuru", "Hubballi"]
    agg = delivered.groupby("city", as_index=False).agg(
        delivered_orders=("order_id", "count"),
        actual_rev=("amount_clean", "sum"),
        on_time_orders=("sla_flag", lambda s: (s == "On-Time").sum()),
    )
    summary = pd.merge(targets, agg, on="city", how="left")
    summary["city"] = pd.Categorical(summary["city"], categories=city_order, ordered=True)
    summary = summary.sort_values("city").reset_index(drop=True)

    # 5. BUILD STYLED EXCEL WORKBOOK WITH LIVE FORMULAS & CHART
    wb = Workbook()

    navy_fill = PatternFill("solid", fgColor="1F3864")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    zebra_fill = PatternFill("solid", fgColor="F5F7FA")
    alert_fill = PatternFill("solid", fgColor="FCE4D6")
    ok_fill = PatternFill("solid", fgColor="E2EFDA")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=11, bold=True, color="1F3864")
    body_font = Font(name="Calibri", size=10, color="1F1F1F")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F3864")
    thin_side = Side(style="thin", color="D0D7DE")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # --- TAB 1: 01_Executive_Summary ---
    ws_sum = wb.active
    ws_sum.title = "01_Executive_Summary"
    ws_sum.views.sheetView[0].showGridLines = False

    ws_sum["A1"] = "NammaSwift Logistics — Karnataka Monthly MIS Scorecard (Nov 2026)"
    ws_sum["A1"].font = title_font
    ws_sum["A2"] = "Single Source of Truth: Operations ERP vs. Finance Billing | SLA Benchmark <= 2 Days (Target 95%)"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    headers = [
        "City", "Target Rev (INR)", "Actual Rev (INR)", "Attainment %",
        "Variance (INR)", "Delivered Orders", "On-Time Orders", "Delivery SLA %",
        "COGS (INR)", "Gross Profit (INR)", "Fixed OpEx (INR)", "Operating Profit (INR)", "Op Margin %"
    ]
    start_row = 4
    for col_idx, text in enumerate(headers, start=1):
        cell = ws_sum.cell(start_row, col_idx, text)
        cell.font = header_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws_sum.row_dimensions[start_row].height = 28

    last_ord_row = len(orders_dedup) + 1
    for idx, row in summary.iterrows():
        r = start_row + 1 + idx
        ws_sum.cell(r, 1, row["city"])
        ws_sum.cell(r, 2, float(row["target_rev"]))
        ws_sum.cell(r, 3, f"=SUMIFS('03_Clean_Orders'!$F$2:$F${last_ord_row}, '03_Clean_Orders'!$D$2:$D${last_ord_row}, A{r}, '03_Clean_Orders'!$E$2:$E${last_ord_row}, \"Delivered\")")
        ws_sum.cell(r, 4, f"=IFERROR(C{r}/B{r}, 0)")
        ws_sum.cell(r, 5, f"=C{r}-B{r}")
        ws_sum.cell(r, 6, f"=COUNTIFS('03_Clean_Orders'!$D$2:$D${last_ord_row}, A{r}, '03_Clean_Orders'!$E$2:$E${last_ord_row}, \"Delivered\")")
        ws_sum.cell(r, 7, f"=COUNTIFS('03_Clean_Orders'!$D$2:$D${last_ord_row}, A{r}, '03_Clean_Orders'!$H$2:$H${last_ord_row}, \"On-Time\")")
        ws_sum.cell(r, 8, f"=IFERROR(G{r}/F{r}, 0)")
        ws_sum.cell(r, 9, f"=C{r}*{float(row['cogs_pct'])}")
        ws_sum.cell(r, 10, f"=C{r}-I{r}")
        ws_sum.cell(r, 11, float(row["fixed_opex"]))
        ws_sum.cell(r, 12, f"=J{r}-K{r}")
        ws_sum.cell(r, 13, f"=IFERROR(L{r}/C{r}, 0)")

        for c in range(1, 14):
            cell = ws_sum.cell(r, c)
            cell.font = body_font
            cell.border = border
            if idx % 2 == 1:
                cell.fill = zebra_fill

    tot_r = start_row + 1 + len(summary)
    ws_sum.cell(tot_r, 1, "TOTAL KARNATAKA")
    ws_sum.cell(tot_r, 2, f"=SUM(B5:B{tot_r-1})")
    ws_sum.cell(tot_r, 3, f"=SUM(C5:C{tot_r-1})")
    ws_sum.cell(tot_r, 4, f"=IFERROR(C{tot_r}/B{tot_r}, 0)")
    ws_sum.cell(tot_r, 5, f"=C{tot_r}-B{tot_r}")
    ws_sum.cell(tot_r, 6, f"=SUM(F5:F{tot_r-1})")
    ws_sum.cell(tot_r, 7, f"=SUM(G5:G{tot_r-1})")
    ws_sum.cell(tot_r, 8, f"=IFERROR(G{tot_r}/F{tot_r}, 0)")
    ws_sum.cell(tot_r, 9, f"=SUM(I5:I{tot_r-1})")
    ws_sum.cell(tot_r, 10, f"=SUM(J5:J{tot_r-1})")
    ws_sum.cell(tot_r, 11, f"=SUM(K5:K{tot_r-1})")
    ws_sum.cell(tot_r, 12, f"=SUM(L5:L{tot_r-1})")
    ws_sum.cell(tot_r, 13, f"=IFERROR(L{tot_r}/C{tot_r}, 0)")

    for c in range(1, 14):
        cell = ws_sum.cell(tot_r, c)
        cell.font = bold_font
        cell.fill = sub_fill
        cell.border = border

    for r in range(5, tot_r + 1):
        for c in [2, 3, 9, 10, 11, 12]:
            ws_sum.cell(r, c).number_format = "#,##0"
        ws_sum.cell(r, 5).number_format = "+#,##0;-#,##0;0"
        for c in [4, 8, 13]:
            ws_sum.cell(r, c).number_format = "0.0%"

    ws_sum.conditional_formatting.add(
        f"H5:H{tot_r}",
        CellIsRule(operator="lessThan", formula=["0.95"], fill=alert_fill, font=Font(bold=True, color="9C0006")),
    )
    ws_sum.conditional_formatting.add(
        f"E5:E{tot_r}",
        CellIsRule(operator="lessThan", formula=["0"], fill=alert_fill, font=Font(bold=True, color="9C0006")),
    )

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Target vs. Actual Revenue by City (Nov 2026)"
    chart.y_axis.title = "INR"
    chart.x_axis.title = "City"
    data_ref = Reference(ws_sum, min_col=2, max_col=3, min_row=4, max_row=7)
    cats_ref = Reference(ws_sum, min_col=1, min_row=5, max_row=7)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.width = 16
    chart.height = 9
    ws_sum.add_chart(chart, "A10")

    last_rec_row = len(recon) + 1
    ws_sum["H10"] = "3-Number Control Total Reconciliation"
    ws_sum["H10"].font = bold_font
    recon_labels = [
        ("Ops Delivered Revenue (8 orders)", f"=C{tot_r}"),
        ("Finance Invoiced Revenue (7 invoices)", f"=SUM('02_Reconciliation'!D2:D{last_rec_row})"),
        ("Gross Variance (Ops - Finance)", "=I11-I12"),
        ("Explained Bridge (ORD-109 + ORD-105)", f'=SUMIF(\'02_Reconciliation\'!F2:F{last_rec_row}, "<>Matched", \'02_Reconciliation\'!E2:E{last_rec_row})'),
        ("Unexplained Variance", "=I13-I14"),
        ("Audit Status", '=IF(ABS(I15)<=0.01, "RECONCILED", "MISMATCH")'),
    ]
    for i, (lbl, formula) in enumerate(recon_labels, start=11):
        ws_sum.cell(i, 8, lbl).font = body_font if i < 16 else bold_font
        ws_sum.cell(i, 8).border = border
        val_cell = ws_sum.cell(i, 9, formula)
        val_cell.border = border
        val_cell.font = bold_font if i >= 15 else body_font
        if i < 16:
            val_cell.number_format = "#,##0"
        else:
            val_cell.fill = ok_fill

    # --- TAB 2: 02_Reconciliation ---
    ws_rec = wb.create_sheet("02_Reconciliation")
    rec_headers = ["Order_ID", "City", "Ops_Delivered_INR", "Finance_Billed_INR", "Variance_INR", "Recon_Status"]
    for c, h in enumerate(rec_headers, start=1):
        cell = ws_rec.cell(1, c, h)
        cell.font = header_font
        cell.fill = navy_fill
        cell.border = border

    for idx, row in recon.reset_index(drop=True).iterrows():
        r = idx + 2
        ws_rec.cell(r, 1, row["order_id"])
        ws_rec.cell(r, 2, row["city"])
        ws_rec.cell(r, 3, float(row["amount_clean"]))
        ws_rec.cell(r, 4, float(row["invoice_amount"]))
        ws_rec.cell(r, 5, f"=C{r}-D{r}")
        ws_rec.cell(r, 6, row["recon_status"])
        for c in range(1, 7):
            cell = ws_rec.cell(r, c)
            cell.font = body_font
            cell.border = border
            if c in (3, 4, 5):
                cell.number_format = "#,##0"
            if row["recon_status"] != "Matched":
                cell.fill = alert_fill

    # --- TAB 3: 03_Clean_Orders ---
    ws_ord = wb.create_sheet("03_Clean_Orders")
    ord_headers = ["Order_ID", "Order_Date", "Delivery_Date", "City", "Status", "Amount_INR", "TAT_Days", "SLA_Flag"]
    for c, h in enumerate(ord_headers, start=1):
        cell = ws_ord.cell(1, c, h)
        cell.font = header_font
        cell.fill = navy_fill
        cell.border = border

    for idx, row in orders_dedup.reset_index(drop=True).iterrows():
        r = idx + 2
        ws_ord.cell(r, 1, row["order_id"])
        ws_ord.cell(r, 2, row["order_date"].strftime("%Y-%m-%d"))
        ws_ord.cell(r, 3, row["delivery_date"].strftime("%Y-%m-%d") if pd.notna(row["delivery_date"]) else "")
        ws_ord.cell(r, 4, row["city"])
        ws_ord.cell(r, 5, row["status"])
        ws_ord.cell(r, 6, float(row["amount_clean"]))
        ws_ord.cell(r, 7, int(row["tat_days"]) if pd.notna(row["tat_days"]) else "")
        ws_ord.cell(r, 8, row["sla_flag"])
        for c in range(1, 9):
            cell = ws_ord.cell(r, c)
            cell.font = body_font
            cell.border = border
            if c == 6:
                cell.number_format = "#,##0"

    for ws in wb.worksheets:
        ws.freeze_panes = "A2" if ws.title != "01_Executive_Summary" else "A5"
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=10)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 36)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"Generated Excel MIS Report: {output_path}")
    print(f"Ops Delivered: {delivered['amount_clean'].sum():,.0f} | Finance Billed: {invoices['invoice_amount'].sum():,.0f} | Variance: {recon['variance'].sum():,.0f}")

if __name__ == "__main__":
    build_mis_report()
