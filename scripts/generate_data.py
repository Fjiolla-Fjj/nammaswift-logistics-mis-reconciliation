"""Generate the fictional NammaSwift Logistics dataset (Karnataka, Sep-Nov 2026).

Everything is seeded, so running this script again produces byte-identical CSVs.
The data is synthetic. Data-quality problems and Finance exceptions are planted on
purpose at fixed counts, and those counts are written to data/generation_manifest.json
so the pipeline can prove it found every one of them.

Usage (from the repository root):
    python scripts/generate_data.py
"""
import json
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 2026
N_ORDERS = 1200
START, END = date(2026, 9, 1), date(2026, 11, 30)

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
REF = ROOT / "data" / "reference"

CITIES = ["Bengaluru", "Mysuru", "Hubballi", "Mangaluru", "Belagavi"]
CITY_WEIGHT = [0.40, 0.17, 0.15, 0.15, 0.13]
LEGACY_NAME = {"Bengaluru": "Bangalore", "Mysuru": "Mysore", "Hubballi": "Hubli",
               "Mangaluru": "Mangalore", "Belagavi": "Belgaum"}
# Probability that a delivery takes 1, 2, 3, 4, 5 days (per city, per month).
TAT_PROFILE = {
    "Bengaluru": [0.72, 0.27, 0.01, 0.00, 0.00],
    "Mysuru":    [0.62, 0.36, 0.02, 0.00, 0.00],
    "Mangaluru": [0.50, 0.44, 0.05, 0.01, 0.00],
    "Belagavi":  [0.45, 0.46, 0.06, 0.03, 0.00],
    "Hubballi":  [0.40, 0.46, 0.09, 0.04, 0.01],
}
HUBBALLI_NOV = [0.25, 0.40, 0.18, 0.12, 0.05]   # planned hub disruption story
MEAN_AMOUNT = {"Bengaluru": 6500, "Mysuru": 5200, "Hubballi": 5600, "Mangaluru": 6000, "Belagavi": 4900}
# Plan factor vs. expected revenue (fictional management targets).
PLAN_FACTOR = {"Bengaluru": 1.00, "Mysuru": 0.97, "Hubballi": 1.08, "Mangaluru": 0.95, "Belagavi": 1.02}
COGS_PCT = {"Bengaluru": 0.60, "Mysuru": 0.62, "Hubballi": 0.65, "Mangaluru": 0.61, "Belagavi": 0.64}
FIXED_OPEX = {"Bengaluru": 280000, "Mysuru": 85000, "Hubballi": 95000, "Mangaluru": 90000, "Belagavi": 70000}

# Planted data-quality issues (counted on unique orders, plus duplicate rows).
N_DUP_ROWS = 30
N_CITY_SPACING_CASE = 40
N_CITY_LEGACY = 30
N_INR_TEXT = 45
N_MISSING_DELIVERY = 14
N_DELIVERY_BEFORE_ORDER = 6
N_ZERO_AMOUNT = 4
N_NEGATIVE_AMOUNT = 4
# Planted Finance exceptions.
N_UNBILLED = 18
N_DISCOUNT = 22
N_ORPHAN_INVOICE = 5
N_DUPLICATE_INVOICE = 7


def main():
    rng = np.random.default_rng(SEED)
    days = (END - START).days + 1
    order_dates = sorted(START + timedelta(days=int(d)) for d in rng.integers(0, days, N_ORDERS))
    cities = rng.choice(CITIES, size=N_ORDERS, p=CITY_WEIGHT)
    status = rng.choice(["Delivered", "RTO", "Cancelled"], size=N_ORDERS, p=[0.88, 0.06, 0.06])

    rows = []
    for i in range(N_ORDERS):
        city, od, st = cities[i], order_dates[i], status[i]
        amt = float(np.clip(rng.lognormal(np.log(MEAN_AMOUNT[city]), 0.45), 800, 40000))
        amt = int(round(amt / 10) * 10)
        dd = None
        if st == "Delivered":
            prof = HUBBALLI_NOV if (city == "Hubballi" and od.month == 11) else TAT_PROFILE[city]
            dd = od + timedelta(days=int(rng.choice([1, 2, 3, 4, 5], p=prof)))
        rows.append({"order_id": f"ORD-{10001 + i}", "order_date": od.isoformat(),
                     "delivery_date": dd.isoformat() if dd else "", "city": city,
                     "status": st, "amount": str(amt)})
    df = pd.DataFrame(rows)

    # ---- plant data-quality issues on distinct, non-overlapping orders ----
    delivered_idx = df.index[df["status"] == "Delivered"].to_numpy()
    pool = rng.permutation(delivered_idx)
    take = lambda n, p=[0]: (p.__setitem__(0, p[0] + n), pool[p[0] - n:p[0]])[1]
    missing = take(N_MISSING_DELIVERY)
    before = take(N_DELIVERY_BEFORE_ORDER)
    zero = take(N_ZERO_AMOUNT)
    neg = take(N_NEGATIVE_AMOUNT)
    df.loc[missing, "delivery_date"] = ""
    for i in before:
        od = date.fromisoformat(df.at[i, "order_date"])
        df.at[i, "delivery_date"] = (od - timedelta(days=int(rng.integers(1, 4)))).isoformat()
    df.loc[zero, "amount"] = "0"
    for i in neg:
        df.at[i, "amount"] = "-" + df.at[i, "amount"]

    other = rng.permutation(np.setdiff1d(df.index.to_numpy(), np.concatenate([zero, neg])))
    spacing = other[:N_CITY_SPACING_CASE]
    legacy = other[N_CITY_SPACING_CASE:N_CITY_SPACING_CASE + N_CITY_LEGACY]
    inr = rng.permutation(np.setdiff1d(df.index.to_numpy(), np.concatenate([zero, neg])))[:N_INR_TEXT]
    styles = [lambda c: f" {c.lower()} ", lambda c: c.upper(), lambda c: f"{c}  ", lambda c: c.lower()]
    for k, i in enumerate(spacing):
        df.at[i, "city"] = styles[k % len(styles)](df.at[i, "city"])
    for i in legacy:
        df.at[i, "city"] = LEGACY_NAME[df.at[i, "city"]]
    for k, i in enumerate(inr):
        v = int(df.at[i, "amount"])
        df.at[i, "amount"] = f"INR {v:,}" if k % 2 else f"INR {v}"

    # ---- exact duplicate rows (ERP re-export) ----
    dup_src = rng.choice(df.index.to_numpy(), size=N_DUP_ROWS, replace=False)
    raw = pd.concat([df, df.loc[dup_src]]).sort_values(["order_date", "order_id"], kind="stable")
    raw.to_csv(RAW / "orders_raw.csv", index=False)

    # ---- Finance invoices for valid delivered orders ----
    valid = df[(df["status"] == "Delivered") & ~df.index.isin(np.concatenate([zero, neg]))].copy()
    valid["amt"] = valid["amount"].str.replace("INR", "").str.replace(",", "").str.strip().astype(int)
    vpool = rng.permutation(valid.index.to_numpy())
    unbilled = vpool[:N_UNBILLED]
    discount = vpool[N_UNBILLED:N_UNBILLED + N_DISCOUNT]
    dupinv = vpool[N_UNBILLED + N_DISCOUNT:N_UNBILLED + N_DISCOUNT + N_DUPLICATE_INVOICE]
    inv = []
    for i, r in valid.iterrows():
        if i in unbilled:
            continue
        inv_date = r["delivery_date"] or (date.fromisoformat(r["order_date"]) + timedelta(days=2)).isoformat()
        if inv_date < r["order_date"]:
            inv_date = r["order_date"]
        amt = r["amt"]
        if i in discount:
            amt = int(round(amt * (1 - rng.choice([0.02, 0.05, 0.10])) / 10) * 10)
        inv.append({"order_id": r["order_id"], "invoice_date": inv_date, "invoice_amount": amt})
        if i in dupinv:
            inv.append({"order_id": r["order_id"], "invoice_date": inv_date, "invoice_amount": amt})
    for k in range(N_ORPHAN_INVOICE):
        d = START + timedelta(days=int(rng.integers(0, days)))
        inv.append({"order_id": f"ORD-{19001 + k}", "invoice_date": d.isoformat(),
                    "invoice_amount": int(rng.integers(150, 900)) * 10})
    invoices = pd.DataFrame(inv).sort_values(["invoice_date", "order_id"], kind="stable").reset_index(drop=True)
    invoices.insert(0, "invoice_no", [f"INV-26-{n:05d}" for n in range(1, len(invoices) + 1)])
    invoices.to_csv(RAW / "finance_invoices.csv", index=False)

    # ---- reference data: plan targets and cost assumptions ----
    months = ["2026-09", "2026-10", "2026-11"]
    month_days = {"2026-09": 30, "2026-10": 31, "2026-11": 30}
    tgt = []
    for c, w in zip(CITIES, CITY_WEIGHT):
        for m in months:
            expected = N_ORDERS * month_days[m] / days * w * 0.88 * MEAN_AMOUNT[c] * 1.1
            tgt.append({"city": c, "month": m, "target_rev": int(round(expected * PLAN_FACTOR[c] / 5000) * 5000)})
    pd.DataFrame(tgt).to_csv(REF / "city_targets.csv", index=False)
    pd.DataFrame([{"city": c, "cogs_pct": COGS_PCT[c], "fixed_opex_per_month": FIXED_OPEX[c]} for c in CITIES]) \
        .to_csv(REF / "city_assumptions.csv", index=False)
    pd.DataFrame([{"parameter": "sla_days", "value": 2, "description": "Delivered within this many calendar days counts as on time"},
                  {"parameter": "sla_target", "value": 0.95, "description": "Share of delivered orders that must be on time"}]) \
        .to_csv(REF / "kpi_parameters.csv", index=False)

    manifest = {
        "seed": SEED, "unique_orders": N_ORDERS, "raw_rows": len(raw),
        "planted_data_quality": {
            "duplicate_rows": N_DUP_ROWS, "city_spacing_or_case": N_CITY_SPACING_CASE,
            "city_legacy_name": N_CITY_LEGACY, "amount_with_inr_text": N_INR_TEXT,
            "delivered_missing_delivery_date": N_MISSING_DELIVERY,
            "delivery_before_order_date": N_DELIVERY_BEFORE_ORDER,
            "zero_amount": N_ZERO_AMOUNT, "negative_amount": N_NEGATIVE_AMOUNT},
        "planted_finance_exceptions": {
            "unbilled_in_finance": N_UNBILLED, "amount_mismatch": N_DISCOUNT,
            "invoice_not_in_ops": N_ORPHAN_INVOICE, "duplicate_invoice": N_DUPLICATE_INVOICE},
        "invoice_rows": len(invoices),
    }
    (ROOT / "data" / "generation_manifest.json").write_text(json.dumps(manifest, indent=2) + "\n")
    print(json.dumps(manifest, indent=2))


if __name__ == "__main__":
    main()
