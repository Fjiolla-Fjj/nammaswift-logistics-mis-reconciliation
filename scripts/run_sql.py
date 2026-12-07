"""Run the SQL in sql/ on DuckDB (in memory) and save each named query to outputs/sql_<name>.csv.

Usage (from the repository root):
    pip install duckdb
    python scripts/run_sql.py
A query is saved when the line before it is a comment of the form `-- name: <name>`.
"""
import re
from pathlib import Path

import duckdb

ROOT = Path(__file__).resolve().parents[1]


def main():
    con = duckdb.connect()
    d = (ROOT / "data").as_posix()
    con.execute(f"CREATE TABLE raw_orders AS SELECT * FROM read_csv('{d}/raw/orders_raw.csv', all_varchar=true, header=true)")
    con.execute(f"CREATE TABLE finance_invoices AS SELECT * FROM read_csv('{d}/raw/finance_invoices.csv', header=true, "
                "columns={'invoice_no':'VARCHAR','order_id':'VARCHAR','invoice_date':'DATE','invoice_amount':'DOUBLE'})")
    con.execute(f"CREATE TABLE city_targets AS SELECT * FROM read_csv('{d}/reference/city_targets.csv', header=true, "
                "columns={'city':'VARCHAR','month':'VARCHAR','target_rev':'DOUBLE'})")
    con.execute(f"CREATE TABLE city_assumptions AS SELECT * FROM read_csv('{d}/reference/city_assumptions.csv', header=true)")
    con.execute(f"CREATE TABLE kpi_parameters AS SELECT parameter, CAST(value AS DOUBLE) AS value "
                f"FROM read_csv('{d}/reference/kpi_parameters.csv', header=true)")
    out = ROOT / "outputs"
    out.mkdir(exist_ok=True)
    for f in sorted((ROOT / "sql").glob("*.sql")):
        text = f.read_text()
        for stmt in [s.strip() for s in text.split(";") if s.strip()]:
            body = "\n".join(l for l in stmt.splitlines() if not l.strip().startswith("--")).strip()
            if not body:
                continue
            m = re.search(r"--\s*name:\s*(\w+)", stmt)
            res = con.execute(body)
            if m:
                df = res.df()
                df.to_csv(out / f"sql_{m.group(1)}.csv", index=False)
                print(f"\n== {f.name} :: {m.group(1)} ==")
                print(df.to_string(index=False))


if __name__ == "__main__":
    main()
