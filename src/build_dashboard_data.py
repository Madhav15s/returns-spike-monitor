"""Build dashboard/data.js for the HTML dashboard from the Power BI export tables.

Run after export_powerbi.py:
    python src/build_dashboard_data.py powerbi dashboard/data.js
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import pandas as pd


def main(pbi: str, out: str) -> None:
    d = Path(pbi)
    fs = pd.read_csv(d / "fact_sales.csv", dtype={"StockCode": str}, parse_dates=["week"])
    fpw = pd.read_csv(d / "fact_product_week.csv", dtype={"StockCode": str, "queue": str},
                      parse_dates=["week"])
    log = pd.read_csv(d / "anomaly_log.csv", dtype={"StockCode": str}, parse_dates=["week"])
    prod = pd.read_csv(d / "dim_product.csv", dtype={"StockCode": str})

    weeks = sorted(fs["week"].unique())
    widx = {w: i for i, w in enumerate(weeks)}
    week_str = [pd.Timestamp(w).strftime("%Y-%m-%d") for w in weeks]

    # slice cube: week x country x cohort x high_returner -> sold, returned
    cube = (fs.groupby(["week", "Country", "cohort", "high_returner"])[["sold", "returned"]]
              .sum().reset_index())
    countries = (fs.groupby("Country")["sold"].sum().sort_values(ascending=False).index.tolist())
    cidx = {c: i for i, c in enumerate(countries)}
    cohorts = ["New", "Repeat", "Guest"]
    hr = ["High-returner", "Other"]
    cube_rows = [[widx[r.week], cidx[r.Country], cohorts.index(r.cohort), hr.index(r.high_returner),
                  int(r.sold), int(r.returned)] for r in cube.itertuples()]

    # per-flag breakdown of the flagged week's returns by country and cohort
    flagged_keys = set(zip(log["StockCode"], log["week"]))
    fk = fs[[k in flagged_keys for k in zip(fs["StockCode"], fs["week"])]]
    by_c = (fk.groupby(["StockCode", "week", "Country"])["returned"].sum()
              .reset_index().query("returned > 0"))
    by_h = (fk.groupby(["StockCode", "week", "cohort"])["returned"].sum()
              .reset_index().query("returned > 0"))

    def brk(df, key, col):
        out: dict = {}
        for r in df.itertuples():
            out.setdefault((r.StockCode, r.week), []).append([getattr(r, col), int(r.returned)])
        return {k: sorted(v, key=lambda x: -x[1]) for k, v in out.items()}

    bc, bh = brk(by_c, None, "Country"), brk(by_h, None, "cohort")

    flags = []
    for r in log.itertuples():
        k = (r.StockCode, r.week)
        flags.append({
            "w": widx[r.week], "sc": r.StockCode, "d": r.Description,
            "sold": int(r.sold_units), "ret": int(r.returned_units),
            "rate": float(r._6), "base": float(r._7), "ex": int(r.excess_units),
            "z": float(r.z_score), "cust": int(r.returning_customers),
            "top": float(r._11), "hr": int(r.high_returner_customers),
            "cty": r.top_country, "q": r.queue,
            "byC": bc.get(k, [])[:6], "byH": bh.get(k, []),
        })

    # weekly series for every flagged product (for the drill-down chart)
    fp = fpw[fpw["StockCode"].isin(log["StockCode"].unique())]
    series = {}
    for sc, g in fp.groupby("StockCode"):
        sold = [0] * len(weeks); ret = [0] * len(weeks); base = [None] * len(weeks)
        for r in g.itertuples():
            i = widx.get(r.week)
            if i is None:
                continue
            sold[i] = int(r.sold); ret[i] = int(r.returned)
            base[i] = None if pd.isna(r.baseline_rate) else round(float(r.baseline_rate), 4)
        series[sc] = {"s": sold, "r": ret, "b": base}

    tested = int(fpw["tested"].sum())
    data = {
        "weeks": week_str, "countries": countries, "cohorts": cohorts, "hr": hr,
        "cube": cube_rows, "flags": flags, "series": series,
        "repeat": prod.loc[prod["repeat_anomaly"] == "Repeat", "StockCode"].tolist(),
        "tested": tested,
        "source": "UCI Online Retail II (Dec 2009 - Dec 2011), cleaned 1,021,130 lines",
    }
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    Path(out).write_text("window.RSM_DATA = " + json.dumps(data, separators=(",", ":")) + ";\n",
                         encoding="utf-8")
    print(f"weeks {len(weeks)} countries {len(countries)} cube rows {len(cube_rows)} "
          f"flags {len(flags)} series {len(series)} -> {out} "
          f"({Path(out).stat().st_size / 1e6:.2f} MB)")
    print("sold", sum(r[4] for r in cube_rows), "returned", sum(r[5] for r in cube_rows))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
