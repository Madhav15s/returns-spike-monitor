"""Export dashboard-ready tables (a small star schema) for Power BI.

Reuses the exact logic in monitor.py, so the dashboard and the Excel workbook agree.

Tables written to ./powerbi:
  fact_product_week.csv  one row per product x week: sold, returned, baseline, z, flag, queue
  fact_sales.csv         week x product x country x customer cohort: sold and returned units
  dim_product.csv        product description, flagged weeks, repeat-anomaly marker
  dim_week.csv           calendar: week start, month, year
  anomaly_log.csv        one row per flag with the drill-down fields and the queue

Run:  python src/export_powerbi.py data/online_retail_ii.csv powerbi
"""
from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
import monitor as m  # noqa: E402


def main(src: str, out: str) -> None:
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    df = m.load(Path(src))

    sold = df.loc[~df["is_return"], "units"].sum()
    platform_rate = df.loc[df["is_return"], "units"].sum() / sold

    desc = df.groupby("StockCode")["Description"].agg(
        lambda s: s.dropna().mode().iat[0] if s.dropna().size else "")
    wp = m.flag_spikes(m.weekly_product(df), platform_rate)
    flags = wp[wp["flag"]].copy()
    flags["Description"] = flags["StockCode"].map(desc)
    cust = m.customer_table(df)
    log = m.drill_down(df, flags, cust)  # includes the queue (monitor.queue_of)

    # fact_product_week: keep only rows that were testable or had activity (drops empty padding)
    q = log.assign(week=pd.to_datetime(log["week"]))[["StockCode", "week", "queue"]]
    fpw = wp[(wp["sold"] > 0) | (wp["returned"] > 0)].merge(q, on=["StockCode", "week"], how="left")
    fpw["queue"] = fpw["queue"].fillna("")
    fpw["tested"] = (fpw["base_sold"] >= m.MIN_BASELINE_UNITS) & (fpw["sold"] >= m.MIN_WEEK_UNITS)
    fpw = fpw[["StockCode", "week", "sold", "returned", "p0", "expected", "excess", "z",
               "tested", "flag", "queue"]].rename(columns={"p0": "baseline_rate"})
    fpw[["baseline_rate", "expected", "excess", "z"]] = fpw[
        ["baseline_rate", "expected", "excess", "z"]].round(4)

    # customer cohort per line: guest (no ID), new (first purchase week), repeat
    first_week = (df[~df["is_return"]].dropna(subset=["Customer ID"])
                  .groupby("Customer ID")["week"].min())
    fw = df["Customer ID"].map(first_week)
    df["cohort"] = np.select(
        [df["Customer ID"].isna(), df["week"] <= fw], ["Guest", "New"], default="Repeat")
    hr = df["Customer ID"].map(cust["high_returner"]).fillna(False).astype(bool)
    df["high_returner"] = np.where(hr, "High-returner", "Other")
    fs = (df.groupby(["week", "StockCode", "Country", "cohort", "high_returner", "is_return"])
            ["units"].sum().unstack(fill_value=0)
            .rename(columns={False: "sold", True: "returned"}).reset_index())

    dprod = pd.DataFrame({"StockCode": desc.index, "Description": desc.values})
    fw_count = log.groupby("StockCode").size()
    dprod["flagged_weeks"] = dprod["StockCode"].map(fw_count).fillna(0).astype(int)
    dprod["repeat_anomaly"] = np.where(dprod["flagged_weeks"] >= 2, "Repeat", "")

    weeks = pd.DataFrame({"week": pd.date_range(df["week"].min(), df["week"].max(), freq="7D")})
    weeks["month"] = weeks["week"].dt.to_period("M").dt.start_time
    weeks["year"] = weeks["week"].dt.year

    fpw.to_csv(out_dir / "fact_product_week.csv", index=False)
    fs.to_csv(out_dir / "fact_sales.csv", index=False)
    dprod.to_csv(out_dir / "dim_product.csv", index=False)
    weeks.to_csv(out_dir / "dim_week.csv", index=False)
    log.to_csv(out_dir / "anomaly_log.csv", index=False)

    print(f"platform rate % {100 * platform_rate:.2f}")
    print(f"fact_sales rows {len(fs):,}  sold {fs['sold'].sum():,}  returned {fs['returned'].sum():,}"
          f"  rate % {100 * fs['returned'].sum() / fs['sold'].sum():.2f}")
    print(f"fact_product_week rows {len(fpw):,}  tested {int(fpw['tested'].sum()):,}"
          f"  flagged {int(fpw['flag'].sum())}")
    print("queue mix:\n" + log["queue"].value_counts().to_string())
    print(f"dim_product rows {len(dprod):,}  repeat {int((dprod['repeat_anomaly'] == 'Repeat').sum())}")
    print("cohort mix (sold units):\n" + fs.groupby("cohort")["sold"].sum().to_string())


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
