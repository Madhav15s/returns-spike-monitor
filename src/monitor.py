"""Returns spike monitor on the UCI Online Retail II dataset.

Mirrors the structure of an e-commerce returns-monitoring routine:
  1. Baseline   - platform return rate and each product's own trailing return rate.
  2. Spike rule - flag a product-week whose return rate is far above its baseline,
                  using a binomial z-score so small-volume noise is not flagged.
  3. Drill-down - for each flag: which countries, which customer cohorts, and how
                  concentrated the returns are (one customer = possible serial returner).
  4. Queue      - route each flag to an account-level, product-level or needs-review queue.
  5. Outputs    - an Excel workbook (anomaly log, top contributors, weekly monitor)
                  and charts, all written to ./output.

Definitions:
  * A "return" here is a credit-note line: Invoice starts with 'C' and Quantity < 0.
    The dataset does not separate cancellations from returns, so the rate is a
    "cancellation/return rate", not a pure post-delivery return rate.
  * Returns are not linked to the original sale, so the weekly rate is
    returned units in week / sold units in the same week (a same-period proxy).
  * Product (StockCode) stands in for "brand", and Country for "pincode/city".
    The dataset has no brand, return reason or payment-mode fields.

Run:  python src/monitor.py data/online_retail_ii.csv output
"""
from __future__ import annotations

import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

# ---- parameters (documented in the README) -------------------------------------
BASELINE_WEEKS = 8        # trailing window for a product's own baseline
MIN_BASELINE_UNITS = 200  # product needs this many sold units in the window
MIN_WEEK_UNITS = 50       # and this many in the flagged week
PRIOR_UNITS = 500         # shrink sparse baselines toward the platform rate
Z_THRESHOLD = 3.0         # binomial z-score needed to flag
MIN_EXCESS_UNITS = 20     # and at least this many returned units above expected
RATE_MULTIPLE = 2.0       # and a rate at least 2x the baseline
ACCOUNT_SHARE_PCT = 80    # queue: >= this % of the week's returns from one customer -> account-level
PRODUCT_MIN_CUSTOMERS = 3 # queue: product-level needs at least this many returning customers
PRODUCT_MAX_SHARE_PCT = 50  # ... and the top customer strictly below this %

NON_PRODUCT_CODES = {
    "POST", "DOT", "M", "D", "C2", "S", "B", "CRUK", "PADS", "ADJUST", "ADJUST2",
    "BANK CHARGES", "AMAZONFEE", "TEST001", "TEST002", "GIFT",
}


def load(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, dtype={"Invoice": str, "StockCode": str},
                     parse_dates=["InvoiceDate"])
    n0 = len(df)
    df = df.drop_duplicates()
    df["StockCode"] = df["StockCode"].str.upper().str.strip()
    df = df[~df["StockCode"].isin(NON_PRODUCT_CODES)]
    df = df[~df["StockCode"].str.startswith(("GIFT", "TEST", "DCGS"))]
    df = df[df["Price"] > 0]
    df["is_return"] = df["Invoice"].str.startswith("C") & (df["Quantity"] < 0)
    # keep genuine sales and genuine returns only (drops stock adjustments)
    df = df[(df["is_return"]) | ((df["Quantity"] > 0) & ~df["Invoice"].str.startswith("C"))]
    df["units"] = df["Quantity"].abs()
    df["value"] = df["units"] * df["Price"]
    df["week"] = df["InvoiceDate"].dt.to_period("W-SUN").dt.start_time
    print(f"rows: raw {n0:,} -> clean {len(df):,}")
    return df


def weekly_product(df: pd.DataFrame) -> pd.DataFrame:
    g = (df.groupby(["StockCode", "week", "is_return"])["units"].sum()
           .unstack(fill_value=0).rename(columns={False: "sold", True: "returned"}))
    g = g.reset_index().sort_values(["StockCode", "week"])
    # make the weekly series complete so the trailing window counts empty weeks
    weeks = pd.date_range(df["week"].min(), df["week"].max(), freq="7D")
    full = pd.MultiIndex.from_product([g["StockCode"].unique(), weeks],
                                      names=["StockCode", "week"])
    g = g.set_index(["StockCode", "week"]).reindex(full, fill_value=0).reset_index()
    return g


def flag_spikes(wp: pd.DataFrame, platform_rate: float) -> pd.DataFrame:
    grp = wp.groupby("StockCode")
    # trailing window that ends the week BEFORE the one being tested (no leakage)
    wp["base_sold"] = grp["sold"].transform(
        lambda s: s.shift(1).rolling(BASELINE_WEEKS, min_periods=BASELINE_WEEKS).sum())
    wp["base_ret"] = grp["returned"].transform(
        lambda s: s.shift(1).rolling(BASELINE_WEEKS, min_periods=BASELINE_WEEKS).sum())
    # empirical-Bayes style shrinkage toward the platform rate
    wp["p0"] = (wp["base_ret"] + PRIOR_UNITS * platform_rate) / (wp["base_sold"] + PRIOR_UNITS)
    wp["p0"] = wp["p0"].clip(upper=0.95)
    wp["rate"] = np.where(wp["sold"] > 0, wp["returned"] / wp["sold"].clip(lower=1), np.nan)
    wp["expected"] = wp["p0"] * wp["sold"]
    wp["excess"] = wp["returned"] - wp["expected"]
    sd = np.sqrt(wp["sold"] * wp["p0"] * (1 - wp["p0"]))
    wp["z"] = wp["excess"] / sd.replace(0, np.nan)
    wp["flag"] = (
        (wp["base_sold"] >= MIN_BASELINE_UNITS)
        & (wp["sold"] >= MIN_WEEK_UNITS)
        & (wp["z"] >= Z_THRESHOLD)
        & (wp["excess"] >= MIN_EXCESS_UNITS)
        & (wp["rate"] >= RATE_MULTIPLE * wp["p0"])
    )
    return wp


def queue_of(top_share_pct: float, customers: int) -> str:
    """Route a flag: the account (one customer dominates), the product (spread across customers),
    or manual review (neither pattern is clear)."""
    if top_share_pct >= ACCOUNT_SHARE_PCT:
        return "Account-level"
    if customers >= PRODUCT_MIN_CUSTOMERS and top_share_pct < PRODUCT_MAX_SHARE_PCT:
        return "Product-level"
    return "Needs review"


def drill_down(df: pd.DataFrame, flags: pd.DataFrame, cust: pd.DataFrame) -> pd.DataFrame:
    rets = df[df["is_return"]]
    rows = []
    for _, f in flags.iterrows():
        r = rets[(rets["StockCode"] == f["StockCode"]) & (rets["week"] == f["week"])]
        by_cust = r.groupby("Customer ID", dropna=False)["units"].sum().sort_values(ascending=False)
        by_country = r.groupby("Country")["units"].sum().sort_values(ascending=False)
        top_cust_share = by_cust.iloc[0] / by_cust.sum() if len(by_cust) else np.nan
        cids = r["Customer ID"].dropna().unique()
        high = cust.loc[cust.index.intersection(cids), "high_returner"].sum() if len(cids) else 0
        share_pct = round(100 * top_cust_share, 1)
        rows.append({
            "week": f["week"].date(),
            "StockCode": f["StockCode"],
            "Description": f.get("Description", ""),
            "sold_units": int(f["sold"]),
            "returned_units": int(f["returned"]),
            "return_rate_%": round(100 * f["rate"], 1),
            "baseline_rate_%": round(100 * f["p0"], 1),
            "excess_units": int(round(f["excess"])),
            "z_score": round(f["z"], 1),
            "returning_customers": int(len(by_cust)),
            "top_customer_share_%": share_pct,
            "high_returner_customers": int(high),
            "top_country": by_country.index[0] if len(by_country) else "",
            "queue": queue_of(share_pct, int(len(by_cust))),
            # the flag is available when the week closes (Sunday); count days from then to the
            # end of that month, when a monthly review would otherwise catch it
            "days_before_month_end": ((pd.Timestamp(f["week"]) + pd.Timedelta(days=6) + pd.offsets.MonthEnd(0))
                                      - (pd.Timestamp(f["week"]) + pd.Timedelta(days=6))).days,
        })
    return pd.DataFrame(rows)


def customer_table(df: pd.DataFrame) -> pd.DataFrame:
    c = df.dropna(subset=["Customer ID"])
    t = c.groupby(["Customer ID", "is_return"])["units"].sum().unstack(fill_value=0)
    t.columns = ["sold" if not col else "returned" for col in t.columns]
    orders = c[~c["is_return"]].groupby("Customer ID")["Invoice"].nunique()
    t["orders"] = orders.reindex(t.index).fillna(0)
    t["return_rate"] = t["returned"] / t["sold"].clip(lower=1)
    eligible = t["orders"] >= 5
    cutoff = t.loc[eligible, "return_rate"].quantile(0.95)
    t["high_returner"] = eligible & (t["return_rate"] >= cutoff)
    return t


def main(src: str, out: str) -> None:
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    df = load(Path(src))

    sold = df.loc[~df["is_return"], "units"].sum()
    ret = df.loc[df["is_return"], "units"].sum()
    platform_rate = ret / sold
    sold_v = df.loc[~df["is_return"], "value"].sum()
    ret_v = df.loc[df["is_return"], "value"].sum()

    desc = df.groupby("StockCode")["Description"].agg(
        lambda s: s.dropna().mode().iat[0] if s.dropna().size else "")
    wp = weekly_product(df)
    wp = flag_spikes(wp, platform_rate)
    wp["Description"] = wp["StockCode"].map(desc)
    flags = wp[wp["flag"]].sort_values("excess", ascending=False)

    cust = customer_table(df)
    log = drill_down(df, flags, cust)

    # platform weekly view
    pw = (df.groupby(["week", "is_return"])["units"].sum().unstack(fill_value=0)
            .rename(columns={False: "sold", True: "returned"}))
    pw["return_rate_%"] = 100 * pw["returned"] / pw["sold"]
    pw["flagged_products"] = wp[wp["flag"]].groupby("week").size().reindex(pw.index).fillna(0)
    pw["flagged_excess_units"] = (wp[wp["flag"]].groupby("week")["excess"].sum()
                                  .reindex(pw.index).fillna(0).round())
    pw["excess_share_of_returns_%"] = 100 * pw["flagged_excess_units"] / pw["returned"]

    # contributors: products ranked by total excess returns across flagged weeks
    contrib = (log.groupby(["StockCode", "Description"])
                  .agg(flagged_weeks=("week", "count"),
                       excess_units=("excess_units", "sum"),
                       returned_units=("returned_units", "sum"))
                  .sort_values("excess_units", ascending=False).reset_index())
    contrib["repeat_anomaly"] = contrib["flagged_weeks"] >= 2

    # country view (stand-in for pincode / city)
    cty = (df.groupby(["Country", "is_return"])["units"].sum().unstack(fill_value=0)
             .rename(columns={False: "sold", True: "returned"}))
    cty = cty[cty["sold"] >= 20000]
    cty["return_rate_%"] = (100 * cty["returned"] / cty["sold"]).round(2)
    cty = cty.sort_values("return_rate_%", ascending=False)

    summary = pd.DataFrame({
        "metric": [
            "clean transaction lines", "products (StockCodes)", "customers",
            "weeks covered", "platform return rate, units %", "platform return rate, value %",
            "product-weeks tested", "product-weeks flagged", "distinct products flagged",
            "products with repeat anomalies", "excess returned units in flagged weeks",
            "flagged excess as % of all returned units",
            "median days a flag lands before month-end review",
            "high-return customers (top 5%, >=5 orders)",
            "flags with >=80% of returns from one customer",
            "flags in account-level queue", "flags in product-level queue",
            "flags in needs-review queue", "distinct products in product-level queue",
        ],
        "value": [
            len(df), df["StockCode"].nunique(), df["Customer ID"].nunique(),
            df["week"].nunique(), round(100 * platform_rate, 2), round(100 * ret_v / sold_v, 2),
            int(wp["base_sold"].ge(MIN_BASELINE_UNITS).mul(wp["sold"].ge(MIN_WEEK_UNITS)).sum()),
            len(flags), flags["StockCode"].nunique(), int(contrib["repeat_anomaly"].sum()),
            int(log["excess_units"].sum()) if len(log) else 0,
            round(100 * log["excess_units"].sum() / ret, 1) if len(log) else 0,
            float(log["days_before_month_end"].median()) if len(log) else None,
            int(cust["high_returner"].sum()),
            int((log["top_customer_share_%"] >= ACCOUNT_SHARE_PCT).sum()) if len(log) else 0,
            *[int((log["queue"] == q).sum()) if len(log) else 0
              for q in ("Account-level", "Product-level", "Needs review")],
            int(log.loc[log["queue"] == "Product-level", "StockCode"].nunique()) if len(log) else 0,
        ],
    })
    params = pd.DataFrame({"parameter": [
        "BASELINE_WEEKS", "MIN_BASELINE_UNITS", "MIN_WEEK_UNITS", "PRIOR_UNITS",
        "Z_THRESHOLD", "MIN_EXCESS_UNITS", "RATE_MULTIPLE",
        "ACCOUNT_SHARE_PCT", "PRODUCT_MIN_CUSTOMERS", "PRODUCT_MAX_SHARE_PCT"],
        "value": [BASELINE_WEEKS, MIN_BASELINE_UNITS, MIN_WEEK_UNITS, PRIOR_UNITS,
                  Z_THRESHOLD, MIN_EXCESS_UNITS, RATE_MULTIPLE,
                  ACCOUNT_SHARE_PCT, PRODUCT_MIN_CUSTOMERS, PRODUCT_MAX_SHARE_PCT]})

    xlsx = out_dir / "returns_monitor.xlsx"
    with pd.ExcelWriter(xlsx) as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        log.to_excel(xw, sheet_name="Anomaly log", index=False)
        contrib.to_excel(xw, sheet_name="Top contributors", index=False)
        pw.reset_index().to_excel(xw, sheet_name="Weekly platform", index=False)
        cty.reset_index().to_excel(xw, sheet_name="By country", index=False)
        params.to_excel(xw, sheet_name="Parameters", index=False)
    summary.to_csv(out_dir / "summary.csv", index=False)
    log.to_csv(out_dir / "anomaly_log.csv", index=False)

    # charts
    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(pw.index, pw["return_rate_%"], color="#3b5b92", lw=1.5, label="weekly return rate %")
    ax.axhline(100 * platform_rate, color="#999", ls="--", lw=1, label="2-year platform rate")
    ax2 = ax.twinx()
    ax2.bar(pw.index, pw["flagged_products"], width=5, color="#e07b39", alpha=0.45,
            label="products flagged")
    ax.set_ylabel("return rate, units %")
    ax2.set_ylabel("products flagged")
    ax.set_title("Weekly return rate and product-level spike flags")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8)
    fig.tight_layout()
    fig.savefig(out_dir / "weekly_monitor.png", dpi=150)
    plt.close(fig)

    if len(contrib):
        top = contrib.head(10).iloc[::-1]
        fig, ax = plt.subplots(figsize=(9, 4.5))
        ax.barh(top["StockCode"] + "  " + top["Description"].str.slice(0, 30),
                top["excess_units"], color="#3b5b92")
        ax.set_xlabel("excess returned units (above baseline)")
        ax.set_title("Top 10 contributors to return spikes")
        fig.tight_layout()
        fig.savefig(out_dir / "top_contributors.png", dpi=150)
        plt.close(fig)

    print(summary.to_string(index=False))
    print("\nQueue mix:\n", log["queue"].value_counts().to_string() if len(log) else "none")
    print("\nTop 10 contributors:\n", contrib.head(10).to_string(index=False))
    print(f"\nwrote {xlsx}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
