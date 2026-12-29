"""Download UCI Online Retail II and convert it to one CSV.

Run:  python src/fetch_data.py [data_folder]      (default: data)
Writes <data_folder>/raw/online_retail_II.xlsx and <data_folder>/online_retail_ii.csv.
Dataset: https://archive.ics.uci.edu/dataset/502/online+retail+ii (CC BY 4.0).
"""
from __future__ import annotations

import io
import sys
import urllib.request
import zipfile
from pathlib import Path

import pandas as pd

URL = "https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip"
XLSX = "online_retail_II.xlsx"


def main(folder: str = "data") -> None:
    root = Path(folder)
    raw = root / "raw" / XLSX
    if not raw.exists():
        raw.parent.mkdir(parents=True, exist_ok=True)
        print(f"downloading {URL}")
        with urllib.request.urlopen(URL, timeout=120) as r:
            blob = r.read()
        with zipfile.ZipFile(io.BytesIO(blob)) as z:
            name = next(n for n in z.namelist() if n.endswith(XLSX))
            raw.write_bytes(z.read(name))
    out = root / "online_retail_ii.csv"
    print(f"converting {raw} (two sheets, one per year; takes a few minutes)")
    sheets = pd.read_excel(raw, sheet_name=None)
    df = pd.concat(sheets.values(), ignore_index=True)
    df.to_csv(out, index=False)
    print(f"wrote {out}: {len(df):,} rows")


if __name__ == "__main__":
    main(*sys.argv[1:2])
