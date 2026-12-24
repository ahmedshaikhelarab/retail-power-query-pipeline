#!/usr/bin/env python3
"""
verify.py — does the cleaned data match the public source?

The raw folder was built from the public UCI workbook by scripts/make_source.py,
which put realistic dirt back into it. That gives us something most portfolio
projects do not have: a clean original to check the pipeline against.

Run:
    python verify.py --source /path/to/online_retail_II.xlsx
"""
import argparse
import glob
import os

import pandas as pd

from build_fact import PYFMT

RAW = os.path.join("data", "raw")
REF = os.path.join("data", "reference")


def truth(path):
    xl = pd.ExcelFile(path)
    df = pd.concat([xl.parse(s) for s in xl.sheet_names], ignore_index=True)
    df = df.drop_duplicates(subset=["Invoice", "StockCode", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"])
    df = df[(df.InvoiceDate >= "2010-01-01") & (df.InvoiceDate < "2012-01-01")]
    df["Amount"] = df.Quantity * df.Price
    return df


def cleaned():
    formats = pd.read_csv(os.path.join(REF, "file_formats.csv"))
    frames = []
    for p in sorted(glob.glob(os.path.join(RAW, "sales_*.csv"))):
        d = pd.read_csv(p, dtype=str, keep_default_na=False)
        fmt = formats.loc[formats.File == os.path.basename(p), "DateFormat"].iloc[0]
        d = d[~((d.Invoice == "") & (d.StockCode == ""))]
        d = d[~d.Invoice.str.strip().str.lower().str.startswith("total")]
        d["Date"] = pd.to_datetime(d.InvoiceDate.str.strip(), format=PYFMT[fmt], errors="coerce")
        d = d[~d.Date.isna()]
        q = d.Quantity.str.strip().str.replace(r"^\((.*)\)$", r"\1", regex=True).str.replace(",", "").str.replace(" ", "")
        d["Qty"] = pd.to_numeric(q, errors="coerce")
        d = d[~d.Qty.isna()]
        d["Price2"] = pd.to_numeric(d.Price.str.replace(",", ""), errors="coerce").fillna(0)
        d["Amount"] = d.Qty * d.Price2
        d["Month"] = d.Date.dt.strftime("%Y-%m")
        frames.append(d[["Month", "Qty", "Amount"]])
    df = pd.concat(frames, ignore_index=True)
    return df.groupby("Month")[["Qty", "Amount"]].sum()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    args = ap.parse_args()
    t = truth(args.source)
    t["Month"] = t.InvoiceDate.dt.strftime("%Y-%m")
    t = t.groupby("Month")[["Quantity", "Amount"]].sum()
    c = cleaned()
    out = pd.DataFrame({"units_source": t.Quantity, "units_cleaned": c.Qty,
                        "value_source": t.Amount.round(2), "value_cleaned": c.Amount.round(2)})
    out["unit_diff"] = out.units_cleaned - out.units_source
    out["value_diff"] = (out.value_cleaned - out.value_source).round(2)
    print(out.to_string())
    print()
    print(f"units difference  : {out.unit_diff.sum():,.0f}")
    print(f"value difference  : {out.value_diff.sum():,.2f}")
    print("A value difference is expected: lines with no price were kept but counted at zero,")
    print("instead of guessing a price. Units should match exactly.")


if __name__ == "__main__":
    main()
