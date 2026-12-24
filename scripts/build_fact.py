#!/usr/bin/env python3
"""
build_fact.py — the Python mirror of the Power Query pipeline.

It applies exactly the steps the M queries in powerquery/ apply, in the same
order, and writes the tables the workbook loads:

    data/fact/fact_market_month.csv
    data/fact/fact_product_month.csv
    data/fact/fact_customer_year.csv
    data/fact/fact_nonmerch_month.csv
    data/fact/dim_calendar.csv
    data/fact/data_quality.json

Why a Python mirror exists: it makes the repo reproducible without opening
Excel, and it lets scripts/verify.py check the cleaned output against the
public source dataset. The M code is the deliverable; this is the proof.

Usage:
    python scripts/build_fact.py [--top-n 120]
"""
import argparse
import glob
import json
import os

import pandas as pd

RAW = os.path.join("data", "raw")
REF = os.path.join("data", "reference")
FACT = os.path.join("data", "fact")
PYFMT = {"dd/MM/yyyy": "%d/%m/%Y", "MM/dd/yyyy": "%m/%d/%Y", "yyyy-MM-dd": "%Y-%m-%d"}
TEXT_COLS = ["Invoice", "StockCode", "Description", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"]


def to_number(series):
    """Text to number: trims, drops thousands separators, reads (n) as -n."""
    s = series.astype(str).str.strip()
    neg = s.str.startswith("(") & s.str.endswith(")")
    s = s.str.replace(r"^\((.*)\)$", r"\1", regex=True)
    s = s.str.replace(",", "", regex=False).str.replace(" ", "", regex=False)
    s = s.replace({"": None, "nan": None, "None": None})
    n = pd.to_numeric(s, errors="coerce")
    return n.where(~neg, -n.abs())


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--top-n", type=int, default=120)
    args = ap.parse_args()
    os.makedirs(FACT, exist_ok=True)

    formats = pd.read_csv(os.path.join(REF, "file_formats.csv"))
    aliases = pd.read_csv(os.path.join(REF, "country_aliases.csv"))
    markets = pd.read_csv(os.path.join(REF, "markets.csv"))
    products = pd.read_csv(os.path.join(REF, "products.csv"))

    q = {"files_read": 0, "rows_read": 0, "blank_rows_dropped": 0, "footer_rows_dropped": 0,
         "rows_missing_key": 0, "date_parse_failures": 0, "quantity_failures": 0,
         "duplicate_rows_removed": 0, "missing_price_lines": 0, "unmapped_country_lines": 0,
         "lowercase_stockcodes_fixed": 0, "spaced_stockcodes_fixed": 0, "rows_clean": 0}

    frames = []
    for path in sorted(glob.glob(os.path.join(RAW, "sales_*.csv"))):
        name = os.path.basename(path)
        q["files_read"] += 1
        d = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8")
        q["rows_read"] += len(d)
        fmt = formats.loc[formats.File == name, "DateFormat"].iloc[0]

        # 1. drop fully blank rows
        blank = (d[TEXT_COLS].apply(lambda c: c.str.strip() == "")).all(axis=1)
        q["blank_rows_dropped"] += int(blank.sum())
        d = d[~blank]

        # 2. drop footer / total rows and rows with no key
        footer = d.Invoice.str.strip().str.lower().str.startswith("total")
        q["footer_rows_dropped"] += int(footer.sum())
        d = d[~footer]
        noKey = (d.Invoice.str.strip() == "") | (d.StockCode.str.strip() == "")
        q["rows_missing_key"] += int(noKey.sum())
        d = d[~noKey]

        # 3. trim every text field
        q["spaced_stockcodes_fixed"] += int((d.StockCode != d.StockCode.str.strip()).sum())
        for c in TEXT_COLS:
            d[c] = d[c].str.strip()

        # 4. parse the date with this file's own format
        dt = pd.to_datetime(d.InvoiceDate, format=PYFMT.get(fmt, fmt), errors="coerce")
        q["date_parse_failures"] += int(dt.isna().sum())
        d = d.assign(InvoiceDate=dt)
        d = d[~d.InvoiceDate.isna()]

        # 5. numbers
        d = d.assign(Quantity=to_number(d.Quantity), Price=to_number(d.Price))
        q["quantity_failures"] += int(d.Quantity.isna().sum())
        d = d[~d.Quantity.isna()]

        d["SourceFile"] = name
        frames.append(d)

    df = pd.concat(frames, ignore_index=True)

    # 6. stock codes: upper case (the two supplier systems send them in lower case)
    q["lowercase_stockcodes_fixed"] = int((df.StockCode != df.StockCode.str.upper()).sum())
    q["spaced_stockcodes_fixed"] = q["spaced_stockcodes_fixed"]
    df["StockCode"] = df.StockCode.str.upper()

    # 7. duplicates that survived the re-sent extracts
    before = len(df)
    df = df.drop_duplicates(subset=["Invoice", "StockCode", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"])
    q["duplicate_rows_removed"] = before - len(df)

    # 8. country names to one spelling
    df["CountryRaw"] = df.Country
    alias_map = dict(zip(aliases.Alias.str.strip().str.lower(), aliases.Country))
    df["Country"] = df.Country.str.lower().map(alias_map)
    q["unmapped_country_lines"] = int(df.Country.isna().sum())
    df["Country"] = df.Country.fillna("Unspecified")

    # 9. price missing -> keep the line, no revenue
    df["PriceMissing"] = df.Price.isna()
    q["missing_price_lines"] = int(df.PriceMissing.sum())
    df["Price"] = df.Price.fillna(0.0)

    # 10. dimensions
    df = df.merge(products[["StockCode", "LineType", "Description"]].rename(columns={"Description": "ProductName"}),
                  on="StockCode", how="left")
    df["LineType"] = df.LineType.fillna("Merchandise")
    df = df.merge(markets, on="Country", how="left")
    df["Region"] = df.Region.fillna("Rest of World")
    df["Currency"] = df.Currency.fillna("GBP")

    q["rows_clean"] = len(df)

    # 11. measures
    df["Amount"] = df.Quantity * df.Price
    df["Year"] = df.InvoiceDate.dt.year
    df["Month"] = df.InvoiceDate.dt.strftime("%Y-%m")
    df["IsCredit"] = df.Invoice.str.upper().str.startswith("C")
    df["IsReturn"] = (df.Quantity < 0) | df.IsCredit

    merch = df[df.LineType == "Merchandise"].copy()

    # ---- market x month
    gross = merch[~merch.IsReturn]
    rets = merch[merch.IsReturn]
    fm = pd.DataFrame({
        "Lines": merch.groupby(["Month", "Country"]).size(),
        "Units": merch.groupby(["Month", "Country"]).Quantity.sum(),
        "Invoices": merch.groupby(["Month", "Country"]).Invoice.nunique(),
        "Customers": merch.groupby(["Month", "Country"])["Customer ID"].nunique(),
        "GrossSales": gross.groupby(["Month", "Country"]).Amount.sum(),
        "Returns": rets.groupby(["Month", "Country"]).Amount.sum().abs(),
        "MissingPriceLines": merch.groupby(["Month", "Country"]).PriceMissing.sum(),
    }).fillna(0.0).reset_index()
    fm["NetSales"] = fm.GrossSales - fm.Returns
    fm["Year"] = fm.Month.str[:4].astype(int)
    # Dec 2010 and Dec 2011 are flagged out of the comparison: the extract
    # stops on 9 Dec 2011, so December cannot be compared like for like.
    fm["ComparableMonth"] = (~fm.Month.isin(["2010-12", "2011-12"])).astype(int)
    fm = fm.merge(markets, on="Country", how="left")
    fm["Region"] = fm.Region.fillna("Rest of World")
    fm = fm.sort_values(["Country", "Month"])
    fm = fm[["Month", "Year", "Country", "Region", "Lines", "Units", "Invoices", "Customers",
             "GrossSales", "Returns", "NetSales", "MissingPriceLines", "ComparableMonth"]]
    fm.round(2).to_csv(os.path.join(FACT, "fact_market_month.csv"), index=False, encoding="utf-8")

    # ---- product x month, top N by net sales
    tot = merch.groupby("StockCode").Amount.sum().sort_values(ascending=False)
    top = list(tot.head(args.top_n).index)
    pm_scope = merch[merch.StockCode.isin(top)]
    pg = pm_scope[~pm_scope.IsReturn]
    pr = pm_scope[pm_scope.IsReturn]
    fpm = pd.DataFrame({
        "Units": pm_scope.groupby(["Month", "StockCode"]).Quantity.sum(),
        "GrossSales": pg.groupby(["Month", "StockCode"]).Amount.sum(),
        "Returns": pr.groupby(["Month", "StockCode"]).Amount.sum().abs(),
        "Invoices": pm_scope.groupby(["Month", "StockCode"]).Invoice.nunique(),
    }).fillna(0.0).reset_index()
    fpm["NetSales"] = fpm.GrossSales - fpm.Returns
    names = products.set_index("StockCode")["Description"]
    fpm["ProductName"] = fpm.StockCode.map(names).fillna("")
    fpm = fpm[["Month", "StockCode", "ProductName", "Units", "Invoices", "GrossSales", "Returns", "NetSales"]]
    fpm.sort_values(["StockCode", "Month"]).round(2).to_csv(
        os.path.join(FACT, "fact_product_month.csv"), index=False, encoding="utf-8")

    # ---- customer x year
    cu = merch[merch["Customer ID"].str.strip() != ""]
    fc = cu.groupby(["Year", "Customer ID"]).agg(
        NetSales=("Amount", "sum"), Orders=("Invoice", "nunique"), Units=("Quantity", "sum")
    ).reset_index()
    life = cu.groupby("Customer ID").agg(FirstMonth=("Month", "min"), LastMonth=("Month", "max"))
    fc = fc.merge(life, on="Customer ID", how="left")
    bought_next = cu.groupby("Customer ID").Year.apply(lambda s: set(s))
    fc["OrderedNextYear"] = [
        1 if (y + 1) in bought_next.get(c, set()) else 0
        for c, y in zip(fc["Customer ID"], fc.Year)
    ]
    fc.rename(columns={"Customer ID": "CustomerID"}).sort_values(["Year", "CustomerID"]).round(2).to_csv(
        os.path.join(FACT, "fact_customer_year.csv"), index=False, encoding="utf-8")

    # ---- non merchandise, reported separately
    nm = df[df.LineType != "Merchandise"]
    fnm = nm.groupby(["Month", "LineType"]).agg(NetSales=("Amount", "sum"), Lines=("Invoice", "size")).reset_index()
    fnm.round(2).to_csv(os.path.join(FACT, "fact_nonmerch_month.csv"), index=False, encoding="utf-8")

    # ---- calendar
    cal = pd.DataFrame({"Date": pd.date_range("2010-01-01", "2011-12-31", freq="D")})
    cal["Year"] = cal.Date.dt.year
    cal["Month"] = cal.Date.dt.strftime("%Y-%m")
    cal["MonthName"] = cal.Date.dt.strftime("%b")
    cal["Quarter"] = "Q" + cal.Date.dt.quarter.astype(str)
    cal["DayOfWeek"] = cal.Date.dt.day_name()
    cal["IsWeekend"] = cal.Date.dt.dayofweek >= 5
    cal["ComparableMonth"] = (~cal.Date.dt.strftime("%Y-%m").isin(["2010-12", "2011-12"])).astype(int)
    cal["Date"] = cal.Date.dt.strftime("%Y-%m-%d")
    cal.to_csv(os.path.join(FACT, "dim_calendar.csv"), index=False, encoding="utf-8")

    q["product_scope_top_n"] = args.top_n
    q["product_scope_share_of_sales"] = round(float(tot.head(args.top_n).sum() / tot.sum()), 4)
    q["months_covered"] = f"{fm.Month.min()} to {fm.Month.max()}"
    q["markets"] = int(fm.Country.nunique())
    with open(os.path.join(FACT, "data_quality.json"), "w") as fh:
        json.dump(q, fh, indent=2)
    print(json.dumps(q, indent=2))
    print("fact rows:", len(fm), "market-month /", len(fpm), "product-month /", len(fc), "customer-year")


if __name__ == "__main__":
    main()
