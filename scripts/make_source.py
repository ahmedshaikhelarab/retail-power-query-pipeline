#!/usr/bin/env python3
"""
make_source.py — rebuilds the messy raw folder used by this project.

The data is the public UCI "Online Retail II" dataset (CC BY 4.0), one workbook
with two sheets covering Dec 2009 - Dec 2011. This script:

  1. reads the two sheets, removes exact duplicates and the Dec-2009 overlap,
  2. keeps calendar 2010 and 2011,
  3. splits it into one CSV per month (24 files),
  4. re-injects the dirt that real month-end extracts arrive with:
        - three different date formats across files
        - country names spelled several ways
        - stock codes with stray spaces and lower case
        - duplicated rows, blank rows and a "Total" footer row
        - quantities and prices stored as text (thousands separators, (24) negatives)
        - missing prices, trailing spaces in descriptions
  5. writes the reference tables (markets, products, file formats, country aliases).

The dirt is seeded, so the output is identical on every run.

Usage:
    python scripts/make_source.py --source /path/to/online_retail_II.xlsx
"""
import argparse
import os
import random

import pandas as pd

SEED = 20211224
RAW = os.path.join("data", "raw")
REF = os.path.join("data", "reference")

# Which date format each monthly file arrives in. Two suppliers send ISO,
# the second half of 2011 comes out of the US system, the rest is UK format.
FILE_FORMAT = {}
for m in range(1, 13):
    FILE_FORMAT[f"2010_{m:02d}"] = ("dd/MM/yyyy", "en-GB")
for m in range(1, 7):
    FILE_FORMAT[f"2011_{m:02d}"] = ("dd/MM/yyyy", "en-GB")
for m in range(7, 13):
    FILE_FORMAT[f"2011_{m:02d}"] = ("MM/dd/yyyy", "en-US")
PYFMT = {"dd/MM/yyyy": "%d/%m/%Y", "MM/dd/yyyy": "%m/%d/%Y", "yyyy-MM-dd": "%Y-%m-%d"}
FILE_FORMAT["2011_02"] = ("yyyy-MM-dd", "en-GB")
FILE_FORMAT["2011_09"] = ("yyyy-MM-dd", "en-GB")

COUNTRY_VARIANTS = {
    "United Kingdom": ["UK", "U.K.", "United Kingdom ", "united kingdom"],
    "EIRE": ["Eire", "Ireland", "EIRE "],
    "Germany": ["Germany ", "germany", "Deutschland"],
    "France": ["France ", "france"],
    "Netherlands": ["Netherlands ", "Holland"],
    "Spain": ["Spain ", "spain"],
    "Switzerland": ["Switzerland ", "Schweiz"],
    "Belgium": ["Belgium ", "belgium"],
    "Portugal": ["Portugal ", "portugal"],
    "Australia": ["Australia ", "australia"],
    "Italy": ["Italy ", "italy"],
    "USA": ["US", "United States", "U.S.A."],
    "RSA": ["South Africa", "RSA "],
    "Channel Islands": ["Channel Islands ", "Channel islands"],
}

REGION = {
    "United Kingdom": ("UK & Ireland", "GBP"),
    "EIRE": ("UK & Ireland", "EUR"),
    "Germany": ("DACH", "EUR"),
    "Austria": ("DACH", "EUR"),
    "Switzerland": ("DACH", "CHF"),
    "France": ("France & Benelux", "EUR"),
    "Belgium": ("France & Benelux", "EUR"),
    "Netherlands": ("France & Benelux", "EUR"),
    "Luxembourg": ("France & Benelux", "EUR"),
    "Denmark": ("Nordics", "DKK"),
    "Sweden": ("Nordics", "SEK"),
    "Norway": ("Nordics", "NOK"),
    "Finland": ("Nordics", "EUR"),
    "Iceland": ("Nordics", "ISK"),
    "Spain": ("Southern Europe", "EUR"),
    "Portugal": ("Southern Europe", "EUR"),
    "Italy": ("Southern Europe", "EUR"),
    "Greece": ("Southern Europe", "EUR"),
    "Cyprus": ("Southern Europe", "EUR"),
    "Malta": ("Southern Europe", "EUR"),
    "USA": ("Rest of World", "USD"),
    "Canada": ("Rest of World", "CAD"),
    "Brazil": ("Rest of World", "BRL"),
    "Australia": ("Rest of World", "AUD"),
    "Japan": ("Rest of World", "JPY"),
    "Singapore": ("Rest of World", "SGD"),
    "Hong Kong": ("Rest of World", "HKD"),
    "Israel": ("Rest of World", "ILS"),
    "Lebanon": ("Rest of World", "LBP"),
    "Bahrain": ("Rest of World", "BHD"),
    "Saudi Arabia": ("Rest of World", "SAR"),
    "United Arab Emirates": ("Rest of World", "AED"),
    "Korea": ("Rest of World", "KRW"),
    "RSA": ("Rest of World", "ZAR"),
    "Nigeria": ("Rest of World", "NGN"),
    "Ghana": ("Rest of World", "GHS"),
    "Kenya": ("Rest of World", "KES"),
    "Tanzania": ("Rest of World", "TZS"),
    "Zambia": ("Rest of World", "ZMW"),
    "Zimbabwe": ("Rest of World", "ZWL"),
    "Malawi": ("Rest of World", "MWK"),
    "Botswana": ("Rest of World", "BWP"),
    "Rwanda": ("Rest of World", "RWF"),
    "Uganda": ("Rest of World", "UGX"),
    "Ethiopia": ("Rest of World", "ETB"),
    "Gambia": ("Rest of World", "GMD"),
    "Mali": ("Rest of World", "XOF"),
    "Sierra Leone": ("Rest of World", "SLL"),
    "Benin": ("Rest of World", "XOF"),
    "Togo": ("Rest of World", "XOF"),
    "Niger": ("Rest of World", "XOF"),
    "Burkina Faso": ("Rest of World", "XOF"),
    "Senegal": ("Rest of World", "XOF"),
    "Ivory Coast": ("Rest of World", "XOF"),
    "Cameroon": ("Rest of World", "XAF"),
    "Gabon": ("Rest of World", "XAF"),
    "Congo": ("Rest of World", "XAF"),
    "Chad": ("Rest of World", "XAF"),
    "Central African Republic": ("Rest of World", "XAF"),
    "Equatorial Guinea": ("Rest of World", "XAF"),
    "Guinea": ("Rest of World", "GNF"),
    "Mauritania": ("Rest of World", "MRU"),
    "Cape Verde": ("Rest of World", "CVE"),
    "Sao Tome and Principe": ("Rest of World", "STN"),
    "Angola": ("Rest of World", "AOA"),
    "Mozambique": ("Rest of World", "MZN"),
    "Madagascar": ("Rest of World", "MGA"),
    "Mauritius": ("Rest of World", "MUR"),
    "Seychelles": ("Rest of World", "SCR"),
    "Comoros": ("Rest of World", "KMF"),
    "Djibouti": ("Rest of World", "DJF"),
    "Somalia": ("Rest of World", "SOS"),
    "Sudan": ("Rest of World", "SDG"),
    "South Sudan": ("Rest of World", "SSP"),
    "Libya": ("Rest of World", "LYD"),
    "Algeria": ("Rest of World", "DZD"),
    "Morocco": ("Rest of World", "MAD"),
    "Tunisia": ("Rest of World", "TND"),
    "Egypt": ("Rest of World", "EGP"),
    "Jordan": ("Rest of World", "JOD"),
    "Kuwait": ("Rest of World", "KWD"),
    "Oman": ("Rest of World", "OMR"),
    "Qatar": ("Rest of World", "QAR"),
    "Pakistan": ("Rest of World", "PKR"),
    "India": ("Rest of World", "INR"),
    "Thailand": ("Rest of World", "THB"),
    "Malaysia": ("Rest of World", "MYR"),
    "Indonesia": ("Rest of World", "IDR"),
    "Philippines": ("Rest of World", "PHP"),
    "Vietnam": ("Rest of World", "VND"),
    "China": ("Rest of World", "CNY"),
    "Taiwan": ("Rest of World", "TWD"),
    "New Zealand": ("Rest of World", "NZD"),
    "Mexico": ("Rest of World", "MXN"),
    "Argentina": ("Rest of World", "ARS"),
    "Chile": ("Rest of World", "CLP"),
    "Colombia": ("Rest of World", "COP"),
    "Peru": ("Rest of World", "PEN"),
    "Uruguay": ("Rest of World", "UYU"),
    "Venezuela": ("Rest of World", "VES"),
    "Trinidad and Tobago": ("Rest of World", "TTD"),
    "Barbados": ("Rest of World", "BBD"),
    "Jamaica": ("Rest of World", "JMD"),
    "Bahamas": ("Rest of World", "BSD"),
    "Bermuda": ("Rest of World", "BMD"),
    "Cayman Islands": ("Rest of World", "KYD"),
    "Channel Islands": ("UK & Ireland", "GBP"),
    "Unspecified": ("Rest of World", "GBP"),
}

# Stock codes that are not merchandise: postage, manual entries, discounts,
# bank charges, fees and samples. A sales report that counts these overstates
# revenue, so the pipeline splits them out.
NON_MERCH = {
    "POST": "Postage",
    "DOT": "Postage",
    "C2": "Carriage",
    "M": "Manual adjustment",
    "BANK CHARGES": "Bank charge",
    "AMAZONFEE": "Fee",
    "S": "Sample",
    "D": "Discount",
    "B": "Adjustment",
    "CRUK": "Donation",
    "PADS": "Sample",
    "SP1002": "Sample",
    "gift_0001_10": "Gift voucher",
    "gift_0001_20": "Gift voucher",
    "gift_0001_30": "Gift voucher",
    "gift_0001_40": "Gift voucher",
    "gift_0001_50": "Gift voucher",
    "gift_0001_60": "Gift voucher",
    "gift_0001_70": "Gift voucher",
    "gift_0001_80": "Gift voucher",
    "gift_0001_90": "Gift voucher",
}


def load_truth(source, cache=None):
    if cache and os.path.exists(cache):
        return pd.read_pickle(cache)
    xl = pd.ExcelFile(source)
    frames = [xl.parse(s) for s in xl.sheet_names]
    df = pd.concat(frames, ignore_index=True)
    df = df.drop_duplicates(
        subset=["Invoice", "StockCode", "Quantity", "InvoiceDate", "Price", "Customer ID", "Country"]
    )
    df = df[(df.InvoiceDate >= "2010-01-01") & (df.InvoiceDate < "2012-01-01")].copy()
    df = df.sort_values(["InvoiceDate", "Invoice", "StockCode"], kind="mergesort").reset_index(drop=True)
    df["Description"] = df["Description"].fillna("")
    if cache:
        df.to_pickle(cache)
    return df


def dirt_month(df, key, rng):
    """Write one month as a supplier would: values dirty, structure dirty."""
    out = df.copy()
    fmt, _culture = FILE_FORMAT[key]

    # date as text in that file's format
    out["InvoiceDate"] = out["InvoiceDate"].dt.strftime(PYFMT[fmt])

    # country spelled several ways
    def spell(c):
        variants = COUNTRY_VARIANTS.get(c)
        if variants and rng.random() < 0.05:
            return rng.choice(variants)
        if not variants and rng.random() < 0.01:
            return c + " "
        return c

    out["Country"] = [spell(c) for c in out["Country"]]

    # stock codes with stray spaces / lower case
    def code(c):
        r = rng.random()
        if r < 0.02:
            return " " + c
        if r < 0.04:
            return c + "  "
        if r < 0.05 and c == c.upper():
            return c.lower()
        return c

    out["StockCode"] = [code(c) for c in out["StockCode"].astype(str)]

    # descriptions with trailing spaces
    out["Description"] = [
        d + "  " if (d and rng.random() < 0.10) else d for d in out["Description"]
    ]

    # quantities and prices stored as text in places
    is_neg = (out["Quantity"] < 0).tolist()
    qty = out["Quantity"].astype(object).copy()
    price = out["Price"].astype(object).copy()

    # two suppliers export the whole quantity column as text
    text_col = key in ("2010_07", "2011_04")
    for i in range(len(out)):
        v = int(qty.iat[i])
        r = rng.random()
        if is_neg[i] and r < 0.15:            # accounting negative, as finance sends it
            qty.iat[i] = f"({abs(v)})"
        elif text_col:
            qty.iat[i] = f" {v} "
        elif r < 0.010:
            qty.iat[i] = f"{v:,}"
        elif r < 0.016:
            qty.iat[i] = f" {v} "

    for i in range(len(out)):
        if rng.random() < 0.004:
            price.iat[i] = ""
        elif price.iat[i] != "" and abs(float(price.iat[i])) >= 1000 and rng.random() < 0.3:
            price.iat[i] = f"{float(price.iat[i]):,.2f}"
    out["Quantity"] = qty
    out["Price"] = price

    # customer id as integer text
    out["Customer ID"] = [
        "" if pd.isna(v) else str(int(v)) for v in out["Customer ID"]
    ]

    # duplicated rows (a re-sent extract)
    dupes = out.sample(frac=0.015, random_state=rng.randrange(1_000_000))
    out = pd.concat([out, dupes], ignore_index=True)

    # blank rows in the middle of the file
    if rng.random() < 0.4:
        pos = rng.randrange(5, max(6, len(out) - 5))
        blank = pd.DataFrame([{c: "" for c in out.columns}] * rng.choice([1, 2]))
        out = pd.concat([out.iloc[:pos], blank, out.iloc[pos:]], ignore_index=True)

    # a totals footer row on some files
    if rng.random() < 0.35:
        total = {c: "" for c in out.columns}
        total["Invoice"] = "Total"
        total["Quantity"] = int(pd.to_numeric(df["Quantity"], errors="coerce").sum())
        out = pd.concat([out, pd.DataFrame([total])], ignore_index=True)

    return out.sample(frac=1.0, random_state=rng.randrange(1_000_000)).reset_index(drop=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True, help="path to online_retail_II.xlsx")
    ap.add_argument("--cache", default=None, help="optional pickle of the cleaned source, built once")
    args = ap.parse_args()

    os.makedirs(RAW, exist_ok=True)
    os.makedirs(REF, exist_ok=True)
    rng = random.Random(SEED)

    truth = load_truth(args.source, args.cache)
    print(f"truth lines 2010-2011: {len(truth):,}")

    truth["ym"] = truth.InvoiceDate.dt.strftime("%Y_%m")
    for key, part in truth.groupby("ym"):
        dirty = dirt_month(part.drop(columns=["ym"]), key, rng)
        path = os.path.join(RAW, f"sales_{key}.csv")
        dirty.to_csv(path, index=False, encoding="utf-8", float_format="%.2f")
        print(f"  {path}  {len(dirty):,} rows")

    # reference: file formats (the control table the analyst maintains)
    ff = pd.DataFrame(
        [{"File": f"sales_{k}.csv", "DateFormat": v[0], "Culture": v[1]} for k, v in FILE_FORMAT.items()]
    )
    ff.to_csv(os.path.join(REF, "file_formats.csv"), index=False, encoding="utf-8")

    # reference: country aliases
    aliases = [{"Alias": c, "Country": c} for c in sorted(truth.Country.unique())]
    for canon, variants in COUNTRY_VARIANTS.items():
        for v in variants:
            aliases.append({"Alias": v, "Country": canon})
    pd.DataFrame(aliases).to_csv(os.path.join(REF, "country_aliases.csv"), index=False, encoding="utf-8")

    # reference: markets
    countries = sorted(truth.Country.unique())
    mk = []
    for c in countries:
        region, ccy = REGION.get(c, ("Rest of World", "GBP"))
        mk.append({"Country": c, "Region": region, "Currency": ccy})
    pd.DataFrame(mk).to_csv(os.path.join(REF, "markets.csv"), index=False, encoding="utf-8")

    # reference: products
    truth["StockCode"] = truth["StockCode"].astype(str)
    prod = (
        truth.groupby("StockCode")
        .agg(Description=("Description", "first"))
        .reset_index()
        .sort_values("StockCode")
    )
    prod["Description"] = prod["Description"].fillna("").str.strip().str.upper()
    prod["LineType"] = [NON_MERCH.get(c, "Merchandise") for c in prod["StockCode"]]
    prod.to_csv(os.path.join(REF, "products.csv"), index=False, encoding="utf-8")

    print(f"reference files written to {REF}")


if __name__ == "__main__":
    main()
