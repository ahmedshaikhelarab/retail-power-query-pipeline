#!/usr/bin/env python3
"""
analyse.py — the numbers behind the workbook, the decisions and the README.

Everything here is computed from the fact tables, so the sentences on the
Decisions sheet and the figures on the Dashboard can never drift apart.

Usage:
    python scripts/analyse.py
"""
import json
import os

import pandas as pd

FACT = os.path.join("data", "fact")


def money(x):
    return round(float(x), 0)


def main():
    fm = pd.read_csv(os.path.join(FACT, "fact_market_month.csv"))
    fpm = pd.read_csv(os.path.join(FACT, "fact_product_month.csv"))
    fc = pd.read_csv(os.path.join(FACT, "fact_customer_year.csv"))
    nm = pd.read_csv(os.path.join(FACT, "fact_nonmerch_month.csv"))
    with open(os.path.join(FACT, "data_quality.json")) as fh:
        dq = json.load(fh)

    # like-for-like: the extract stops on 9 Dec 2011, so December is not comparable
    comp = fm[fm.ComparableMonth == 1]
    y = comp.groupby("Year")[["GrossSales", "Returns", "NetSales", "Units", "Invoices"]].sum()
    r = {
        "period_2010": "Jan-Nov 2010",
        "period_2011": "Jan-Nov 2011",
        "gross_2010": money(y.loc[2010, "GrossSales"]),
        "gross_2011": money(y.loc[2011, "GrossSales"]),
        "net_2010": money(y.loc[2010, "NetSales"]),
        "net_2011": money(y.loc[2011, "NetSales"]),
        "returns_2010": money(y.loc[2010, "Returns"]),
        "returns_2011": money(y.loc[2011, "Returns"]),
        "units_2010": int(y.loc[2010, "Units"]),
        "units_2011": int(y.loc[2011, "Units"]),
        "invoices_2010": int(y.loc[2010, "Invoices"]),
        "invoices_2011": int(y.loc[2011, "Invoices"]),
        "rate_2010": round(float(y.loc[2010, "Returns"] / y.loc[2010, "GrossSales"]) * 100, 2),
        "rate_2011": round(float(y.loc[2011, "Returns"] / y.loc[2011, "GrossSales"]) * 100, 2),
    }
    r["gross_yoy_pct"] = round((r["gross_2011"] / r["gross_2010"] - 1) * 100, 1)
    r["net_yoy_pct"] = round((r["net_2011"] / r["net_2010"] - 1) * 100, 1)
    r["returns_yoy_pct"] = round((r["returns_2011"] / r["returns_2010"] - 1) * 100, 1)
    r["units_yoy_pct"] = round((r["units_2011"] / r["units_2010"] - 1) * 100, 1)
    r["invoices_yoy_pct"] = round((r["invoices_2011"] / r["invoices_2010"] - 1) * 100, 1)
    r["aov_2010"] = money(r["net_2010"] / r["invoices_2010"])
    r["aov_2011"] = money(r["net_2011"] / r["invoices_2011"])
    r["aov_yoy_pct"] = round((r["aov_2011"] / r["aov_2010"] - 1) * 100, 1)

    # seasonality
    mm = comp.groupby("Month").NetSales.sum()
    peak = mm.idxmax()
    r["peak_month"] = peak
    r["peak_share_pct"] = round(float(mm.max() / mm.sum()) * 100, 1)
    r["oct_nov_share_pct"] = round(float(mm[[m for m in mm.index if m[5:] in ("10", "11")]].sum() / mm.sum()) * 100, 1)
    r["weakest_month"] = mm.idxmin()
    r["weakest_value"] = money(mm.min())
    r["peak_value"] = money(mm.max())
    r["peak_vs_avg_multiple"] = round(float(mm.max() / mm.mean()), 2)

    # markets
    mk = fm.groupby("Country").NetSales.sum().sort_values(ascending=False)
    r["uk_share_pct"] = round(float(mk.get("United Kingdom", 0) / mk.sum()) * 100, 1)
    r["top_markets"] = [{"market": k, "net": money(v), "share": round(float(v / mk.sum()) * 100, 2)}
                        for k, v in mk.head(6).items()]
    mk_c = comp.groupby(["Country", "Year"]).NetSales.sum().unstack().fillna(0)
    mk_c["yoy"] = (mk_c[2011] / mk_c[2010] - 1) * 100
    export = mk_c.drop(index="United Kingdom", errors="ignore")
    r["export_share_pct"] = round(float((mk.sum() - mk.get("United Kingdom", 0)) / mk.sum()) * 100, 1)
    export = export[export[2010] > 20000]
    r["fastest_export"] = [
        {"market": i, "yoy_pct": round(float(row.yoy), 1), "net_2011": money(row[2011])}
        for i, row in export.sort_values("yoy", ascending=False).head(3).iterrows()
    ]

    # returns concentration
    rr = fm.groupby("Country")[["Returns", "GrossSales"]].sum()
    rr["rate"] = rr.Returns / rr.GrossSales * 100
    rr = rr[rr.GrossSales > 20000]
    r["worst_market_return_rate"] = {"market": rr.rate.idxmax(), "rate": round(float(rr.rate.max()), 1)}
    p = fpm.groupby(["StockCode", "ProductName"])[["Returns", "GrossSales"]].sum()
    p["rate"] = p.Returns / p.GrossSales * 100
    p = p[p.GrossSales > 2000]
    r["worst_sku_returns"] = [
        {"sku": i[0], "name": i[1], "rate": round(float(row.rate), 1), "returns": money(row.Returns)}
        for i, row in p.sort_values("rate", ascending=False).head(3).iterrows()
    ]
    # what closing half the return gap is worth, on the comparable period
    gap_pt = r["rate_2011"] - r["rate_2010"]
    r["return_gap_pt"] = round(gap_pt, 2)
    r["return_gap_value"] = money(r["gross_2011"] * gap_pt / 100)
    r["return_half_gap_value"] = money(r["gross_2011"] * gap_pt / 200)

    # customers
    c10 = fc[fc.Year == 2010].set_index("CustomerID")
    c11 = fc[fc.Year == 2011].set_index("CustomerID")
    r["customers_2010"] = int(len(c10))
    r["customers_2011"] = int(len(c11))
    lapsed = c10.index.difference(c11.index)
    r["lapsed_customers"] = int(len(lapsed))
    r["lapsed_revenue_2010"] = money(c10.loc[lapsed].NetSales.sum())
    r["retention_pct"] = round(float(len(c10.index.intersection(c11.index)) / len(c10)) * 100, 1)
    for pct, key in ((0.01, "top1"), (0.05, "top5"), (0.10, "top10")):
        s = c11.NetSales.sort_values(ascending=False)
        n = max(1, int(len(s) * pct))
        r[f"{key}_share_pct"] = round(float(s.head(n).sum() / s.sum()) * 100, 1)
    r["top50_share_pct"] = round(float(c11.NetSales.sort_values(ascending=False).head(50).sum() / c11.NetSales.sum()) * 100, 1)
    # win-back arithmetic: 20% of lapsed value
    r["winback_20pct_value"] = money(r["lapsed_revenue_2010"] * 0.20)
    r["winback_list_size"] = 200
    top_lapsed = c10.loc[lapsed].NetSales.sort_values(ascending=False).head(200).sum()
    r["top200_lapsed_value"] = money(top_lapsed)

    # products
    pt = fpm.groupby("StockCode").NetSales.sum().sort_values(ascending=False)
    r["sku_count_in_scope"] = int(len(pt))
    r["top10_sku_share_of_scope_pct"] = round(float(pt.head(10).sum() / pt.sum()) * 100, 1)

    # non merchandise
    r["nonmerch"] = {k: money(v) for k, v in nm.groupby("LineType").NetSales.sum().items()}
    r["nonmerch_total"] = money(nm.NetSales.sum())

    # data quality
    r["dq"] = dq

    with open(os.path.join(FACT, "analysis.json"), "w") as fh:
        json.dump(r, fh, indent=2, ensure_ascii=False)
    print(json.dumps({k: v for k, v in r.items() if k not in ("dq", "top_markets", "worst_sku_returns")}, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
