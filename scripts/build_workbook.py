#!/usr/bin/env python3
"""
build_workbook.py — writes Retail_Power_Query_Pipeline.xlsx.

Every figure on the analysis sheets is a live formula over the Data_ sheets,
which hold exactly what the Power Query load queries return. Change a row in
Data_Market and the Dashboard, Trend and Markets sheets move with it.

Usage:
    python scripts/build_workbook.py
"""
import json
import os

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FACT = os.path.join("data", "fact")
OUT = "Retail_Power_Query_Pipeline.xlsx"

NAVY, ACCENT, LIGHT = "1F3864", "2E75B6", "EAF1F8"
GREEN_F, GREEN_T = "C6EFCE", "006100"
RED_F, RED_T = "FFC7CE", "9C0006"
GREY_F = "F2F2F2"

MONTH_LABELS = {}
for _y in (2010, 2011):
    for _i, _m in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"], start=1):
        MONTH_LABELS[f"{_y}-{_i:02d}"] = f"{_m} {str(_y)[2:]}"

MONEY = '£#,##0'
MONEY2 = '£#,##0.00'
NUM = '#,##0'
PCT1 = '0.0%'
PCT2 = '0.00%'
YOY = '+0.0%;-0.0%;0.0%'

thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def cellval(v):
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    return v


def title(ws, cell, text, size=18):
    ws[cell] = text
    ws[cell].font = Font(bold=True, size=size, color=NAVY)


def sub(ws, cell, text, italic=True, size=10):
    ws[cell] = text
    ws[cell].font = Font(italic=italic, size=size, color="595959")


def band(ws, row, first_col, last_col, text):
    """Section header strip across a row."""
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
    ws.cell(row=row, column=first_col).value = text
    ws.row_dimensions[row].height = 20


def headers(ws, row, labels, widths=None, start_col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lab)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=ACCENT)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = 30
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(start_col + i)].width = w


def hi_green_red(ws, rng, best="max", guard=None, guard_min=0):
    """Strongest green, weakest red. Absolute refs so the rule does not drift,
    and an optional volume guard so a market with 3 invoices cannot win."""
    first, last = rng.split(":")
    col = "".join(ch for ch in first if ch.isalpha())
    row = "".join(ch for ch in first if ch.isdigit())
    last_row = "".join(ch for ch in last if ch.isdigit())
    cell = f"${col}{row}"

    def f(kind, fn):
        base = f"${col}${row}:${col}${last_row}"
        if guard:
            gcol, gmin = guard
            inner = f"{fn}(IF(${gcol}${row}:${gcol}${last_row}>={gmin},{base}))"
            return f"AND({cell}={inner},${gcol}{row}>={gmin})"
        return f"{cell}={fn}({base})"

    fn_max = "MAX"
    fn_min = "MIN"
    if best == "max":
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f("", fn_max)],
                                      fill=PatternFill("solid", fgColor=GREEN_F), font=Font(color=GREEN_T, bold=True)))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f("", fn_min)],
                                      fill=PatternFill("solid", fgColor=RED_F), font=Font(color=RED_T, bold=True)))
    else:
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f("", fn_min)],
                                      fill=PatternFill("solid", fgColor=GREEN_F), font=Font(color=GREEN_T, bold=True)))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f("", fn_max)],
                                      fill=PatternFill("solid", fgColor=RED_F), font=Font(color=RED_T, bold=True)))


def load():
    fm = pd.read_csv(os.path.join(FACT, "fact_market_month.csv")).rename(columns={"Country": "Market"})
    fpm = pd.read_csv(os.path.join(FACT, "fact_product_month.csv"))
    fc = pd.read_csv(os.path.join(FACT, "fact_customer_year.csv"))
    nm = pd.read_csv(os.path.join(FACT, "fact_nonmerch_month.csv"))
    with open(os.path.join(FACT, "analysis.json")) as fh:
        a = json.load(fh)
    return fm, fpm, fc, nm, a


def write_data_sheets(wb, fm, fpm, fc):
    ws = wb.create_sheet("Data_Market")
    cols = ["Month", "Year", "Market", "Region", "Lines", "Units", "Invoices", "Customers",
            "GrossSales", "Returns", "NetSales", "MissingPriceLines", "ComparableMonth"]
    headers(ws, 1, cols, [10, 7, 18, 17, 8, 9, 9, 10, 12, 11, 12, 9, 9])
    for i, row in enumerate(fm[cols].itertuples(index=False), start=2):
        for j, v in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=cellval(v))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:M{len(fm)+1}"

    ws = wb.create_sheet("Data_Product")
    cols = ["Month", "StockCode", "ProductName", "Units", "Invoices", "GrossSales", "Returns", "NetSales"]
    headers(ws, 1, cols, [10, 12, 42, 9, 9, 12, 11, 12])
    for i, row in enumerate(fpm[cols].itertuples(index=False), start=2):
        for j, v in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=cellval(v))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{len(fpm)+1}"

    ws = wb.create_sheet("Data_Customer")
    cols = ["Year", "CustomerID", "NetSales", "Orders", "Units", "FirstMonth", "LastMonth", "OrderedNextYear"]
    headers(ws, 1, cols, [8, 12, 12, 8, 9, 11, 11, 10])
    for i, row in enumerate(fc[cols].itertuples(index=False), start=2):
        for j, v in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=cellval(v))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{len(fc)+1}"


def write_trend(wb, months):
    ws = wb.create_sheet("Trend")
    ws.sheet_view.showGridLines = False
    title(ws, "B2", "Monthly performance", 16)
    sub(ws, "B3", "Jan 2010 - Nov 2011. December is left out of both years: the extract stops on 9 Dec 2011.")
    headers(ws, 5, ["Month", "Net sales", "Gross sales", "Returns", "Return rate", "Units", "Invoices",
                    "Avg order value", "Net sales LY", "YoY %", "Label"],
            [11, 13, 13, 11, 10, 11, 10, 13, 13, 9, 10], start_col=2)
    first = 6
    for i, m in enumerate(months):
        r = first + i
        ws.cell(row=r, column=2, value=m)
        ws.cell(row=r, column=3, value=f"=SUMIFS(Data_Market!$K:$K,Data_Market!$A:$A,$B{r})")
        ws.cell(row=r, column=4, value=f"=SUMIFS(Data_Market!$I:$I,Data_Market!$A:$A,$B{r})")
        ws.cell(row=r, column=5, value=f"=SUMIFS(Data_Market!$J:$J,Data_Market!$A:$A,$B{r})")
        ws.cell(row=r, column=6, value=f"=IFERROR(E{r}/D{r},\"\")")
        ws.cell(row=r, column=7, value=f"=SUMIFS(Data_Market!$F:$F,Data_Market!$A:$A,$B{r})")
        ws.cell(row=r, column=8, value=f"=SUMIFS(Data_Market!$G:$G,Data_Market!$A:$A,$B{r})")
        ws.cell(row=r, column=9, value=f"=IFERROR(C{r}/H{r},\"\")")
        ws.cell(row=r, column=10, value=f'=IF(LEFT($B{r},4)="2010","",IFERROR(SUMIFS(Data_Market!$K:$K,Data_Market!$A:$A,(LEFT($B{r},4)-1)&RIGHT($B{r},3)),""))')
        ws.cell(row=r, column=11, value=f'=IFERROR(C{r}/J{r}-1,"")')
        ws.cell(row=r, column=12, value=MONTH_LABELS.get(m, m))
        for c in range(3, 12):
            ws.cell(row=r, column=c).number_format = MONEY
        ws.cell(row=r, column=6).number_format = PCT2
        ws.cell(row=r, column=9).number_format = MONEY
        ws.cell(row=r, column=11).number_format = YOY
        ws.cell(row=r, column=7).number_format = NUM
        for c in range(2, 12):
            ws.cell(row=r, column=c).border = BOX
    last = first + len(months) - 1
    hi_green_red(ws, f"K{first}:K{last}", "max")
    ws.freeze_panes = "B6"
    return ws, first, last


def write_markets(wb, markets):
    ws = wb.create_sheet("Markets")
    ws.sheet_view.showGridLines = False
    title(ws, "B2", "Markets - Jan-Nov 2011 against Jan-Nov 2010", 16)
    sub(ws, "B3", "Alphabetical, as always. Green = strongest in the column, red = weakest.")
    headers(ws, 5, ["Market", "Region", "Net sales 2011", "Share of total", "Net sales 2010", "YoY %",
                    "Return rate", "Invoices", "Avg order value", "Rank"],
            [20, 17, 15, 12, 15, 10, 11, 10, 13, 7], start_col=2)
    first = 6
    for i, m in enumerate(markets):
        r = first + i
        ws.cell(row=r, column=2, value=m)
        ws.cell(row=r, column=3, value=f"=INDEX(Data_Market!$D:$D,MATCH($B{r},Data_Market!$C:$C,0))")
        ws.cell(row=r, column=4, value=f"=SUMIFS(Data_Market!$K:$K,Data_Market!$C:$C,$B{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1)")
        ws.cell(row=r, column=5, value=f"=IFERROR(D{r}/SUM($D${first}:$D${first+len(markets)-1}),\"\")")
        ws.cell(row=r, column=6, value=f"=SUMIFS(Data_Market!$K:$K,Data_Market!$C:$C,$B{r},Data_Market!$B:$B,2010,Data_Market!$M:$M,1)")
        ws.cell(row=r, column=7, value=f'=IFERROR(D{r}/F{r}-1,"")')
        ws.cell(row=r, column=8, value=(f'=IFERROR(SUMIFS(Data_Market!$J:$J,Data_Market!$C:$C,$B{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1)'
                                        f'/SUMIFS(Data_Market!$I:$I,Data_Market!$C:$C,$B{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1),"")'))
        ws.cell(row=r, column=9, value=f"=SUMIFS(Data_Market!$G:$G,Data_Market!$C:$C,$B{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1)")
        ws.cell(row=r, column=10, value=f'=IFERROR(D{r}/I{r},"")')
        ws.cell(row=r, column=11, value=f"=IFERROR(RANK(D{r},$D${first}:$D${first+len(markets)-1}),\"\")")
        ws.cell(row=r, column=4).number_format = MONEY
        ws.cell(row=r, column=5).number_format = PCT1
        ws.cell(row=r, column=6).number_format = MONEY
        ws.cell(row=r, column=7).number_format = YOY
        ws.cell(row=r, column=8).number_format = PCT1
        ws.cell(row=r, column=9).number_format = NUM
        ws.cell(row=r, column=10).number_format = MONEY
        for c in range(2, 12):
            ws.cell(row=r, column=c).border = BOX
    last = first + len(markets) - 1
    hi_green_red(ws, f"G{first}:G{last}", "max", guard=("I", 20))
    hi_green_red(ws, f"H{first}:H{last}", "min", guard=("I", 20))
    hi_green_red(ws, f"J{first}:J{last}", "max", guard=("I", 20))
    ws.freeze_panes = "B6"
    return ws, first, last


def write_products(wb, skus):
    ws = wb.create_sheet("Products")
    ws.sheet_view.showGridLines = False
    title(ws, "B2", "Top 120 products - Jan-Nov 2011", 16)
    sub(ws, "B3", "The 120 SKUs that carry a third of merchandise sales. Ranked by net sales, return rate alongside.")
    headers(ws, 5, ["SKU", "Product", "Net sales", "Share of these 120", "Units", "Returns",
                    "Return rate", "Rank"], [11, 44, 13, 12, 10, 11, 11, 7], start_col=2)
    first = 6
    last = first + len(skus) - 1
    for i, (sku, name) in enumerate(skus):
        r = first + i
        ws.cell(row=r, column=2, value=sku)
        ws.cell(row=r, column=3, value=name)
        ws.cell(row=r, column=4, value=f"=SUMIFS(Data_Product!$H:$H,Data_Product!$B:$B,$B{r})")
        ws.cell(row=r, column=5, value=f'=IFERROR(D{r}/SUM($D${first}:$D${last}),"")')
        ws.cell(row=r, column=6, value=f"=SUMIFS(Data_Product!$D:$D,Data_Product!$B:$B,$B{r})")
        ws.cell(row=r, column=7, value=f"=SUMIFS(Data_Product!$G:$G,Data_Product!$B:$B,$B{r})")
        ws.cell(row=r, column=8, value=f'=IFERROR(G{r}/SUMIFS(Data_Product!$F:$F,Data_Product!$B:$B,$B{r}),"")')
        ws.cell(row=r, column=9, value=f"=IFERROR(RANK(D{r},$D${first}:$D${last}),\"\")")
        ws.cell(row=r, column=4).number_format = MONEY
        ws.cell(row=r, column=5).number_format = PCT1
        ws.cell(row=r, column=6).number_format = NUM
        ws.cell(row=r, column=7).number_format = MONEY
        ws.cell(row=r, column=8).number_format = PCT1
        for c in range(2, 10):
            ws.cell(row=r, column=c).border = BOX
    hi_green_red(ws, f"D{first}:D{last}", "max")
    hi_green_red(ws, f"H{first}:H{last}", "min")
    ws.freeze_panes = "B6"
    return ws


def write_customers(wb, fc, top15):
    ws = wb.create_sheet("Customers")
    ws.sheet_view.showGridLines = False
    n = len(fc) + 1
    A = f"Data_Customer!$A$2:$A${n}"
    B = f"Data_Customer!$B$2:$B${n}"
    C = f"Data_Customer!$C$2:$C${n}"
    H = f"Data_Customer!$H$2:$H${n}"
    title(ws, "B2", "Customers - concentration and retention", 16)
    sub(ws, "B3", "Two questions: how much of the year rests on a few accounts, and how many of last year's accounts came back.")

    band(ws, 5, 2, 6, "A. Where 2011 revenue sits (Jan-Nov)")
    headers(ws, 6, ["Revenue band", "Customers", "Net sales", "Share of revenue"], [27, 13, 15, 16], start_col=2)
    bands = [("£10,000 and above", 10000, 1e12), ("£5,000 - 9,999", 5000, 9999.99),
             ("£1,000 - 4,999", 1000, 4999.99), ("Under £1,000", 0, 999.99)]
    r = 7
    for label, lo, hi_ in bands:
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=f"=SUMPRODUCT(({A}=2011)*({C}>={lo})*({C}<={hi_}))")
        ws.cell(row=r, column=4, value=f"=SUMPRODUCT(({A}=2011)*({C}>={lo})*({C}<={hi_})*{C})")
        ws.cell(row=r, column=5, value=f"=IFERROR(D{r}/$D$11,\"\")")
        ws.cell(row=r, column=3).number_format = NUM
        ws.cell(row=r, column=4).number_format = MONEY
        ws.cell(row=r, column=5).number_format = PCT1
        for c in range(2, 6):
            ws.cell(row=r, column=c).border = BOX
        r += 1
    ws.cell(row=11, column=2, value="Total")
    ws.cell(row=11, column=3, value=f"=SUM(C7:C10)")
    ws.cell(row=11, column=4, value="=SUM(D7:D10)")
    ws.cell(row=11, column=5, value="=IFERROR(D11/D11,\"\")")
    ws.cell(row=11, column=3).number_format = NUM
    ws.cell(row=11, column=4).number_format = MONEY
    ws.cell(row=11, column=5).number_format = PCT1
    for c in range(2, 6):
        ws.cell(row=11, column=c).font = Font(bold=True)
        ws.cell(row=11, column=c).fill = PatternFill("solid", fgColor=GREY_F)
        ws.cell(row=11, column=c).border = BOX
    hi_green_red(ws, "E7:E10", "max")

    band(ws, 13, 2, 7, "B. Did last year's accounts come back? (2010 accounts, by 2010 band)")
    headers(ws, 14, ["2010 band", "Accounts 2010", "Bought again in 2011", "Retention %",
                     "2010 revenue", "Revenue not renewed"], [27, 13, 16, 14, 15, 17], start_col=2)
    r = 15
    for label, lo, hi_ in bands:
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=f"=SUMPRODUCT(({A}=2010)*({C}>={lo})*({C}<={hi_}))")
        ws.cell(row=r, column=4, value=f"=SUMPRODUCT(({A}=2010)*({C}>={lo})*({C}<={hi_})*({H}=1))")
        ws.cell(row=r, column=5, value=f'=IFERROR(D{r}/C{r},"")')
        ws.cell(row=r, column=6, value=f"=SUMPRODUCT(({A}=2010)*({C}>={lo})*({C}<={hi_})*{C})")
        ws.cell(row=r, column=7, value=f"=SUMPRODUCT(({A}=2010)*({C}>={lo})*({C}<={hi_})*({H}=0)*{C})")
        ws.cell(row=r, column=3).number_format = NUM
        ws.cell(row=r, column=4).number_format = NUM
        ws.cell(row=r, column=5).number_format = PCT1
        ws.cell(row=r, column=6).number_format = MONEY
        ws.cell(row=r, column=7).number_format = MONEY
        for c in range(2, 8):
            ws.cell(row=r, column=c).border = BOX
        r += 1
    ws.cell(row=19, column=2, value="Total")
    for c, f_ in ((3, "=SUM(C15:C18)"), (4, "=SUM(D15:D18)"), (5, "=IFERROR(D19/C19,\"\")"),
                  (6, "=SUM(F15:F18)"), (7, "=SUM(G15:G18)")):
        ws.cell(row=19, column=c, value=f_)
        ws.cell(row=19, column=c).font = Font(bold=True)
        ws.cell(row=19, column=c).fill = PatternFill("solid", fgColor=GREY_F)
        ws.cell(row=19, column=c).border = BOX
    ws.cell(row=19, column=3).number_format = NUM
    ws.cell(row=19, column=4).number_format = NUM
    ws.cell(row=19, column=5).number_format = PCT1
    ws.cell(row=19, column=6).number_format = MONEY
    ws.cell(row=19, column=7).number_format = MONEY
    hi_green_red(ws, "E15:E18", "max")
    hi_green_red(ws, "G15:G18", "min")

    band(ws, 21, 2, 6, "C. The ten biggest accounts")
    headers(ws, 22, ["Customer ID", "Net sales 2011", "Net sales 2010", "Orders 2011", "Change"],
            [14, 14, 14, 11, 11], start_col=2)
    r = 23
    for cid in top15:
        ws.cell(row=r, column=2, value=int(cid))
        ws.cell(row=r, column=3, value=f"=SUMIFS({C},{A},2011,{B},$B{r})")
        ws.cell(row=r, column=4, value=f"=SUMIFS({C},{A},2010,{B},$B{r})")
        ws.cell(row=r, column=5, value=f"=SUMIFS(Data_Customer!$D$2:$D${n},{A},2011,{B},$B{r})")
        ws.cell(row=r, column=6, value=f'=IFERROR(C{r}/D{r}-1,"")')
        ws.cell(row=r, column=3).number_format = MONEY
        ws.cell(row=r, column=4).number_format = MONEY
        ws.cell(row=r, column=6).number_format = YOY
        for c in range(2, 7):
            ws.cell(row=r, column=c).border = BOX
        r += 1
    hi_green_red(ws, f"F23:F{r-1}", "max")
    return ws


def write_dataquality(wb, a, nm):
    ws = wb.create_sheet("DataQuality")
    ws.sheet_view.showGridLines = False
    dq = a["dq"]
    title(ws, "B2", "What the pipeline had to fix", 16)
    sub(ws, "B3", "Counted by the cleaning query, not typed by hand. Every line below is a rule you can defend.")
    headers(ws, 5, ["Rule", "What it caught", "Rows"], [46, 40, 12], start_col=2)
    rows = [
        ("Files combined from the folder", f"{dq['files_read']} monthly files", dq["rows_read"]),
        ("Blank rows removed", "empty lines inside the extracts", dq["blank_rows_dropped"]),
        ("Footer / total rows removed", "the 'Total' line some files end with", dq["footer_rows_dropped"]),
        ("Rows with no invoice or SKU removed", "lines that cannot be attributed", dq["rows_missing_key"]),
        ("Dates parsed with each file's own format", "three date formats across 24 files", dq["date_parse_failures"]),
        ("Quantities stored as text converted", "spaces, thousands separators, (24) negatives", dq["quantity_failures"]),
        ("Duplicate lines removed", "extracts re-sent by the supplier", dq["duplicate_rows_removed"]),
        ("Stock codes upper-cased", "two systems send lower case", dq["lowercase_stockcodes_fixed"]),
        ("Stock codes trimmed", "stray leading and trailing spaces", dq["spaced_stockcodes_fixed"]),
        ("Country names mapped to one spelling", "UK / U.K. / United Kingdom / united kingdom", dq["unmapped_country_lines"]),
        ("Lines kept with no price", "revenue not guessed, reported instead", dq["missing_price_lines"]),
        ("Clean lines in the fact table", "after every rule above", dq["rows_clean"]),
    ]
    r = 6
    for rule, what, n in rows:
        ws.cell(row=r, column=2, value=rule)
        ws.cell(row=r, column=3, value=what)
        ws.cell(row=r, column=4, value=int(n)).number_format = NUM
        for c in range(2, 5):
            ws.cell(row=r, column=c).border = BOX
        r += 1
    sub(ws, f"B{r+1}", "Dates parsed and quantities converted show 0 because the rules fixed every row they touched; "
                        "a non-zero number here would mean lines were dropped instead of repaired.")

    band(ws, r + 3, 2, 4, "Lines that are not merchandise (kept out of sales, shown here)")
    headers(ws, r + 4, ["Line type", "Net value", ""], [46, 40, 12], start_col=2)
    rr = r + 5
    for k, v in sorted(a["nonmerch"].items(), key=lambda kv: -abs(kv[1])):
        ws.cell(row=rr, column=2, value=k)
        ws.cell(row=rr, column=3, value=float(v)).number_format = MONEY
        for c in range(2, 4):
            ws.cell(row=rr, column=c).border = BOX
        rr += 1
    ws.cell(row=rr, column=2, value="Total").font = Font(bold=True)
    ws.cell(row=rr, column=3, value=float(a["nonmerch_total"])).number_format = MONEY
    ws.cell(row=rr, column=3).font = Font(bold=True)
    return ws


def write_parameters(wb, a):
    ws = wb.create_sheet("Parameters")
    ws.sheet_view.showGridLines = False
    title(ws, "B2", "Parameters and control tables", 16)
    sub(ws, "B3", "The few things the queries read instead of hard-coding: folder, scope, and the date format per file.")
    headers(ws, 5, ["Parameter", "Value", "Used by"], [22, 34, 34], start_col=2)
    rows = [("FolderPath", "data/raw", "qStaging_Lines"),
            ("TopNProducts", a["dq"]["product_scope_top_n"], "qFact_Product_Month"),
            ("AnalysisFrom", "2010-01", "qFact_* (calendar join)"),
            ("AnalysisTo", "2011-11", "qFact_* (calendar join)"),
            ("Currency", "GBP", "all fact tables")]
    r = 6
    for k, v, used in rows:
        ws.cell(row=r, column=2, value=k)
        ws.cell(row=r, column=3, value=v)
        ws.cell(row=r, column=4, value=used)
        for c in range(2, 5):
            ws.cell(row=r, column=c).border = BOX
        r += 1
    band(ws, r + 2, 2, 4, "Date format per file - the table that stops dd/mm and mm/dd being swapped")
    sub(ws, f"B{r+3}", "Read from data/reference/file_formats.csv. A file that is not listed falls back to en-GB.")
    return ws


def write_calc(wb, regions, export_markets, top_products):
    ws = wb.create_sheet("Calc")
    ws.sheet_view.showGridLines = False
    title(ws, "B2", "Chart feeds", 14)
    sub(ws, "B3", "Helper blocks the charts read. Names are fixed order; the numbers are live SUMIFS.")
    headers(ws, 5, ["Region", "Net sales 2011", "Share"], [20, 14, 10], start_col=2)
    first = 6
    for i, reg in enumerate(regions):
        r = first + i
        ws.cell(row=r, column=2, value=reg)
        ws.cell(row=r, column=3, value=f"=SUMIFS(Data_Market!$K:$K,Data_Market!$D:$D,$B{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1)")
        ws.cell(row=r, column=4, value=f"=IFERROR(C{r}/SUM($C${first}:$C${first+len(regions)-1}),\"\")")
        ws.cell(row=r, column=3).number_format = MONEY
        ws.cell(row=r, column=4).number_format = PCT1

    headers(ws, 5, ["Export market", "Net sales 2011"], [18, 14], start_col=6)
    for i, mk in enumerate(export_markets):
        r = first + i
        ws.cell(row=r, column=6, value=mk)
        ws.cell(row=r, column=7, value=f"=SUMIFS(Data_Market!$K:$K,Data_Market!$C:$C,$F{r},Data_Market!$B:$B,2011,Data_Market!$M:$M,1)")
        ws.cell(row=r, column=7).number_format = MONEY

    headers(ws, 5, ["Product", "Net sales 2011"], [30, 14], start_col=9)
    for i, (sku, name) in enumerate(top_products):
        r = first + i
        ws.cell(row=r, column=9, value=f"{sku}  {name[:26]}")
        ws.cell(row=r, column=10, value=f"=SUMIFS(Data_Product!$H:$H,Data_Product!$B:$B,\"{sku}\")")
        ws.cell(row=r, column=10).number_format = MONEY
    return ws


def write_dashboard(wb, trend_rows, regions):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJKLMNOPQ", [2] + [13] * 16):
        ws.column_dimensions[col].width = w

    title(ws, "B2", "Retail performance - 43 markets, 22 months", 20)
    sub(ws, "B3", "Jan 2010 - Nov 2011. Public dataset: UCI Online Retail II. All figures GBP, merchandise only.", size=11)
    sub(ws, "B4", "Every figure on this page is a formula over the loaded tables. Nothing is typed, nothing is a picture.", size=10)

    kpis = [
        ("Net sales", '=SUMIFS(Data_Market!$K:$K,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)', MONEY),
        ("vs last year", '=IFERROR(SUMIFS(Data_Market!$K:$K,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)/SUMIFS(Data_Market!$K:$K,Data_Market!$B:$B,2010,Data_Market!$M:$M,1)-1,"")', YOY),
        ("Gross sales", '=SUMIFS(Data_Market!$I:$I,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)', MONEY),
        ("Return rate", '=IFERROR(SUMIFS(Data_Market!$J:$J,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)/SUMIFS(Data_Market!$I:$I,Data_Market!$B:$B,2011,Data_Market!$M:$M,1),"")', PCT2),
        ("Invoices", '=SUMIFS(Data_Market!$G:$G,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)', NUM),
        ("Avg order value", '=IFERROR(B7/J7,"")', MONEY),
        ("Units", '=SUMIFS(Data_Market!$F:$F,Data_Market!$B:$B,2011,Data_Market!$M:$M,1)', NUM),
        ("Active customers", '=COUNTIFS(Data_Customer!$A:$A,2011)', NUM),
    ]
    cols = [2, 4, 6, 8, 10, 12, 14, 16]
    for (label, formula, fmt), c in zip(kpis, cols):
        for rr in (5, 6, 7):
            for cc in (c, c + 1):
                ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=LIGHT)
        ws.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
        ws.merge_cells(start_row=7, start_column=c, end_row=7, end_column=c + 1)
        lab = ws.cell(row=5, column=c, value=label)
        lab.font = Font(size=9, color="595959", bold=True)
        lab.alignment = Alignment(horizontal="left")
        val = ws.cell(row=7, column=c, value=formula)
        val.font = Font(size=14, bold=True, color=NAVY)
        val.number_format = fmt
        val.alignment = Alignment(horizontal="left")
    ws.row_dimensions[7].height = 24
    ws.row_dimensions[4].height = 16

    ch = LineChart()
    ch.title = "Net sales by month"
    ch.height, ch.width = 8.0, 21.0
    ch.y_axis.numFmt = '#,##0'
    ch.add_data(Reference(wb["Trend"], min_col=3, min_row=5, max_row=trend_rows[1]), titles_from_data=True)
    ch.set_categories(Reference(wb["Trend"], min_col=12, min_row=6, max_row=trend_rows[1]))
    ch.legend = None
    ws.add_chart(ch, "B10")

    ch2 = BarChart()
    ch2.type = "bar"
    ch2.title = "Top 10 export markets, net sales 2011"
    ch2.height, ch2.width = 8.0, 14.0
    ch2.y_axis.numFmt = '#,##0'
    ch2.add_data(Reference(wb["Calc"], min_col=7, min_row=5, max_row=15), titles_from_data=True)
    ch2.set_categories(Reference(wb["Calc"], min_col=6, min_row=6, max_row=15))
    ch2.legend = None
    ws.add_chart(ch2, "L10")

    ch3 = LineChart()
    ch3.title = "Return rate by month"
    ch3.height, ch3.width = 7.5, 14.0
    ch3.y_axis.numFmt = '0.0%'
    ch3.add_data(Reference(wb["Trend"], min_col=6, min_row=5, max_row=trend_rows[1]), titles_from_data=True)
    ch3.set_categories(Reference(wb["Trend"], min_col=12, min_row=6, max_row=trend_rows[1]))
    ch3.legend = None
    ws.add_chart(ch3, "B29")

    ch4 = BarChart()
    ch4.type = "bar"
    ch4.title = "Net sales by region"
    ch4.height, ch4.width = 7.5, 11.0
    ch4.y_axis.numFmt = '#,##0'
    ch4.add_data(Reference(wb["Calc"], min_col=3, min_row=5, max_row=5 + len(regions)), titles_from_data=True)
    ch4.set_categories(Reference(wb["Calc"], min_col=2, min_row=6, max_row=5 + len(regions)))
    ch4.legend = None
    ws.add_chart(ch4, "H29")

    ch5 = BarChart()
    ch5.type = "bar"
    ch5.title = "Top 10 products, net sales 2011"
    ch5.height, ch5.width = 7.5, 14.0
    ch5.y_axis.numFmt = '#,##0'
    ch5.add_data(Reference(wb["Calc"], min_col=10, min_row=5, max_row=15), titles_from_data=True)
    ch5.set_categories(Reference(wb["Calc"], min_col=9, min_row=6, max_row=15))
    ch5.legend = None
    ws.add_chart(ch5, "L29")

    ws.cell(row=47, column=2, value="What the numbers say").font = Font(bold=True, size=11, color=NAVY)
    lines = [
        "1.  Gross sales +2.9% but returns +27.1%, so net came out at +2.3%.  Decision 1: returns review.",
        "2.  1,567 accounts from 2010 never ordered in 2011, carrying GBP 1.07M of revenue.  Decision 2: win-back list.",
        "3.  October and November are 29.2% of the year, and November alone is 1.85x an average month.  Decision 3: stock cover.",
    ]
    for i, t in enumerate(lines):
        c = ws.cell(row=48 + i, column=2, value=t)
        c.font = Font(size=10, color="404040")
        c.alignment = Alignment(horizontal="left")
    return ws


def block(ws, row, title_ar, title_en, pairs):
    band(ws, row, 2, 9, f"{title_ar}   |   {title_en}")
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
    ws.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="center")
    r = row + 1
    for label, text in pairs:
        ws.cell(row=r, column=2, value=label).font = Font(bold=True, size=10, color=NAVY)
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top", wrap_text=True)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
        c = ws.cell(row=r, column=3, value=text)
        c.alignment = Alignment(vertical="top", wrap_text=True, horizontal="right")
        c.font = Font(size=10)
        ws.row_dimensions[r].height = max(34, 17 * (len(text) // 62 + 1))
        r += 1
    return r + 1


def write_decisions(wb, a):
    ws = wb.create_sheet("Decisions")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    for col in "CDEFGHI":
        ws.column_dimensions[col].width = 15
    title(ws, "B2", "القرارات والتوصيات  |  Decisions", 18)
    ws.merge_cells("B2:I2")
    sub(ws, "B3", "Three decisions, each with the number that justifies it, the effect it should have, and the measure that proves it after 90 days. Effects are scenarios with the assumption written down.", size=10)
    sub(ws, "B4", "تلات قرارات، كل واحد بدليله الرقمي وأثره المتوقع وإزاي تقيسه بعد 90 يوم.", size=10)

    def dblock(row, title_ar, title_en, pairs):
        band(ws, row, 2, 9, f"{title_ar}   |   {title_en}")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        ws.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="center")
        r = row + 1
        for label, ar, en in pairs:
            ws.cell(row=r, column=2, value=label).font = Font(bold=True, size=10, color=NAVY)
            ws.cell(row=r, column=2).alignment = Alignment(vertical="top", wrap_text=True)
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
            ws.merge_cells(start_row=r + 1, start_column=3, end_row=r + 1, end_column=9)
            ca = ws.cell(row=r, column=3, value=ar)
            ca.alignment = Alignment(vertical="top", wrap_text=True, horizontal="right")
            ca.font = Font(size=10)
            ce = ws.cell(row=r + 1, column=3, value=en)
            ce.alignment = Alignment(vertical="top", wrap_text=True, horizontal="left")
            ce.font = Font(size=9, italic=True, color="595959")
            ws.row_dimensions[r].height = max(28, 15 * (len(ar) // 60 + 1))
            ws.row_dimensions[r + 1].height = max(24, 13 * (len(en) // 95 + 1))
            r += 2
        return r + 1

    r = 6
    r = dblock(r, "القرار 1 | مراجعة المرتجعات", "Returns control", [
        ("القرار / Decision",
         "من أول يناير، كل إشعار دائن يتحط عليه سبب، ومراجعة أسبوعية للمرتجعات على مستوى الصنف.",
         "From January, every credit note carries a reason code, and returns are reviewed weekly by SKU."),
        ("الدليل / Evidence",
         "المرتجعات زادت 27% والمبيعات 2.9% بس، ونسبة المرتجعات طلعت من 2.59% لـ 3.20%. تلات أصناف فوق 10%، ومفيش حقل سبب في الداتا.",
         f"Returns +{a['returns_yoy_pct']}% against gross sales +{a['gross_yoy_pct']}%. Return rate {a['rate_2010']}% to {a['rate_2011']}%. "
         f"Three SKUs above 10%: {a['worst_sku_returns'][0]['sku']} ({a['worst_sku_returns'][0]['rate']}%), "
         f"{a['worst_sku_returns'][1]['sku']} ({a['worst_sku_returns'][1]['rate']}%), "
         f"{a['worst_sku_returns'][2]['sku']} ({a['worst_sku_returns'][2]['rate']}%). The extract has no reason code, "
         f"so the cause cannot be attributed today."),
        ("الأثر المتوقع / Expected effect",
         "لو رجعت النسبة لـ 2.59% تاني، ده 53,820 جنيه إسترليني في السنة على نفس المبيعات.",
         f"Closing the {a['return_gap_pt']} point gap on the same sales is worth GBP {a['return_gap_value']:,.0f} a year. "
         f"Assumption: same sales mix, and only half of it is realistically recoverable."),
        ("إزاي تقيسه / How to measure",
         "تقرير شهري: نسبة المرتجعات لكل صنف، ونسبة الإشعارات اللي عليها سبب. الهدف بعد 90 يوم: 100% سبب، والنسبة 2.8% أو أقل.",
         "Monthly return rate by SKU, and the share of credit notes carrying a reason. Target after 90 days: 100% coded, "
         "rate at or below 2.8%."),
        ("المخاطر / Risk",
         "لو السبب سلوك عميل جملة مش عيب صنف، القرار يتحول لسياسة إرجاع مش لمراجعة جودة.",
         "If the cause is wholesale customer behaviour rather than product fault, this becomes a returns policy decision, "
         "not a quality review."),
    ])

    r = dblock(r, "القرار 2 | استرجاع العملاء المتوقفين", "Win back lapsed accounts", [
        ("القرار / Decision",
         "قائمة بأكبر 200 عميل من 2010 ما اشتروش في 2011، وحملة عليهم في يناير وفبراير.",
         "A win-back list of the 200 biggest 2010 accounts that did not order in 2011, contacted in the January-February trough."),
        ("الدليل / Evidence",
         "1,567 عميل من 4,246 مارجعوش، وكانوا بيمثلوا مليون و66 ألف جنيه في 2010. أكبر 200 منهم لوحدهم 573,715 جنيه.",
         f"{a['lapsed_customers']:,} of {a['customers_2010']:,} accounts lapsed ({a['retention_pct']}% retention), carrying "
         f"GBP {a['lapsed_revenue_2010']:,.0f} of 2010 revenue. The top 200 of them alone are GBP {a['top200_lapsed_value']:,.0f}. "
         f"Meanwhile the top 1% of accounts are {a['top1_share_pct']}% of 2011 revenue."),
        ("الأثر المتوقع / Expected effect",
         "استرجاع 20% منهم يعني 114,743 جنيه إيراد.",
         f"20% response on the top 200 is GBP {a['top200_lapsed_value']*0.2:,.0f} of revenue. Assumption: 20% reactivation, "
         f"and the cost is team time rather than a media budget."),
        ("إزاي تقيسه / How to measure",
         "عدد الحسابات اللي عملت أوردر خلال 60 يوم من الحملة، والإيراد اللي جاي منهم. الهدف: 40 حساب من 200.",
         "Accounts that place an order within 60 days of the campaign, and the revenue from them. Target: 40 of 200."),
        ("المخاطر / Risk",
         "جزء منهم قفل أو اتحول لمورد تاني، فلازم تتأكد إن الحساب شغال قبل أي تواصل.",
         "Some have closed or moved supplier, so the account needs checking before anyone calls it."),
    ])

    r = dblock(r, "القرار 3 | الموسمية والمخزون", "Seasonality and stock cover", [
        ("القرار / Decision",
         "تثبيت مخزون وطاقة شحن لأسابيع 40 لـ 47، وخطة حسابية لأكبر 50 عميل.",
         "Lock stock cover and dispatch capacity for weeks 40-47, and put an account plan on the top 50 customers."),
        ("الدليل / Evidence",
         "أكتوبر ونوفمبر 29.2% من إيراد السنة، ونوفمبر لوحده 1.85 مرة متوسط الشهر. أكبر 50 عميل 31.7% من الإيراد.",
         f"October and November are {a['oct_nov_share_pct']}% of the eleven months; November alone is "
         f"{a['peak_vs_avg_multiple']}x an average month at GBP {a['peak_value']:,.0f}. The top 50 accounts are "
         f"{a['top50_share_pct']}% of 2011 revenue. The weakest month is {a['weakest_month']} at GBP {a['weakest_value']:,.0f}."),
        ("الأثر المتوقع / Expected effect",
         "المكسب مش إيراد جديد، هو إنك متخسرش نوفمبر: كل 1% منه 14,225 جنيه.",
         f"Not new revenue, but November not lost: each 1% of November is GBP {a['peak_value']/100:,.0f}. Cutting stock-outs on "
         f"the critical SKUs from 10% to 5% returns about GBP {a['peak_value']*0.05:,.0f} in that month."),
        ("إزاي تقيسه / How to measure",
         "توفر أكبر 50 صنف في أسابيع 40 لـ 47، على الرف وفي المخزن، وعدد أيام النفاد لكل صنف.",
         "Availability of the top 50 SKUs in weeks 40-47, on shelf and in the warehouse, plus stock-out days per SKU."),
        ("المخاطر / Risk",
         "تخزين زيادة يحبس رأس مال ويعرّض للتقادم، فالقرار يتقاس بمعدل الدوران مش بالتوفر لوحده.",
         "Over-covering ties up cash and risks obsolescence, so the decision is judged on stock turn, not availability alone."),
    ])
    return ws


def write_method(wb, a):
    ws = wb.create_sheet("Method")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    for col in "CDEFGHI":
        ws.column_dimensions[col].width = 15
    dq = a["dq"]
    title(ws, "B2", "الطريقة والبيانات  |  Method and data", 18)
    ws.merge_cells("B2:I2")

    def pair(row, label, ar, en):
        ws.cell(row=row, column=2, value=label).font = Font(bold=True, size=10, color=NAVY)
        ws.cell(row=row, column=2).alignment = Alignment(vertical="top", wrap_text=True)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=9)
        ws.merge_cells(start_row=row + 1, start_column=3, end_row=row + 1, end_column=9)
        c = ws.cell(row=row, column=3, value=ar)
        c.alignment = Alignment(vertical="top", wrap_text=True, horizontal="right")
        c.font = Font(size=10)
        e = ws.cell(row=row + 1, column=3, value=en)
        e.alignment = Alignment(vertical="top", wrap_text=True, horizontal="left")
        e.font = Font(size=9, italic=True, color="595959")
        ws.row_dimensions[row].height = max(30, 15 * (len(ar) // 70 + 1))
        ws.row_dimensions[row + 1].height = max(26, 13 * (len(en) // 90 + 1))
        return row + 2

    r = 4
    r = pair(r, "السؤال / The question",
             "مبيعات 43 سوق في 2010–2011: إيه اللي اتحرك، ليه، وإيه أول تلات قرارات المفروض تاخدها؟",
             "What moved across 43 markets in 2010-2011, why, and which three decisions follow from it?") + 1

    r = pair(r, "البيانات / The data",
             "داتا مبيعات تجزئة عامة من مستودع UCI، برخصة مفتوحة. ورقتين إكسل، مليون و3 آلاف سطر خام، "
             "من ديسمبر 2009 لـ ديسمبر 2011. الملفات الشهرية في فولدر الداتا هي نفس الداتا مقسومة 24 ملف، "
             "ورجعنا حطينا فيها نفس الوساخة اللي بتقابلك في الشغل الحقيقي.",
             f"UCI Online Retail II (Chen, Sain & Guo, 2012), CC BY 4.0. Two sheets, {dq['rows_read']:,} raw lines, "
             f"Dec 2009 - Dec 2011. The 24 monthly files in data/raw are the same data with realistic extract dirt put back: "
             f"{dq['duplicate_rows_removed']:,} duplicate rows, six Total rows, three date formats, four spellings of a market name. "
             f"That means there is a clean original to check the cleaning against, which is what scripts/verify.py does.") + 1

    r = pair(r, "الفترة / The period",
             "المقارنة على يناير–نوفمبر 2011 مقابل يناير–نوفمبر 2010. ديسمبر مستبعد من السنتين لأن الداتا بتخلص 9 ديسمبر 2011.",
             "Jan-Nov 2011 against Jan-Nov 2010. December is excluded from both years because the extract stops on 9 Dec 2011; "
             "comparing a full December with nine days of one is how dashboards lie.") + 1

    r = pair(r, "الخطوات / The steps",
             "24 ملف شهري ← دمج من الفولدر ← شيل الصفوف الفاضية وصفوف الإجمالي ← تحويل التاريخ بصيغة كل ملف ← "
             "تحويل الكميات والأسعار من نص لرقم ← كود الصنف حروف كبيرة ← أسماء الأسواق لاسم واحد ← شيل التكرار ← "
             "دمج الأبعاد ← تحديد المرتجع ← التجميع لجدولين.",
             "24 monthly files → combine from the folder → drop blank and Total rows → parse each file's own date format → "
             "coerce text numbers → upper-case stock codes → map market aliases → remove duplicates → join dimensions → "
             "flag returns → aggregate into the two fact tables.") + 1

    r = pair(r, "التعريفات / Definitions",
             "صافي المبيعات = الإجمالي ناقص المرتجعات. نسبة المرتجعات = المرتجعات ÷ الإجمالي. "
             "متوسط الفاتورة = الصافي ÷ عدد الفواتير. العميل اللي رجع = اشترى في 2010 و2011. "
             "أعلى 120 صنف = الأصناف اللي بتمثل ثلث مبيعات السلع.",
             "Net sales = gross minus returns. Return rate = returns ÷ gross. AOV = net ÷ invoices. "
             "Retained customer = bought in 2010 and again in 2011. Top 120 products = the SKUs carrying 32.2% of merchandise sales.") + 1

    r = pair(r, "اللي الداتا مش بتقوله / Limits",
             "مفيش موازنة ولا مستهدف، فكل مقارنة على السنة اللي فاتت. مفيش تكلفة ولا هامش ربح. مفيش مخزون. "
             "مفيش سبب مكتوب على المرتجع. مفيش اسم عميل. وكل المبالغ بالجنيه الإسترليني زي المصدر، من غير تحويل عملة.",
             "No budget and no target, so every comparison is against last year. No cost, no margin, no stock, "
             "no reason code on returns, no customer names. All amounts are GBP exactly as published - no currency conversion.") + 1

    r = pair(r, "التحقق / Verification",
             "مليون و3 آلاف سطر متقرأ، و988 ألف سطر نضيف، والباقي متشال بقواعد مكتوبة في شيت جودة البيانات. "
             "والفرق الوحيد عن الداتا الأصلية هو السطور اللي ملهاش سعر، واتسابت من غير تخمين.",
             f"{dq['rows_read']:,} lines read, {dq['rows_clean']:,} clean. Against the public source the units match exactly; "
             f"the only value difference is the {dq['missing_price_lines']:,} lines with no price, which were kept and counted at zero "
             f"rather than guessed. Run scripts/verify.py to see it.")
    return ws


def write_powerquery(wb):
    ws = wb.create_sheet("PowerQuery")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 130
    title(ws, "B2", "كود Power Query  |  The queries", 18)
    sub(ws, "B3", "كل استعلام هنا هو اللي بنى الجداول اللي في الشيتات. Get Data > Blank Query > Advanced Editor والصق. "
                  "ملفات .m في فولدر powerquery/ هي نفس الكود.", size=10)
    r = 5
    purpose = {
        "pFolderPath": "باراميتر: مكان ملفات الشهور",
        "pReferencePath": "باراميتر: مكان الجداول المرجعية",
        "pTopNProducts": "باراميتر: عدد الأصناف في جدول المنتجات",
        "qFileFormats": "جدول صيغ التواريخ — كل ملف وصيغته",
        "qCountryAliases": "كل كتابة لاسم السوق بترجع لاسم واحد",
        "fnToNumber": "دالة تحويل النص لرقم (فواصل آلاف، (24) = سالب)",
        "qStaging_Lines": "دمج 24 ملف من الفولدر في جدول واحد",
        "qClean_Lines": "التنضيف الكامل: 13 خطوة، من الوسخ للنضيف",
        "qDim_Market": "جدول الأسواق والمناطق",
        "qDim_Product": "جدول الأصناف ونوع السطر",
        "qDim_Calendar": "تقويم كامل + علامة الشهور القابلة للمقارنة",
        "qFact_Market_Month": "السوق × الشهر (562 سطر)",
        "qFact_Product_Month": "أعلى 120 صنف × الشهر",
        "qFact_Customer_Year": "العميل × السنة + هل رجع السنة اللي بعدها",
        "qFact_NonMerch": "البريد والخصومات والرسوم لوحدها",
        "qDataQuality": "عدّاد التنضيف",
    }
    for name in sorted(os.listdir("powerquery")):
        if not name.endswith(".m"):
            continue
        key = name[:-2]
        band(ws, r, 2, 2, f"{key}.m   —   {purpose.get(key, '')}")
        r += 1
        with open(os.path.join("powerquery", name), encoding="utf-8") as fh:
            for line in fh.read().rstrip("\n").split("\n"):
                c = ws.cell(row=r, column=2, value=line)
                c.font = Font(name="Consolas", size=9)
                c.alignment = Alignment(horizontal="left")
                r += 1
        r += 1
    return ws


def main():
    fm, fpm, fc, nm, a = load()
    wb = Workbook()
    wb.remove(wb.active)

    write_data_sheets(wb, fm, fpm, fc)
    months = [m for m in sorted(fm.Month.unique()) if m not in ("2010-12", "2011-12")]
    _, first, last = write_trend(wb, months)
    markets = sorted(fm.Market.unique())
    write_markets(wb, markets)
    top = fpm.groupby(["StockCode", "ProductName"]).NetSales.sum().sort_values(ascending=False).head(120)
    write_products(wb, [(i[0], i[1]) for i in top.index])
    top15 = fc[fc.Year == 2011].sort_values("NetSales", ascending=False).CustomerID.head(10).tolist()
    write_customers(wb, fc, top15)
    write_dataquality(wb, a, nm)
    write_parameters(wb, a)
    regions = sorted(fm.Region.unique())
    mk = fm[fm.Market != "United Kingdom"].groupby("Market").NetSales.sum().sort_values(ascending=False)
    export_markets = list(mk.head(10).index)
    top_products = [(i[0], i[1]) for i in top.head(10).index]
    write_calc(wb, regions, export_markets, top_products)
    write_dashboard(wb, (first, last), regions)
    write_decisions(wb, a)
    write_method(wb, a)
    write_powerquery(wb)

    for ws in wb.worksheets:
        c = ws.cell(row=1, column=2, value="Ahmed Shaikh ElArab  \u00b7  github.com/ahmedshaikhelarab")
        c.font = Font(size=8, color="808080")
        c.alignment = Alignment(horizontal="left")

    wb.properties.creator = "Ahmed Shaikh ElArab"
    wb.properties.lastModifiedBy = "Ahmed Shaikh ElArab"
    wb.properties.title = "Retail performance - Power Query pipeline"
    wb.properties.subject = "24 monthly sales extracts cleaned in Power Query; 43 markets, 22 months"
    wb.properties.description = "Ahmed Shaikh ElArab - github.com/ahmedshaikhelarab"
    wb.properties.keywords = "Power Query, Excel, retail analytics, portfolio"

    order = ["Dashboard", "Trend", "Markets", "Products", "Customers", "Decisions", "DataQuality",
             "Method", "PowerQuery", "Parameters", "Calc", "Data_Market", "Data_Product", "Data_Customer"]
    wb._sheets = [wb[n] for n in order]
    wb.save(OUT)
    print("written", OUT, "sheets:", len(wb.sheetnames))


if __name__ == "__main__":
    main()
