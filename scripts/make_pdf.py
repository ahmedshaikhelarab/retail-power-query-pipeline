#!/usr/bin/env python3
"""
make_pdf.py — renders the workbook to PDF (via LibreOffice) for people who
cannot or will not open Excel, and exports the dashboard image for the README.

Data and helper sheets are hidden in the PDF copy only; the workbook keeps them.

Usage:
    python scripts/make_pdf.py
"""
import os
import shutil
import subprocess

from openpyxl import load_workbook
from openpyxl.worksheet.properties import PageSetupProperties

SRC = "Retail_Power_Query_Pipeline.xlsx"
PDF = "Retail_Power_Query_Pipeline.pdf"
TMP = "/tmp/pq_pdf"

HIDE = ["Data_Market", "Data_Product", "Data_Customer", "Calc", "PowerQuery", "Parameters"]


def main():
    shutil.rmtree(TMP, ignore_errors=True)
    os.makedirs(TMP, exist_ok=True)
    wb = load_workbook(SRC)
    for name in HIDE:
        if name in wb.sheetnames:
            wb[name].sheet_state = "hidden"
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if ws.title in ("Customers", "Decisions", "Method", "DataQuality") else 0
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = ws.page_margins.right = 0.3
        ws.page_margins.top = ws.page_margins.bottom = 0.4
    tmp_xlsx = os.path.join(TMP, "preview.xlsx")
    wb.save(tmp_xlsx)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "pdf", "--outdir", TMP, tmp_xlsx],
                   check=True, capture_output=True, timeout=110)
    shutil.copy(os.path.join(TMP, "preview.pdf"), PDF)
    subprocess.run(["pdftoppm", "-r", "120", "-png", "-f", "1", "-l", "1", PDF, "dashboard-preview"], check=True)
    os.replace("dashboard-preview-01.png", "dashboard-preview.png")
    print("wrote", PDF, "and dashboard-preview.png")


if __name__ == "__main__":
    main()
