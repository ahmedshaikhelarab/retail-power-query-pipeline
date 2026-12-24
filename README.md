# Retail store performance — a Power Query pipeline

By **Ahmed Shaikh ElArab** ([github.com/ahmedshaikhelarab](https://github.com/ahmedshaikhelarab)), 2026.
Code is MIT, the workbook and analysis are CC BY-NC 4.0, the dataset keeps its own CC BY 4.0 - see [LICENSE.md](LICENSE.md).

An Excel workbook that turns **24 messy monthly sales extracts** into one clean fact table,
then answers three questions a retail manager actually has to decide on.

Everything is a live formula over the loaded tables: change a row and the dashboard moves.
The cleaning is done in **Power Query**, not by hand, so a refresh reproduces the whole thing.

![Dashboard](dashboard-preview.png)

## The question

Sales across 43 markets, 2010–2011: what moved, why, and which three decisions follow?

## The answer, in one line each

| | Finding | Decision |
|---|---|---|
| 1 | Gross sales **+2.9%**, returns **+27%** — net landed at only **+2.3%**. Return rate 2.59% → 3.20%, and three SKUs sit above 10%. There is no reason code on a credit note, so nobody can say why. | Reason code on every credit note from January, weekly return review by SKU. Target 2.8%. Worth **£53,820** a year on the same sales. |
| 2 | **1,567 of 4,246** accounts from 2010 did not order in 2011 (63.1% retention), carrying **£1.07M** of 2010 revenue. The top 200 of them alone were **£573,715**. | Win-back list of the top 200 lapsed accounts, contacted in the January–February trough. 20% response = **£114,743**. |
| 3 | **Oct + Nov = 29.2%** of the year, and November alone is **1.85×** an average month. The top 50 accounts are **31.7%** of revenue. | Lock stock cover and dispatch capacity for weeks 40–47, account plan on the top 50. |

Each decision sits on the `Decisions` sheet with its evidence, the assumption behind the
expected effect, the measure that proves it after 90 days, and the risk that would make it wrong.

## The data

**UCI Machine Learning Repository — Online Retail II** (Chen, Sain & Guo, 2012), CC BY 4.0.
One workbook, two sheets, 1,067,371 invoice lines, Dec 2009 – Dec 2011, a UK online gift retailer.
`data/raw` holds calendar 2010–2011 split into 24 monthly CSVs (988,312 unique lines).

The raw folder is a **reconstruction**: `scripts/make_source.py` splits the public data into
monthly files and puts back the dirt that real month-end extracts arrive with —
three date formats across the files, 14,830 duplicated rows, six `Total` footer rows,
country names spelled four ways, stock codes with stray spaces and lower case,
quantities stored as text (`1,234`, `(24)`), 3,877 lines with no price.

That is deliberate. It means there is a clean original to check the cleaning against,
which is what `scripts/verify.py` does: units match the source exactly, and the only value
difference is the lines with no price — kept, counted, and never guessed.

## What the pipeline does

| Query | What it does |
|---|---|
| `qStaging_Lines` | Combines every `sales_*.csv` in the folder, tags each row with its source file |
| `qClean_Lines` | 13 steps: blank rows, footer rows, per-file date format, text→number, stock codes, country aliases, duplicates, dimensions, returns |
| `qFileFormats` | Control table: which date format each file arrives in |
| `qCountryAliases` | Every spelling of a market name mapped to one |
| `qDim_Market` / `qDim_Product` / `qDim_Calendar` | Dimensions, including a flag for months that cannot be compared |
| `qFact_Market_Month` | Market × month — what the dashboard reads |
| `qFact_Product_Month` | Top 120 products × month |
| `qFact_Customer_Year` | Customer × year, with a flag for "bought again next year" |
| `qFact_NonMerch` | Postage, fees, discounts and adjustments, kept out of sales and reported separately |
| `qDataQuality` | Counts what the cleaning caught |

The M code for all of them is in `powerquery/`, one `.pq` file per query (Power Query M, saved with the `.pq` extension), and on the `PowerQuery` sheet of the workbook.

## The workbook

`Retail_Power_Query_Pipeline.xlsx` — 14 sheets, 5 native charts, no images of charts.

| Sheet | What is on it |
|---|---|
| **Dashboard** | 8 KPIs, monthly trend, top export markets, return rate, regions, top products |
| **Trend** | 22 months with last year and YoY |
| **Markets** | 43 markets, alphabetical, green strongest / red weakest, with a volume guard so a 3-invoice market cannot win |
| **Products** | Top 120 SKUs: sales, share, units, return rate |
| **Customers** | Revenue concentration, retention by band, the fifteen biggest accounts |
| **Decisions** | The three decisions, Arabic and English |
| **DataQuality** | What the pipeline had to fix, counted |
| **Method** | Source, period, definitions, limits, verification |
| **PowerQuery** | Every query, ready to paste |
| **Parameters** | The handful of values the queries read |
| `Data_*` | What the load queries return |

`Retail_Power_Query_Pipeline.pdf` is a 14-page preview for anyone who will not open Excel.

## Rebuilding it

```bash
# 1. get the source workbook (free account on Kaggle, or the UCI page)
#    https://archive.ics.uci.edu/dataset/502/online+retail+ii
python scripts/make_source.py --source online_retail_II.xlsx   # writes data/raw and data/reference

# 2. the Python mirror of the queries — writes data/fact and the audit log
python scripts/build_fact.py
python scripts/analyse.py

# 3. the workbook and the PDF preview
python scripts/build_workbook.py
python scripts/make_pdf.py

# 4. optional: check the cleaning against the public source
python scripts/verify.py --source online_retail_II.xlsx
```

In Excel: **Data → Get Data → Launch Power Query Editor**, open the Advanced Editor on each
query in `powerquery/`, paste, then **Close & Load To…** as a table on the `Data_*` sheets.
Set `pFolderPath` and `pReferencePath` to wherever you unzipped `data/`.

## What the data cannot answer

- **No budget and no target.** Every comparison here is against last year. Nothing on the
  Decisions sheet invents a plan figure.
- **No cost, no margin.** So this is a sales view, not a profitability view.
- **No stock.** Availability and stock-outs are not in the extract; decision 3 is argued from
  seasonality, not from an availability number.
- **No reason code on returns.** That absence is itself decision 1.
- **No customer names**, so accounts appear as IDs.
- **December is excluded from both years**: the extract stops on 9 December 2011, and comparing
  a full December with nine days of one is how dashboards lie.
- All amounts are GBP exactly as published. No currency conversion was applied to the
  non-UK markets, which is worth remembering before reading the export figures as comparable.

## Repo layout

```
Retail_Power_Query_Pipeline.xlsx   the deliverable
Retail_Power_Query_Pipeline.pdf    preview, 14 pages
dashboard-preview.png              the image above
powerquery/                        the M code, one .pq file per query
scripts/                           make_source, build_fact, analyse, build_workbook, make_pdf, verify
data/raw_csv.zip                   the 24 messy monthly files + reference tables (unzip into data/)
data/reference/                    markets, products, file formats, country aliases
data/fact/                         the query output the workbook loads
```

## ملخص بالعربي

المشروع ده بياخد 24 ملف شهري وسخ من نظام مبيعات، وينضفهم بـPower Query في جدول واحد،
ويطلع منهم داشبورد و3 قرارات مكتوبة بدليلها الرقمي وإزاي تقيسها بعد 90 يوم.
الداتا من UCI Online Retail II (رخصة CC BY 4.0)، والفترة يناير 2010 – نوفمبر 2011،
والديسمبر مستبعد من السنتين لأن الداتا بتخلص 9 ديسمبر.

الملفات الشهرية فيها نفس الوساخة اللي بتقابلك في الشغل الحقيقي (تواريخ بتلات صيغ، صفوف مكررة،
أسماء أسواق مكتوبة بأربع طرق، كميات نص، سطور من غير سعر) — وحطيناها بشكل متعمد عشان
تقدر تتحقق إن التنضيف صح: `scripts/verify.py` بيقارن الناتج بالداتا الأصلية.

اللي الداتا مش بتقوله مكتوب صريح في شيت Method: مفيش budget، مفيش تكلفة، مفيش مخزون،
ومفيش سبب مكتوب على المرتجع — وده بالظبط أول قرار في الشيت.
