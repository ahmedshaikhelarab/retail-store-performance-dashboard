# Retail Store Performance - 39 weeks to 26 October 2012

An Excel workbook that reviews a 45-store, 81-department retail chain the way a reporting analyst
would: sales against last year on a like-for-like basis, store and department performance, a
variance walk that explains where the change came from, and a one-page set of findings.

Everything in the workbook is a live formula on the data sheets. There are no pasted values and no
PivotTables, so nothing needs refreshing: change the data and every table and chart follows.

![Dashboard preview](dashboard-preview.png)

## What is in here

| File | What it is |
|---|---|
| `Retail_Store_Performance_Dashboard.xlsx` | The workbook: Dashboard, Findings, Stores, Departments, Trend, Bridge (variance walk), Data, Data_Dept, Method |
| `Retail_Store_Performance_Dashboard.pdf` | 12-page print preview of the same workbook |
| `build_data.py` | Cleans the raw files into two fact tables |
| `build_workbook.py` | Builds the workbook from those fact tables |
| `dashboard-preview.png` | The dashboard sheet as an image (shown above) |
| `data/` | Not in the repo: where the source files and the two fact tables go once you download the data (see **Getting the data**) |

## The question

How did the chain, its 45 stores and its 81 departments perform in the 39 weeks to 26 October 2012
against the same 39 weeks last year, where did the change come from, and what should management
look at first?

## The data

Public Walmart store sales data, the Kaggle competition set "Walmart Recruiting - Store Sales
Forecasting" (2014). `train.csv` holds 421,570 rows of store x department x weekly sales from
2010-02-05 to 2012-10-26; `stores.csv` gives each store's type (A/B/C) and size in square feet.
`features.csv` (temperature, fuel price, markdowns, CPI, unemployment) ships with the set and is not
used here, because the markdown columns only start in November 2011.

The source files are public competition data. They are not included in this repository; the steps to
get them are below.

## Getting the data

1. Download `train.csv` and `stores.csv` from the Kaggle competition **Walmart Recruiting - Store
   Sales Forecasting** (2014): <https://www.kaggle.com/c/walmart-recruiting-store-sales-forecasting/data>
   (Kaggle requires a free account and accepting the competition rules).
2. Put both files in `data/raw/` at the root of this repository. `data/` is gitignored, so the data
   never enters the history and the repo stays lean.
3. Run `python3 build_data.py` to produce `data/clean/store_week.csv`,
   `data/clean/dept_week.csv` and `data/clean/period_map.csv`.

The workbook in `dashboard/` carries the resulting figures as formulas on its own Data sheets, so it
opens and calculates without the CSVs. You only need the download if you want to rebuild it from
scratch or point it at different weeks.

## Method

- **Grain.** The workbook works from two fact tables built by `build_data.py`: `Data` (one row per
  store per week, 6,435 rows) and `Data_Dept` (one row per department per week, 11,583 rows). Both
  come from the same 421,570 source rows and reconcile to the same chain total. The full
  store-department-week detail stays in the source `train.csv`.
- **Periods.** Weeks are Friday-dated. FY2010 is weeks 1-52 (2010-02-05 to 2011-01-28), FY2011 the
  next 52, and FY2012 the 39 weeks from 2012-02-03 to 2012-10-26. Every comparison is like-for-like
  on 39 weeks: this year's 39 weeks against the same 39 weeks a year earlier, never a full year
  against a part year.
- **Cleaning.** No duplicate store-department-week rows. 1,285 rows with negative sales (total
  -$88,162) are kept, because they are returns and adjustments and dropping them would overstate the
  chain. Missing store-department-weeks are zero sales. Nothing is capped or excluded as an outlier.
- **Formulas.** Sales are `SUMIFS` on the fact tables; variance is a subtraction; share is the store
  over the chain total; rank is `RANK`; sales per square foot is annualised 39-week sales divided by
  store size; holiday uplift compares the average holiday week with the average normal week.
- **Presentation.** Stores stay in store-number order and departments in department-number order,
  whatever the performance, so the same row means the same thing every month. Green marks the
  strongest three on a column and red the weakest three, using conditional formatting rather than
  paint. Percentages carry more weight than absolute numbers, and nothing is repeated between
  sheets.

## What the numbers say

- The chain sold **$1,831.2M** in the 39 weeks, **$44.98M (+2.5%)** more than the same 39 weeks last
  year.
- Growth is narrow: **37 of 45 stores are ahead**, but the top five produced **45%** of the net
  increase, and store 14 alone gave back **$7.27M**.
- **Store 14** is the single biggest drag: $70.5M against $77.8M, down 9.4%, which is 47% of the
  $15.6M lost by the eight stores that are down.
- The smallest format earns the most per square foot: type C stores average **$626 per sq ft a
  year** against **$403** for type A, and type C is growing fastest (+4.9% against +2.1% for A).
- **Department 92** is 7.5% of chain sales and added $9.1M, a fifth of the chain's entire increase.
  The top ten departments are 46.6% of sales; 22 of the 81 are below last year.
- Holiday weeks still pay: a holiday week averages **5.0%** more sales than a normal week.

## What the data does not contain

- **No budget, target or plan.** Every variance in the workbook is against last year. Nothing is
  invented to fill the gap.
- **No customer or transaction counts**, so basket size and customer count cannot be calculated from
  this source.
- **No department names**, only department numbers.
- **Markdowns** in `features.csv` start in November 2011 and cover part of the period only, so they
  are left out.

## Rebuild

```bash
# after putting train.csv and stores.csv in data/raw/ (see Getting the data)
python3 build_data.py       # raw files -> data/clean/*.csv
python3 build_workbook.py   # clean files -> Retail_Store_Performance_Dashboard.xlsx
```

Requires Python 3 with pandas, numpy and XlsxWriter. If a new week falls outside the three fiscal
years defined in `build_data.py`, extend the period map there first.
