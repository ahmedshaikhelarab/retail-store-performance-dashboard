"""
build_data.py - clean the raw retail source files into two fact tables.

Input  : data/raw/train.csv, data/raw/stores.csv   (public Walmart store sales data)
Output : data/clean/store_week.csv  (store x week)
         data/clean/dept_week.csv   (department x week)
         data/clean/period_map.csv  (week -> fiscal year, week of year, comparison period)

Every rule below is deliberate and is repeated in the workbook's Method sheet.

Run:  python3 scripts/build_data.py
"""

import pandas as pd

RAW = "data/raw"
CLEAN = "data/clean"

# ---------------------------------------------------------------- load
sales = pd.read_csv(f"{RAW}/train.csv", parse_dates=["Date"])
stores = pd.read_csv(f"{RAW}/stores.csv")

# ---------------------------------------------------------------- clean
# 1. One row per store/department/week. Duplicates would double count, so drop them
#    and report how many were found (none expected).
before = len(sales)
sales = sales.drop_duplicates(subset=["Store", "Dept", "Date"], keep="first")
print(f"duplicate store-dept-week rows removed: {before - len(sales)}")

# 2. Negative weekly sales are kept. They are returns and accounting adjustments,
#    and dropping them would overstate the chain. Count them so the workbook can
#    state the size of the effect.
negatives = int((sales["Weekly_Sales"] < 0).sum())
neg_value = float(sales.loc[sales["Weekly_Sales"] < 0, "Weekly_Sales"].sum())
print(f"negative sales rows kept: {negatives} (total {neg_value:,.0f})")

# 3. Store attributes (type, size in sq ft) joined onto every sales row.
sales = sales.merge(stores, on="Store", how="left", validate="many_to_one")
assert sales["Type"].notna().all(), "store attribute join left gaps"

# ---------------------------------------------------------------- fiscal calendar
# The data is weekly, Friday-dated, and the first week starts 2010-02-05.
# Walmart's fiscal year ends at the end of January, so each fiscal year is the
# 52 Friday-weeks from the first Friday of February. FY2012 stops at the last
# week in the data (39 weeks), which is why every comparison is 39 weeks.
weeks = pd.DataFrame({"Week": sorted(sales["Date"].unique())})
weeks["week_no"] = range(len(weeks))

fy = []
week_of_fy = []
period = []
for w in weeks["week_no"]:
    if w < 52:
        fy.append("FY2010"); week_of_fy.append(w + 1)
        period.append("PY" if w < 39 else "OTHER")
    elif w < 104:
        fy.append("FY2011"); week_of_fy.append(w - 52 + 1)
        period.append("LY" if w < 91 else "OTHER")
    else:
        fy.append("FY2012"); week_of_fy.append(w - 104 + 1)
        period.append("CY")

weeks["FY"] = fy
weeks["WeekOfFY"] = week_of_fy
weeks["Period"] = period
weeks["HolidayWeek"] = weeks["Week"].map(
    sales.groupby("Date")["IsHoliday"].first()
).map({True: "Y", False: "N"})

sales = sales.merge(weeks[["Week", "FY", "WeekOfFY", "Period"]], left_on="Date", right_on="Week")

# ---------------------------------------------------------------- fact tables
store_week = (
    sales.groupby(["Week", "Store"], as_index=False)
    .agg(Sales=("Weekly_Sales", "sum"))
)
dept_week = (
    sales.groupby(["Week", "Dept"], as_index=False)
    .agg(Sales=("Weekly_Sales", "sum"))
)

# 4. Every store and every department is reported in every week, so the workbook's
#    SUMIFS formulas never hit a missing row. A missing store-dept-week means zero
#    sales in the source, which is what the reindex below fills in.
full_stores = pd.MultiIndex.from_product(
    [weeks["Week"], sorted(stores["Store"])], names=["Week", "Store"]
)
store_week = (
    store_week.set_index(["Week", "Store"])
    .reindex(full_stores, fill_value=0)
    .reset_index()
    .merge(stores, on="Store", how="left")
    .merge(weeks[["Week", "FY", "WeekOfFY", "Period", "HolidayWeek"]], on="Week", how="left")
)

full_depts = pd.MultiIndex.from_product(
    [weeks["Week"], sorted(sales["Dept"].unique())], names=["Week", "Dept"]
)
dept_week = (
    dept_week.set_index(["Week", "Dept"])
    .reindex(full_depts, fill_value=0)
    .reset_index()
    .merge(weeks[["Week", "FY", "WeekOfFY", "Period", "HolidayWeek"]], on="Week", how="left")
)

# ---------------------------------------------------------------- checks
check = store_week[store_week["Period"].isin(["CY", "LY"])].groupby("Period")["Sales"].sum()
print(check.map("{:,.0f}".format))
print("chain change CY vs LY: {:.2%}".format(check["CY"] / check["LY"] - 1))
assert abs(store_week["Sales"].sum() - dept_week["Sales"].sum()) < 1, "fact tables do not reconcile"
assert store_week.groupby(["Week", "Store"]).size().max() == 1
assert dept_week.groupby(["Week", "Dept"]).size().max() == 1

# ---------------------------------------------------------------- write
store_week["Week"] = store_week["Week"].dt.strftime("%Y-%m-%d")
dept_week["Week"] = dept_week["Week"].dt.strftime("%Y-%m-%d")
weeks["Week"] = weeks["Week"].dt.strftime("%Y-%m-%d")

store_week[["Week", "FY", "WeekOfFY", "Store", "Type", "Size", "Sales", "HolidayWeek", "Period"]].to_csv(
    f"{CLEAN}/store_week.csv", index=False
)
dept_week[["Week", "FY", "WeekOfFY", "Dept", "Sales", "HolidayWeek", "Period"]].to_csv(
    f"{CLEAN}/dept_week.csv", index=False
)
weeks[["Week", "FY", "WeekOfFY", "Period", "HolidayWeek"]].to_csv(f"{CLEAN}/period_map.csv", index=False)

print("store_week rows:", len(store_week), "dept_week rows:", len(dept_week))
print("weeks:", len(weeks), "stores:", store_week["Store"].nunique(), "depts:", dept_week["Dept"].nunique())
print("total sales in source: {:,.0f}".format(sales["Weekly_Sales"].sum()))
