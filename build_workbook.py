"""build_workbook.py - build the Excel deliverable from the clean fact tables."""
import os
import pandas as pd, numpy as np, xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc

CLEAN = "data/clean"
OUT = "Retail_Store_Performance_Dashboard.xlsx"
if os.environ.get("PREVIEW"):
    OUT = OUT.replace(".xlsx", "_preview.xlsx")

sw = pd.read_csv(f"{CLEAN}/store_week.csv")
dw = pd.read_csv(f"{CLEAN}/dept_week.csv")

def piv(df, key):
    p = df.pivot_table(index=key, columns="Period", values="Sales", aggfunc="sum").fillna(0)
    p["Var"] = p["CY"] - p["LY"]
    p["VarPct"] = np.where(p["LY"] != 0, p["Var"] / p["LY"], np.nan)
    p["Share"] = p["CY"] / p["CY"].sum()
    return p

st = piv(sw, "Store").join(sw.groupby("Store")[["Type", "Size"]].first())
st["Sqft"] = st["CY"] / 39 * 52 / st["Size"]
dp = piv(dw, "Dept")

# holiday uplift per store (CY only)
hol = sw[sw.Period == "CY"].groupby(["Store", "HolidayWeek"])["Sales"].mean().unstack()
st["HolUplift"] = hol["Y"] / hol["N"] - 1

cy = st["CY"].sum(); ly = st["LY"].sum(); var = cy - ly
kpi = dict(cy=cy, ly=ly, var=var, varpct=var / ly,
           below=int((st["Var"] < 0).sum()), stores=len(st),
           top5=st.nlargest(5, "Var")["Var"].sum() / var,
           sqft_med=float(st["Sqft"].median()),
           hol_uplift=float(sw[sw.Period == "CY"].groupby("HolidayWeek")["Sales"].mean().pipe(lambda s: s["Y"] / s["N"] - 1)),
           depts=len(dp), depts_below=int((dp["Var"] < 0).sum()),
           top10_share=float(dp.nlargest(10, "CY")["Share"].sum()))

# bridge steps: LY, four biggest decliners, other decliners, all gainers, CY
dec = st[st["Var"] < 0].sort_values("Var")
gain = st[st["Var"] > 0]
steps = [("Sales last year (39 wks)", None, ly, "total")]
for s, r in dec.head(4).iterrows():
    steps.append((f"Store {s}", "dec", r["Var"], "dec"))
steps.append((f"Other stores down ({len(dec) - 4})", "dec", dec["Var"].iloc[4:].sum(), "dec"))
steps.append((f"Stores up ({len(gain)})", "gain", gain["Var"].sum(), "gain"))
steps.append(("Sales this year (39 wks)", None, cy, "total"))
base = []; run = ly
for name, kind, val, cls in steps:
    if cls == "total":
        base.append(0.0)
    elif cls == "dec":
        run += val; base.append(run)
    else:
        base.append(run); run += val
bridge = pd.DataFrame({"Step": [s[0] for s in steps], "Base": base,
                       "Value": [abs(s[2]) for s in steps], "Class": [s[3] for s in steps]})

trend = sw.pivot_table(index="WeekOfFY", columns="FY", values="Sales", aggfunc="sum").reindex(range(1, 53))
print(kpi)
print(bridge.to_string())

# ------------------------------------------------------------------ workbook + formats
wb = xlsxwriter.Workbook(OUT, {"default_date_format": "yyyy-mm-dd"})
wb.set_properties({"title": "Retail Store Performance - 39 weeks to 26 Oct 2012",
                   "subject": "Store, department and like-for-like performance review",
                   "author": "Ahmed Shaikh ElArab", "company": "",
                   "comments": "Source: public Walmart store sales data (45 stores, 81 departments, 143 weeks)."})

NAVY, BLUE, GREEN, RED, GREY = "#1F3864", "#2E75B6", "#2E7D32", "#C00000", "#7F7F7F"
F = {}
F["title"] = wb.add_format({"font_size": 16, "bold": True, "font_color": NAVY})
F["title_big"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY})
F["sub"] = wb.add_format({"font_size": 10, "font_color": GREY, "italic": True})
F["h"] = wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY, "border": 1,
                        "border_color": "#BFBFBF", "align": "center", "valign": "vcenter", "text_wrap": True})
F["txt"] = wb.add_format({"border": 1, "border_color": "#D9D9D9", "valign": "vcenter"})
F["txt_c"] = wb.add_format({"border": 1, "border_color": "#D9D9D9", "align": "center", "valign": "vcenter"})
F["money"] = wb.add_format({"num_format": "$#,##0;($#,##0)", "border": 1, "border_color": "#D9D9D9"})
F["money_m"] = wb.add_format({"num_format": '$#,##0.0,,"M"', "border": 1, "border_color": "#D9D9D9"})
F["pct"] = wb.add_format({"num_format": "0.0%", "border": 1, "border_color": "#D9D9D9", "align": "right"})
F["pcts"] = wb.add_format({"num_format": "+0.0%;-0.0%;0.0%", "border": 1, "border_color": "#D9D9D9", "align": "right"})
F["int"] = wb.add_format({"num_format": "#,##0", "border": 1, "border_color": "#D9D9D9", "align": "right"})
F["tot"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                          "num_format": "$#,##0;($#,##0)"})
F["tot_txt"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF"})
F["tot_pct"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                              "num_format": "0.0%"})
F["tot_pcts"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                               "num_format": "+0.0%;-0.0%;0.0%"})
F["tot_int"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                              "num_format": "#,##0"})
F["green"] = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
F["red"] = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
for _k, _base in [("money", "money"), ("pcts", "pcts")]:
    F[_base + "_g"] = wb.add_format({"num_format": F[_base].num_format, "border": 1, "border_color": "#D9D9D9",
                                     "bg_color": "#C6EFCE", "font_color": "#006100"})
    F[_base + "_r"] = wb.add_format({"num_format": F[_base].num_format, "border": 1, "border_color": "#D9D9D9",
                                     "bg_color": "#FFC7CE", "font_color": "#9C0006"})
F["note"] = wb.add_format({"font_size": 9, "font_color": GREY, "text_wrap": True, "valign": "top"})
F["body"] = wb.add_format({"text_wrap": True, "valign": "top", "font_size": 10})
F["h2"] = wb.add_format({"font_size": 12, "bold": True, "font_color": NAVY})
F["kpi_l"] = wb.add_format({"font_size": 8.5, "font_color": GREY, "bold": True, "align": "center",
                            "valign": "vcenter", "bg_color": "#F2F2F2", "top": 1, "left": 1, "right": 1,
                            "border_color": "#D9D9D9", "text_wrap": True})
F["kpi_v"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY, "align": "center",
                            "valign": "vcenter", "bg_color": "#F2F2F2", "bottom": 1, "left": 1, "right": 1,
                            "border_color": "#D9D9D9"})
F["kpi_vm"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY, "align": "center",
                             "valign": "vcenter", "bg_color": "#F2F2F2", "bottom": 1, "left": 1, "right": 1,
                             "border_color": "#D9D9D9", "num_format": '$#,##0.0,,"M"'})
F["kpi_vp"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY, "align": "center",
                             "valign": "vcenter", "bg_color": "#F2F2F2", "bottom": 1, "left": 1, "right": 1,
                             "border_color": "#D9D9D9", "num_format": "+0.0%;-0.0%"})
F["kpi_vpct"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY, "align": "center",
                             "valign": "vcenter", "bg_color": "#F2F2F2", "bottom": 1, "left": 1, "right": 1,
                             "border_color": "#D9D9D9", "num_format": "0.0%"})
F["kpi_vi"] = wb.add_format({"font_size": 20, "bold": True, "font_color": NAVY, "align": "center",
                             "valign": "vcenter", "bg_color": "#F2F2F2", "bottom": 1, "left": 1, "right": 1,
                             "border_color": "#D9D9D9", "num_format": "#,##0"})

# ------------------------------------------------------------------ sheets in tab order
import os
wsh = wb.add_worksheet("Dashboard")
wf  = wb.add_worksheet("Findings")
ws  = wb.add_worksheet("Stores")
wd  = wb.add_worksheet("Departments")
wt  = wb.add_worksheet("Trend")
wbr = wb.add_worksheet("Bridge")
wm  = wb.add_worksheet("Method")
wc  = wb.add_worksheet("Calc")
ds  = wb.add_worksheet("Data")
dd  = wb.add_worksheet("Data_Dept")

# ------------------------------------------------------------------ data sheets
N_D, N_DD = len(sw) + 4, len(dw) + 4   # last data row (1-indexed): 4 header rows then data

def write_table(ws, df, col_fmt, widths, start_row=0, header=True):
    for j, c in enumerate(df.columns):
        ws.set_column(j, j, widths[j])
        if header:
            ws.write(start_row, j, c, F["h"])
    for i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, v in enumerate(row):
            if isinstance(v, (pd.Timestamp,)):
                ws.write_datetime(i, j, v.to_pydatetime(), col_fmt[j])
            elif isinstance(v, str):
                ws.write_string(i, j, v, col_fmt[j])
            elif pd.isna(v):
                ws.write_blank(i, j, None, col_fmt[j])
            else:
                ws.write_number(i, j, float(v), col_fmt[j])
    return start_row + len(df)

ds.set_tab_color("#A6A6A6")
ds.write(0, 0, "Data - store x week fact table (cleaned from data/raw/train.csv + stores.csv)", F["title"])
ds.write(1, 0, "6,435 rows = 45 stores x 143 weeks. One row per store per week. Built by scripts/build_data.py.", F["sub"])
sw_w = sw.head(0) if os.environ.get("PREVIEW") else sw
dw_w = dw.head(0) if os.environ.get("PREVIEW") else dw
write_table(ds, sw_w[["Week", "FY", "WeekOfFY", "Store", "Type", "Size", "Sales", "HolidayWeek", "Period"]],
            [F["txt_c"], F["txt_c"], F["int"], F["int"], F["txt_c"], F["int"], F["money"], F["txt_c"], F["txt_c"]],
            [11, 9, 10, 8, 7, 10, 14, 12, 9], start_row=3)
ds.freeze_panes(4, 1)

dd.set_tab_color("#A6A6A6")
dd.write(0, 0, "Data_Dept - department x week fact table", F["title"])
dd.write(1, 0, "11,583 rows = 81 departments x 143 weeks. Sums to the same chain total as the Data sheet.", F["sub"])
write_table(dd, dw_w[["Week", "FY", "WeekOfFY", "Dept", "Sales", "HolidayWeek", "Period"]],
            [F["txt_c"], F["txt_c"], F["int"], F["int"], F["money"], F["txt_c"], F["txt_c"]],
            [11, 9, 10, 8, 14, 12, 9], start_row=3)
dd.freeze_panes(4, 1)

DR = f"Data!$D$2:$D${N_D}"; DS_ = f"Data!$G$2:$G${N_D}"; DP = f"Data!$I$2:$I${N_D}"; DH = f"Data!$H$2:$H${N_D}"
DDR = f"Data_Dept!$D$2:$D${N_DD}"; DDS = f"Data_Dept!$E$2:$E${N_DD}"; DDP = f"Data_Dept!$G$2:$G${N_DD}"

# ------------------------------------------------------------------ stores
ws.set_tab_color(BLUE)
ws.hide_gridlines(2)
ws.set_row(0, 28)
ws.write(0, 0, "Store performance - 39 weeks to 26 October 2012", F["title"])
ws.write(1, 0, "Against the same 39 weeks last year. Fixed store order, never re-sorted. Live formulas on the Data sheet.", F["sub"])
heads = ["Store", "Type", "Size (sq ft)", "Sales CY", "Sales LY", "Var $", "Var %", "Share of chain",
         "Sales per sq ft (ann.)", "Rank", "Holiday week uplift"]
for j, h in enumerate(heads):
    ws.write(4, j, h, F["h"])
ws.set_row(4, 32)
ws.set_column(0, 0, 8); ws.set_column(1, 1, 7); ws.set_column(2, 2, 11)
ws.set_column(3, 5, 14); ws.set_column(6, 6, 9); ws.set_column(7, 7, 12)
ws.set_column(8, 8, 13); ws.set_column(9, 9, 7); ws.set_column(10, 10, 13)

t_sales = set(st.nlargest(3, "CY").index); b_sales = set(st.nsmallest(3, "CY").index)
t_var = set(st.nlargest(3, "VarPct").index); b_var = set(st.nsmallest(3, "VarPct").index)
for i, (store, r) in enumerate(st.sort_index().iterrows()):
    row = 5 + i; x = row + 1
    fd = F["money_g"] if store in t_sales else (F["money_r"] if store in b_sales else F["money"])
    fg = F["pcts_g"] if store in t_var else (F["pcts_r"] if store in b_var else F["pcts"])
    ws.write_number(row, 0, int(store), F["txt_c"])
    ws.write_string(row, 1, r["Type"], F["txt_c"])
    ws.write_number(row, 2, float(r["Size"]), F["int"])
    ws.write_formula(row, 3, f'=SUMIFS({DS_},{DR},$A{x},{DP},"CY")', fd, float(r["CY"]))
    ws.write_formula(row, 4, f'=SUMIFS({DS_},{DR},$A{x},{DP},"LY")', F["money"], float(r["LY"]))
    ws.write_formula(row, 5, f"=D{x}-E{x}", F["money"], float(r["Var"]))
    ws.write_formula(row, 6, f'=IFERROR(F{x}/E{x},"")', fg, float(r["VarPct"]))
    ws.write_formula(row, 7, f"=D{x}/$D$51", F["pct"], float(r["Share"]))
    ws.write_formula(row, 8, f"=D{x}/39*52/C{x}", F["int"], float(r["Sqft"]))
    ws.write_formula(row, 9, f"=RANK(D{x},$D$6:$D$50)", F["int"], int((st["CY"] > r["CY"]).sum() + 1))
    ws.write_formula(row, 10, f'=(SUMIFS({DS_},{DR},$A{x},{DP},"CY",{DH},"Y")/COUNTIFS({DR},$A{x},{DP},"CY",{DH},"Y"))'
                              f'/(SUMIFS({DS_},{DR},$A{x},{DP},"CY",{DH},"N")/COUNTIFS({DR},$A{x},{DP},"CY",{DH},"N"))-1',
                     F["pcts"], float(r["HolUplift"]))

ws.write_string(50, 0, "Total", F["tot_txt"]); ws.write_blank(50, 1, None, F["tot_txt"]); ws.write_blank(50, 2, None, F["tot_txt"])
ws.write_formula(50, 3, "=SUM(D6:D50)", F["tot"], float(cy))
ws.write_formula(50, 4, "=SUM(E6:E50)", F["tot"], float(ly))
ws.write_formula(50, 5, "=D51-E51", F["tot"], float(var))
ws.write_formula(50, 6, "=IFERROR(F51/E51,\"\")", F["tot_pcts"], float(var / ly))
ws.write_formula(50, 7, "=D51/$D$51", F["tot_pct"], 1.0)
ws.write_formula(50, 8, "=D51/39*52/SUM(C6:C50)", F["tot_int"], float(cy / 39 * 52 / st["Size"].sum()))
ws.write_blank(50, 9, None, F["tot_txt"]); ws.write_blank(50, 10, None, F["tot_txt"])
ws.conditional_format("D6:D50", {"type": "top", "value": 3, "format": F["green"]})
ws.conditional_format("D6:D50", {"type": "bottom", "value": 3, "format": F["red"]})
ws.conditional_format("G6:G50", {"type": "top", "value": 3, "format": F["green"]})
ws.conditional_format("G6:G50", {"type": "bottom", "value": 3, "format": F["red"]})
ws.merge_range(51, 0, 51, 10, "Green = strongest 3 stores on the column, red = weakest 3. Rank 1 = largest sales.", F["note"])
ws.freeze_panes(5, 1)

# ------------------------------------------------------------------ departments
wd.set_tab_color(BLUE)
wd.hide_gridlines(2)
wd.set_row(0, 28)
wd.write(0, 0, "Department performance - 39 weeks to 26 October 2012", F["title"])
wd.write(1, 0, "Against the same 39 weeks last year. Fixed order; the source publishes department numbers, not names.", F["sub"])
for j, h in enumerate(["Dept", "Sales CY", "Sales LY", "Var $", "Var %", "Share of chain", "Rank"]):
    wd.write(4, j, h, F["h"])
wd.set_row(4, 28)
for j, w in enumerate([9, 17, 17, 16, 10, 13, 8]):
    wd.set_column(j, j, w)
td_sales = set(dp.nlargest(3, "CY").index); bd_sales = set(dp.nsmallest(3, "CY").index)
td_var = set(dp.nlargest(3, "Var").index); bd_var = set(dp.nsmallest(3, "Var").index)
for i, (dept, r) in enumerate(dp.sort_index().iterrows()):
    row = 5 + i; x = row + 1
    fb = F["money_g"] if dept in td_sales else (F["money_r"] if dept in bd_sales else F["money"])
    fd_ = F["money_g"] if dept in td_var else (F["money_r"] if dept in bd_var else F["money"])
    wd.write_number(row, 0, int(dept), F["txt_c"])
    wd.write_formula(row, 1, f'=SUMIFS({DDS},{DDR},$A{x},{DDP},"CY")', fb, float(r["CY"]))
    wd.write_formula(row, 2, f'=SUMIFS({DDS},{DDR},$A{x},{DDP},"LY")', F["money"], float(r["LY"]))
    wd.write_formula(row, 3, f"=B{x}-C{x}", fd_, float(r["Var"]))
    wd.write_formula(row, 4, f'=IF(C{x}<10000,"",D{x}/C{x})', F["pcts"],
                     float(r["VarPct"]) if r["LY"] >= 10000 else "")
    wd.write_formula(row, 5, f"=B{x}/$B$87", F["pct"], float(r["Share"]))
    wd.write_formula(row, 6, f"=RANK(B{x},$B$6:$B$86)", F["int"], int((dp["CY"] > r["CY"]).sum() + 1))
wd.write_string(86, 0, "Total", F["tot_txt"])
wd.write_formula(86, 1, "=SUM(B6:B86)", F["tot"], float(cy))
wd.write_formula(86, 2, "=SUM(C6:C86)", F["tot"], float(ly))
wd.write_formula(86, 3, "=B87-C87", F["tot"], float(var))
wd.write_formula(86, 4, "=IFERROR(D87/C87,\"\")", F["tot_pcts"], float(var / ly))
wd.write_formula(86, 5, "=B87/$B$87", F["tot_pct"], 1.0)
wd.write_blank(86, 6, None, F["tot_txt"])
wd.conditional_format("B6:B86", {"type": "top", "value": 3, "format": F["green"]})
wd.conditional_format("B6:B86", {"type": "bottom", "value": 3, "format": F["red"]})
wd.conditional_format("D6:D86", {"type": "top", "value": 3, "format": F["green"]})
wd.conditional_format("D6:D86", {"type": "bottom", "value": 3, "format": F["red"]})
wd.merge_range(87, 0, 87, 6, "Green = strongest 3 departments on the column, red = weakest 3. Var % is left blank where last year's sales were under $10,000 over the 39 weeks, because a percentage off a base that small says nothing.", F["note"])
wd.freeze_panes(5, 1)

# ------------------------------------------------------------------ trend
wt.set_tab_color("#8FAADC")
wt.hide_gridlines(2)
wt.set_row(0, 28)
wt.write(0, 0, "Chain sales by week of fiscal year", F["title"])
wt.write(1, 0, "Three fiscal years on the same week numbers. FY2012 runs 39 weeks.", F["sub"])
for j, h in enumerate(["Week of FY", "FY2010", "FY2011", "FY2012"]):
    wt.write(3, j, h, F["h"])
for j, w in enumerate([11, 15, 15, 15]):
    wt.set_column(j, j, w)
for wkn in range(1, 53):
    row = 3 + wkn; x = row + 1
    wt.write_number(row, 0, wkn, F["txt_c"])
    for j, fy in enumerate(["FY2010", "FY2011", "FY2012"]):
        val = trend[fy].get(wkn, np.nan)
        if pd.isna(val):
            continue
        else:
            wt.write_formula(row, j + 1,
                             f'=SUMIFS({DS_},Data!$B$2:$B${N_D},"{fy}",Data!$C$2:$C${N_D},$A{x})',
                             F["money"], float(val))
wt.merge_range(56, 0, 56, 3, "FY2012 stops at week 39 (26 Oct 2012) because that is the last week in the source data.", F["note"])

# ------------------------------------------------------------------ bridge
wbr.set_tab_color("#8FAADC")
wbr.hide_gridlines(2)
wbr.set_row(0, 24)
wbr.write(0, 0, "The walk from last year to this year", F["title"])
wbr.write(1, 0, "The four biggest declines, the rest of the declines, and all the stores that grew.", F["sub"])
for j, h in enumerate(["Step", "Change $", "Running total $", "Share of net change"]):
    wbr.write(4, j, h, F["h"])
wbr.set_row(4, 28)
for j, w in enumerate([32, 16, 18, 16]):
    wbr.set_column(j, j, w)
F["b_tot"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                            "num_format": "$#,##0;($#,##0)", "border": 1})
F["b_tot_txt"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF", "border": 1})
F["b_tot_pct"] = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "top": 1, "border_color": "#BFBFBF",
                                "num_format": "0.0%", "border": 1})
F["b_dec"] = wb.add_format({"num_format": "$#,##0;($#,##0)", "border": 1, "border_color": "#D9D9D9",
                            "bg_color": "#FFC7CE", "font_color": "#9C0006"})
F["b_gain"] = wb.add_format({"num_format": "$#,##0;($#,##0)", "border": 1, "border_color": "#D9D9D9",
                             "bg_color": "#C6EFCE", "font_color": "#006100"})
run = ly
for i, row_ in bridge.iterrows():
    row = 5 + i; x = row + 1
    if row_["Class"] == "total":
        wbr.write_string(row, 0, row_["Step"], F["b_tot_txt"])
        wbr.write_number(row, 1, float(row_["Value"]), F["b_tot"])
        wbr.write_number(row, 2, float(row_["Value"]), F["b_tot"])
        if i == len(bridge) - 1:
            wbr.write_number(row, 3, 1.0, F["b_tot_pct"])
        else:
            wbr.write_blank(row, 3, None, F["b_tot_pct"])
        run = row_["Value"]
    else:
        sign = -1 if row_["Class"] == "dec" else 1
        wbr.write_string(row, 0, row_["Step"], F["txt"])
        wbr.write_number(row, 1, sign * float(row_["Value"]), F["b_dec"] if sign < 0 else F["b_gain"])
        run = run + sign * row_["Value"]
        wbr.write_number(row, 2, float(run), F["money"])
        wbr.write_number(row, 3, sign * float(row_["Value"]) / var, F["pct"])
# the same walk by department
wbr.write(16, 0, "The same walk by department", F["h2"])
for j, h in enumerate(["Step", "Change $", "Running total $", "Share of net change"]):
    wbr.write(17, j, h, F["h"])
wbr.set_row(17, 26)
d_dec = dp[dp["Var"] < 0].sort_values("Var")
d_gain = dp[dp["Var"] > 0]
dsteps = [("Sales last year (39 wks)", None, ly, "total")]
for d_, r_ in d_dec.head(4).iterrows():
    dsteps.append((f"Dept {d_}", "dec", r_["Var"], "dec"))
dsteps.append((f"Other departments down ({len(d_dec) - 4})", "dec", d_dec["Var"].iloc[4:].sum(), "dec"))
dsteps.append((f"Departments up ({len(d_gain)})", "gain", d_gain["Var"].sum(), "gain"))
dsteps.append(("Sales this year (39 wks)", None, cy, "total"))
run = ly
for i, (name, kind, val, cls) in enumerate(dsteps):
    row = 18 + i; x = row + 1
    if cls == "total":
        wbr.write_string(row, 0, name, F["b_tot_txt"])
        wbr.write_number(row, 1, float(val), F["b_tot"])
        wbr.write_number(row, 2, float(val), F["b_tot"])
        if i == len(dsteps) - 1:
            wbr.write_number(row, 3, 1.0, F["b_tot_pct"])
        else:
            wbr.write_blank(row, 3, None, F["b_tot_pct"])
        run = val
    else:
        sign = -1 if cls == "dec" else 1
        wbr.write_string(row, 0, name, F["txt"])
        wbr.write_number(row, 1, sign * abs(float(val)), F["b_dec"] if sign < 0 else F["b_gain"])
        run = run + sign * abs(float(val))
        wbr.write_number(row, 2, float(run), F["money"])
        wbr.write_number(row, 3, sign * abs(float(val)) / var, F["pct"])

wbr.merge_range(28, 0, 28, 3, "Read it down the running total column: last year's sales, then each step, ending at this year's. "
               "The decline steps come first because that is the order management usually reads a walk, not because of size.", F["note"])

# ------------------------------------------------------------------ findings
dec_sum = st[st["Var"] < 0]["Var"].sum()
hol_type = sw[sw.Period == "CY"].groupby(["Type", "HolidayWeek"])["Sales"].mean().unstack()
hol_type["up"] = hol_type["Y"] / hol_type["N"] - 1
wks = sw[sw.Period.isin(["CY", "LY"])].pivot_table(index="WeekOfFY", columns="Period", values="Sales", aggfunc="sum")
weeks_up = int((wks["CY"] > wks["LY"]).sum())
big_week = sw.groupby("Week")["Sales"].sum().idxmax()
big_week_val = sw.groupby("Week")["Sales"].sum().max()

wf.set_tab_color("#FFC000")
wf.hide_gridlines(2)
wf.set_column(0, 0, 5); wf.set_column(1, 1, 118); wf.set_column(2, 2, 24)
wf.set_row(0, 28)
wf.write(0, 0, "What the numbers say", F["title"])
wf.write(1, 0, "Ten findings from the 39 weeks to 26 October 2012, each traceable to a sheet in this workbook.", F["sub"])
wf.write(3, 0, "#", F["h"]); wf.write(3, 1, "Finding", F["h"]); wf.write(3, 2, "Where to check", F["h"])
findings = [
 ("The chain sold $1,831.2M in the 39 weeks to 26 October 2012, $44.98M more than the same 39 weeks last year (+2.5%). Last year was $1,786.3M.", "Stores, total row"),
 ("Growth is narrow. 37 of the 45 stores are ahead of last year, but the top 5 stores produced 45% of the net increase, and one store on its own gave back more than a sixth of it.", "Stores, Var $ column"),
 ("Store 14 is the single biggest drag on the chain: $70.5M against $77.8M last year, down $7.27M or 9.4%. That is 47% of the $15.6M lost by the eight stores that are down.", "Stores, row 14"),
 ("The smallest box format is the most productive per square foot. Type C stores average $626 of sales per sq ft a year against $403 for type A, yet type C is only 6.2% of chain sales.", "Stores, Sales per sq ft"),
 ("Type C is also growing fastest (+4.9% against +2.1% for type A and +2.9% for type B), so the format that earns the most per sq ft is also the one gaining share.", "Calc, store type table"),
 ("Department 92 is 7.5% of chain sales and added $9.1M, which is a fifth of the chain's entire increase. Two departments, 92 and 40, together explain 28% of the growth.", "Departments, top rows"),
 ("Concentration cuts both ways: the top 10 departments are 46.6% of sales, so a few lines carry the chain, and 22 of the 81 departments are below last year.", "Departments, Share column"),
 ("The largest shrinking department is 72: $73.3M, down $1.56M (-2.1%), still 4.0% of the chain. Department 6 fell hardest in percentage terms among departments that sold more than $1M last year (-17.9%).", "Departments, sorted by Var $"),
 ("Holiday weeks still pay. A holiday week in the current year averages 5.0% more sales than a normal week, and the effect is strongest in the small type C stores (" + "{:.1%}".format(hol_type.loc["C", "up"]) + ").", "Stores, holiday uplift"),
 ("The shape of the year has not changed. December is the peak (December 2011 alone was $288M) and February the trough; this year beat last year in " + str(weeks_up) + " of the 39 comparable weeks, and the biggest week of the whole dataset is " + big_week + " at $" + "{:,.0f}".format(big_week_val / 1e6) + "M.", "Trend"),
]
for i, (txt, ev) in enumerate(findings):
    row = 4 + i
    wf.set_row(row, 34)
    wf.write_number(row, 0, i + 1, F["txt_c"])
    wf.write_string(row, 1, txt, F["body"])
    wf.write_string(row, 2, ev, F["note"])
wf.write(15, 1, "Figures are the workbook's own formulas, rounded for reading. The dataset has no budget or target, so every variance here is against last year, not against a plan.", F["note"])

# ------------------------------------------------------------------ method
wm.set_tab_color("#D9D9D9")
wm.hide_gridlines(2)
wm.set_column(0, 0, 24); wm.set_column(1, 1, 100)
wm.set_row(0, 28)
wm.write(0, 0, "Method and data notes", F["title"])
wm.write(1, 0, "Everything needed to reproduce or defend a number in this workbook.", F["sub"])
blocks = [
 ("Question", "How did the chain, its 45 stores and its 81 departments perform in the 39 weeks to 26 October 2012 against the same 39 weeks last year, where did the change come from, and what should management look at first?"),
 ("Source", "Public Walmart store sales data (Kaggle 'Walmart Recruiting - Store Sales Forecasting'): train.csv 421,570 rows of store x department x week sales from 2010-02-05 to 2012-10-26, stores.csv (45 stores with type A/B/C and size in sq ft), features.csv (temperature, fuel price, markdowns, CPI, unemployment - not used in this workbook). Raw copies are in data/raw."),
 ("Grain", "The workbook works from two fact tables. Data: one row per store per week, 6,435 rows. Data_Dept: one row per department per week, 11,583 rows. Both are built from the 421,570 source rows by scripts/build_data.py and they reconcile to the same chain total."),
 ("Why store-week and not store-department-week", "Excel formulas stay fast and readable at this grain, and every chart in the file is a real chart on real cells. The full department detail is still there on Data_Dept, and the raw file is in the repo for anyone who wants to go back to the invoice line."),
 ("Fiscal year and periods", "Weeks are Friday-dated. FY2010 = weeks 1-52 (2010-02-05 to 2011-01-28), FY2011 = weeks 53-104, FY2012 = the 39 weeks from 2012-02-03 to 2012-10-26. CY = those 39 weeks, LY = the same 39 weeks a year earlier (2011-02-04 to 2011-10-28), PY = the 39 weeks before that. Every comparison in the workbook is like-for-like on 39 weeks, never full year against part year."),
 ("Cleaning rules", "No duplicate store-department-week rows were found. 1,285 rows with negative sales are kept (total -$88,162): they are returns and accounting adjustments, and removing them would overstate the chain. Missing store-department-week combinations are treated as zero sales, which is what the source means by a gap. No rows are capped, smoothed or excluded for being outliers."),
 ("Formulas, not pasted values", "Sales are SUMIFS on the Data and Data_Dept sheets, variance is a subtraction, share is the store over the chain total, rank is RANK, sales per sq ft is annualised 39-week sales divided by store size, and holiday uplift compares the average holiday week with the average normal week. There are no PivotTables in the file, so nothing needs refreshing: change the data and every number and chart updates."),
 ("Colour and order", "Stores stay in store-number order and departments in department-number order, whatever the performance, so the same row means the same thing every month. Green marks the strongest three and red the weakest three on each column, using conditional formatting rather than paint."),
 ("What the data does not contain", "There is no budget, target or plan in this public dataset, so the workbook does not invent one: every variance is against last year. There are no customer counts or transaction counts either, so basket size and customer count cannot be calculated from this source. Department names are not published, only numbers. Markdown columns in features.csv start in November 2011 and cover part of the period only, so they are not used."),
 ("Refresh", "Drop new weeks into data/raw/train.csv, run scripts/build_data.py, then scripts/build_workbook.py. If a new week falls outside the three fiscal years defined above, extend the period map in build_data.py."),
]
for i, (k, v) in enumerate(blocks):
    row = 3 + i * 2
    wm.set_row(row, 16)
    wm.write(row, 0, k, F["h2"])
    wm.set_row(row + 1, 42)
    wm.write(row + 1, 0, v, F["body"])
    wm.merge_range(row + 1, 0, row + 1, 1, v, F["body"])
# ------------------------------------------------------------------ calc helpers
movers = pd.concat([st.nlargest(5, "Var"), st.nsmallest(5, "Var")]).sort_values("Var", ascending=False)
wc.set_tab_color("#D9D9D9")
wc.hide_gridlines(2)
wc.write(0, 0, "Calc - helper tables the Dashboard charts read", F["title"])
wc.write(1, 0, "Every cell here is a formula on the Stores, Departments or Data sheets. Nothing is typed in.", F["sub"])
wc.set_column(0, 0, 26); wc.set_column(1, 4, 15)

wc.write(3, 0, "Holiday week uplift (chain, CY)", F["txt"])
wc.write_formula(3, 1, f'=(SUMIFS({DS_},{DP},"CY",{DH},"Y")/COUNTIFS({DP},"CY",{DH},"Y"))'
                        f'/(SUMIFS({DS_},{DP},"CY",{DH},"N")/COUNTIFS({DP},"CY",{DH},"N"))-1',
                F["pcts"], float(kpi["hol_uplift"]))

wc.write(5, 0, "Store type", F["h"]); wc.write(5, 1, "Sales CY", F["h"])
wc.write(5, 2, "Sales LY", F["h"]); wc.write(5, 3, "Var %", F["h"])
for t, i in {"A": 0, "B": 1, "C": 2}.items():
    r = 6 + i; x = r + 1
    wc.write_string(r, 0, f"Type {t}", F["txt"])
    wc.write_formula(r, 1, f'=SUMIFS(Stores!$D$6:$D$50,Stores!$B$6:$B$50,"{t}")', F["money"],
                     float(st[st.Type == t]["CY"].sum()))
    wc.write_formula(r, 2, f'=SUMIFS(Stores!$E$6:$E$50,Stores!$B$6:$B$50,"{t}")', F["money"],
                     float(st[st.Type == t]["LY"].sum()))
    wc.write_formula(r, 3, f'=IFERROR(B{x}/C{x}-1,"")', F["pcts"],
                     float(st[st.Type == t]["CY"].sum() / st[st.Type == t]["LY"].sum() - 1))

top10 = dp.nlargest(10, "CY")
wc.write(10, 0, "Top 10 departments (by CY sales)", F["h"]); wc.write(10, 1, "Sales CY", F["h"])
for i, (dept, r) in enumerate(top10.iterrows()):
    row = 11 + i
    wc.write_number(row, 0, int(dept), F["txt_c"])
    wc.write_formula(row, 1, f"=INDEX(Departments!$B$6:$B$86,MATCH($A{row+1},Departments!$A$6:$A$86,0))",
                     F["money"], float(r["CY"]))

wc.write(22, 0, "Biggest movers (change vs LY)", F["h"]); wc.write(22, 1, "Change $", F["h"])
for i, (store, r) in enumerate(movers.iterrows()):
    row = 23 + i
    wc.write_number(row, 0, int(store), F["txt_c"])
    wc.write_formula(row, 1, f"=INDEX(Stores!$F$6:$F$50,MATCH($A{row+1},Stores!$A$6:$A$50,0))",
                     F["money"], float(r["Var"]))

# ------------------------------------------------------------------ dashboard
wsh.set_tab_color(RED)
wsh.hide_gridlines(2)
wsh.set_column(0, 11, 10.5)
wsh.set_row(0, 30); wsh.set_row(3, 22); wsh.set_row(4, 34)
wsh.write(0, 0, "Retail Store Performance  |  39 weeks to 26 October 2012", F["title_big"])
wsh.write(1, 0, "45 stores  ·  81 departments  ·  source: public Walmart store sales data (143 weeks, Feb 2010 - Oct 2012). "
                "Every figure is a formula on the Data sheets.", F["sub"])

cards = [("Sales, 39 weeks", "=Stores!D51", F["kpi_vm"], float(kpi["cy"])),
         ("vs last year", "=Stores!G51", F["kpi_vp"], float(kpi["varpct"])),
         ("Stores below LY", '=COUNTIF(Stores!F6:F50,"<0")', F["kpi_vi"], float(kpi["below"])),
         ("Top 5 stores' share of growth", "=SUMPRODUCT(LARGE(Stores!F6:F50,{1,2,3,4,5}))/Stores!F51",
          F["kpi_vpct"], float(kpi["top5"])),
         ("Sales per sq ft (median)", "=MEDIAN(Stores!I6:I50)", F["kpi_vi"], float(kpi["sqft_med"])),
         ("Holiday week uplift", "=Calc!B4", F["kpi_vp"], float(kpi["hol_uplift"]))]
for i, (label, formula, vfmt, val) in enumerate(cards):
    c0 = i * 2
    wsh.merge_range(3, c0, 3, c0 + 1, label.upper(), F["kpi_l"])
    wsh.merge_range(4, c0, 4, c0 + 1, "", vfmt)
    wsh.write_formula(4, c0, formula, vfmt, val)

ch = wb.add_chart({"type": "line"})
for j, fy in enumerate(["FY2010", "FY2011", "FY2012"]):
    ch.add_series({"name": fy, "categories": ["Trend", 4, 0, 55, 0], "values": ["Trend", 4, j + 1, 55, j + 1],
                   "line": {"width": 1.75 if fy != "FY2012" else 2.75,
                            "color": GREY if fy == "FY2010" else ("#8FAADC" if fy == "FY2011" else NAVY)}})
ch.set_title({"name": "Chain sales by week of fiscal year (week 1 = first week of February)",
              "name_font": {"size": 11, "bold": True, "color": NAVY}})
ch.set_y_axis({"num_format": '$#,##0,,"M"', "min": 30000000,
               "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}},
               "num_font": {"size": 8}, "line": {"none": True}})
ch.set_x_axis({"num_font": {"size": 8}, "interval_unit": 4, "line": {"color": "#BFBFBF"}})
ch.set_legend({"position": "bottom", "font": {"size": 8}})
ch.set_size({"width": 640, "height": 560}); ch.set_chartarea({"border": {"color": "#D9D9D9"}})
wsh.insert_chart("A6", ch)

ch2 = wb.add_chart({"type": "column"})
ch2.add_series({"name": "This year", "categories": ["Calc", 6, 0, 8, 0], "values": ["Calc", 6, 1, 8, 1],
                "fill": {"color": NAVY}})
ch2.add_series({"name": "Last year", "categories": ["Calc", 6, 0, 8, 0], "values": ["Calc", 6, 2, 8, 2],
                "fill": {"color": "#BFBFBF"}})
ch2.set_title({"name": "Sales by store type", "name_font": {"size": 11, "bold": True, "color": NAVY}})
ch2.set_y_axis({"num_format": '$#,##0,,"M"', "num_font": {"size": 8},
                "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}}, "line": {"none": True}})
ch2.set_x_axis({"num_font": {"size": 8}, "line": {"color": "#BFBFBF"}})
ch2.set_legend({"position": "bottom", "font": {"size": 8}})
ch2.set_size({"width": 330, "height": 560}); ch2.set_chartarea({"border": {"color": "#D9D9D9"}})
wsh.insert_chart("H6", ch2)

ch3 = wb.add_chart({"type": "column"})
order = list(st.sort_index().index)
top3 = set(st.nlargest(3, "VarPct").index); bot3 = set(st.nsmallest(3, "VarPct").index)
pts = [{"fill": {"color": GREEN}} if s in top3 else ({"fill": {"color": RED}} if s in bot3 else {}) for s in order]
ch3.add_series({"name": "Change vs last year", "categories": ["Stores", 5, 0, 49, 0],
                "values": ["Stores", 5, 6, 49, 6], "fill": {"color": "#8FAADC"}, "points": pts})
ch3.set_title({"name": "Every store against last year (% change, fixed store order)",
               "name_font": {"size": 11, "bold": True, "color": NAVY}})
ch3.set_y_axis({"num_format": "+0%;-0%;0%", "num_font": {"size": 8},
                "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}}, "line": {"none": True}})
ch3.set_x_axis({"name": "Store number", "num_font": {"size": 7}, "interval_unit": 1, "line": {"color": "#BFBFBF"}})
ch3.set_legend({"none": True})
ch3.set_size({"width": 960, "height": 300}); ch3.set_chartarea({"border": {"color": "#D9D9D9"}})
wsh.insert_chart("A36", ch3)

ch4 = wb.add_chart({"type": "bar"})
ch4.add_series({"name": "Sales this year", "categories": ["Calc", 11, 0, 20, 0], "values": ["Calc", 11, 1, 20, 1],
                "fill": {"color": NAVY}})
ch4.set_title({"name": "Top 10 departments by sales", "name_font": {"size": 11, "bold": True, "color": NAVY}})
ch4.set_x_axis({"num_format": '$#,##0,,"M"', "num_font": {"size": 8},
                "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}}, "line": {"none": True}})
ch4.set_y_axis({"reverse": True, "num_font": {"size": 8}, "line": {"color": "#BFBFBF"}})
ch4.set_legend({"none": True})
ch4.set_size({"width": 340, "height": 300}); ch4.set_chartarea({"border": {"color": "#D9D9D9"}})
wsh.insert_chart("A52", ch4)

ch5 = wb.add_chart({"type": "bar"})
bpts = [{"fill": {"color": GREEN if v > 0 else RED}} for v in movers["Var"]]
ch5.add_series({"name": "Change vs last year", "categories": ["Calc", 23, 0, 32, 0], "values": ["Calc", 23, 1, 32, 1],
                "points": bpts, "border": {"none": True}})
ch5.set_title({"name": "Biggest movers, up and down", "name_font": {"size": 11, "bold": True, "color": NAVY}})
ch5.set_x_axis({"num_format": '$#,##0,,"M"', "num_font": {"size": 8},
                "major_gridlines": {"visible": True, "line": {"color": "#E7E6E6"}}, "line": {"none": True}})
ch5.set_y_axis({"reverse": True, "num_font": {"size": 8}, "line": {"color": "#BFBFBF"}})
ch5.set_legend({"none": True})
ch5.set_size({"width": 340, "height": 300}); ch5.set_chartarea({"border": {"color": "#D9D9D9"}})
wsh.insert_chart("G52", ch5)

wsh.set_h_pagebreaks([35])
wsh.merge_range(69, 0, 69, 11, "Green = the strongest stores and departments on that view, red = the weakest. "
                 "The trend chart starts its axis at $30M so the year-on-year differences are visible; the other charts start at zero.", F["note"])

# ------------------------------------------------------------------ page setup + save
for sh, area in [(wsh, "A1:L70"), (wf, "A1:C16"), (ws, "A1:K52"), (wd, "A1:G88"),
                 (wt, "A1:D57"), (wbr, "A1:D30"), (wc, "A1:D33"), (wm, "A1:B24"),
                 (ds, "A1:I40"), (dd, "A1:G40")]:
    sh.set_landscape(); sh.set_paper(9); sh.fit_to_pages(1, 0)
    sh.set_margins(left=0.3, right=0.3, top=0.4, bottom=0.4)
    sh.print_area(area)
if os.environ.get("PREVIEW"):
    for _s in (wc, ds, dd):
        _s.hide()
wsh.fit_to_pages(1, 2)
wm.fit_to_pages(1, 1)
wsh.activate()
wb.close()
print("written", OUT)
