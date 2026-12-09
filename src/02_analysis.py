# -*- coding: utf-8 -*-
"""
ภารกิจที่ 2 (EDA) และ ภารกิจที่ 3 (ตอบคำถามบริหาร 5 ข้อ) — ร้านกาแฟภูเหนือ
รัน:  python src/02_analysis.py   (ต้องรัน 01_clean.py ก่อน)
เอาต์พุต: 02_Method/eda/*.png|csv , 03_Results/*.csv|png , 03_Results/results.json
"""
import sys, json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

sys.stdout.reconfigure(encoding="utf-8")
pd.set_option("display.width", 220); pd.set_option("display.max_columns", 30)
ROOT = Path(__file__).resolve().parents[1]
EDA, RES = ROOT / "02_Method" / "eda", ROOT / "03_Results"
EDA.mkdir(parents=True, exist_ok=True); RES.mkdir(exist_ok=True)

for f in ["C:/Windows/Fonts/LeelawUI.ttf", "C:/Windows/Fonts/tahoma.ttf"]:
    if Path(f).exists():
        font_manager.fontManager.addfont(f)
        plt.rcParams["font.family"] = font_manager.FontProperties(fname=f).get_name(); break
plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "figure.dpi": 110,
                     "axes.titleweight": "bold", "axes.titlesize": 12})
C1, C2, C3, GREY = "#2F6B4F", "#C8873A", "#7A4E2D", "#9AA0A6"
SRC = "ที่มา: Sales_cleaned.csv v1.0 | 1 ธ.ค. 2568 – 30 พ.ย. 2569"

def save(fig, path, note=SRC):
    fig.text(0.01, 0.005, note, fontsize=7, color="#666")
    fig.tight_layout(rect=(0, 0.03, 1, 1)); fig.savefig(path, dpi=130); plt.close(fig)

s = pd.read_csv(ROOT / "01_Data" / "Sales_cleaned.csv", encoding="utf-8-sig")
s["SaleDate"] = pd.to_datetime(s.SaleDate)
fin = s[s.is_valid_fin].copy()                       # ตัวชี้วัดการเงิน/เมนู
finb = fin[fin.is_valid_branch].copy()               # ตัวชี้วัดการเงินรายสาขา
DAYS = 365
DOW = ["จันทร์", "อังคาร", "พุธ", "พฤหัสบดี", "ศุกร์", "เสาร์", "อาทิตย์"]
cal = pd.DataFrame({"d": pd.date_range("2025-12-01", "2026-11-30")})
DOW_DAYS = cal.d.dt.day_of_week.map(dict(enumerate(DOW))).value_counts().reindex(DOW)   # จำนวนวันแต่ละวันในสัปดาห์
R = {"data_version": "v1.0", "period": "2025-12-01 ถึง 2026-11-30 (365 วัน)", "dow_days": DOW_DAYS.to_dict()}

def agg_fin(df, by):
    g = df.groupby(by).agg(lines=("SaleID", "count"), units=("Quantity", "sum"), gross=("GrossSales", "sum"),
                           discount=("DiscountAmount", "sum"), net=("NetSales", "sum"), cogs=("COGS", "sum"),
                           gp=("GrossProfit", "sum"))
    g["gm_pct"] = g.gp / g.net * 100
    return g

# ======================================================================= ภารกิจที่ 2 EDA
# 2.1 overview & descriptive stats
num = {"Quantity": s.Quantity[s.is_valid_qty], "WaitingTime": s.WaitingTime, "SatisfactionScore": s.SatisfactionScore,
       "NetSales": fin.NetSales, "GrossProfit": fin.GrossProfit, "UnitPrice": fin.UnitPrice}
rows = []
for k, v in num.items():
    v = v.dropna(); q1, q3 = v.quantile([.25, .75])
    rows.append(dict(variable=k, n=len(v), mean=v.mean(), median=v.median(), sd=v.std(), q1=q1, q3=q3, iqr=q3 - q1,
                     min=v.min(), max=v.max(), skew=v.skew()))
desc = pd.DataFrame(rows).round(3); desc.to_csv(EDA / "descriptive_stats.csv", index=False, encoding="utf-8-sig")
vtypes = pd.DataFrame({"field": s.columns, "dtype": s.dtypes.astype(str).values})
vtypes.to_csv(EDA / "variable_types.csv", index=False, encoding="utf-8-sig")
cat_share = []
for c in ["LocationType", "BranchName", "Category", "ProductType", "Promotion", "SalesChannel", "PaymentMethod", "TimePeriod"]:
    vc = s[c].value_counts()
    for k, v in vc.items(): cat_share.append(dict(field=c, value=k, count=v, pct=round(v / len(s) * 100, 2)))
cat_share = pd.DataFrame(cat_share); cat_share.to_csv(EDA / "category_shares.csv", index=False, encoding="utf-8-sig")
R["desc"] = desc.to_dict("records")

fig, ax = plt.subplots(1, 3, figsize=(13, 3.8))
for a, c in zip(ax, ["Category", "Promotion", "SalesChannel"]):
    d = cat_share[cat_share.field == c].sort_values("pct")
    a.barh(d.value, d.pct, color=C1); a.set_title(f"สัดส่วนรายการขายตาม {c} (%)"); a.set_xlabel("% ของรายการขาย")
    for y, v in enumerate(d.pct): a.text(v, y, f" {v:.1f}%", va="center", fontsize=8)
save(fig, EDA / "2_1_category_shares.png")

# 2.2 distributions
fig, ax = plt.subplots(2, 2, figsize=(12, 7))
q = s.Quantity[s.is_valid_qty]
ax[0, 0].bar(*np.unique(q, return_counts=True), color=C1); ax[0, 0].set_title("Histogram: จำนวนสินค้าต่อรายการขาย")
ax[0, 0].set_xlabel("Quantity (หน่วย)"); ax[0, 0].set_ylabel("จำนวนรายการขาย")
w = s.WaitingTime.dropna()
ax[0, 1].hist(w, bins=range(0, 32), color=C2, edgecolor="white"); ax[0, 1].axvline(10, color="red", ls="--")
ax[0, 1].text(10.3, ax[0, 1].get_ylim()[1] * .9, "เกณฑ์ 10 นาที", color="red", fontsize=8)
ax[0, 1].set_title("Histogram: ระยะเวลารอรับสินค้า"); ax[0, 1].set_xlabel("นาที"); ax[0, 1].set_ylabel("จำนวนรายการขาย")
ax[1, 0].boxplot([s.WaitingTime[(s.BranchID == b)].dropna() for b in sorted(s.BranchID.unique()) if b != "UNKNOWN"],
                 tick_labels=[b for b in sorted(s.BranchID.unique()) if b != "UNKNOWN"], flierprops=dict(markersize=2))
ax[1, 0].set_title("Boxplot: ระยะเวลารอรายสาขา"); ax[1, 0].set_ylabel("นาที")
ax[1, 1].hist(fin.NetSales, bins=40, color=C3, edgecolor="white"); ax[1, 1].set_title("Histogram: ยอดขายสุทธิต่อรายการ")
ax[1, 1].set_xlabel("บาท"); ax[1, 1].set_ylabel("จำนวนรายการขาย")
save(fig, EDA / "2_2_distributions.png")

# 2.3 time trend, correlation, group comparison, stratified
mon = agg_fin(fin, "YearMonth"); mon["days"] = cal.d.dt.strftime("%Y-%m").value_counts().reindex(mon.index)
mon["net_per_day"] = mon.net / mon.days
mon.to_csv(EDA / "monthly_trend.csv", encoding="utf-8-sig")
daily = fin.groupby("SaleDate").NetSales.sum().reindex(cal.d, fill_value=0)
roll7, roll30 = daily.rolling(7, center=True).mean(), daily.rolling(30, center=True).mean()
pd.DataFrame({"net_sales": daily, "rolling_7d": roll7, "rolling_30d": roll30}).round(2).to_csv(EDA / "daily_trend_rolling.csv", encoding="utf-8-sig")
fig, ax = plt.subplots(1, 2, figsize=(15, 4.2), gridspec_kw={"width_ratios": [1.6, 1]})
ax[0].plot(daily.index, daily.values, color=GREY, lw=.6, alpha=.6, label="รายวัน")
ax[0].plot(roll7.index, roll7.values, color=C2, lw=1.4, label="ค่าเฉลี่ยเคลื่อนที่ 7 วัน")
ax[0].plot(roll30.index, roll30.values, color=C1, lw=2.4, label="ค่าเฉลี่ยเคลื่อนที่ 30 วัน")
ax[0].set_ylim(0, daily.max() * 1.05); ax[0].set_title("ยอดขายสุทธิรายวัน + Rolling mean (บาท/วัน)"); ax[0].set_ylabel("บาท/วัน"); ax[0].legend(frameon=False, fontsize=8)
ax[1].bar(mon.index.str[2:], mon.net_per_day, color=[C2 if m in ("2025-12", "2026-01", "2026-04", "2026-05", "2026-11") else C1 for m in mon.index])
ax[1].set_ylim(0, mon.net_per_day.max() * 1.15); ax[1].tick_params(axis="x", rotation=45)
ax[1].set_title("เฉลี่ยต่อวัน รายเดือน (ส้ม = เดือนโปรฤดูกาล)"); ax[1].set_ylabel("บาท/วัน")
for i, y in enumerate(mon.net_per_day): ax[1].text(i, y, f"{y:,.0f}", fontsize=6.5, ha="center", va="bottom")
save(fig, EDA / "2_3_monthly_trend.png")
# scatter (jitter) WaitingTime vs Satisfaction + trend
rs_ = s.dropna(subset=["WaitingTime", "SatisfactionScore"])
rng = np.random.default_rng(1)
fig, ax = plt.subplots(figsize=(7, 4.2))
ax.scatter(rs_.WaitingTime + rng.uniform(-.3, .3, len(rs_)), rs_.SatisfactionScore + rng.uniform(-.25, .25, len(rs_)), s=2, alpha=.15, color=C1)
mline = rs_.groupby("WaitingTime").SatisfactionScore.mean(); ax.plot(mline.index, mline.values, color=C2, lw=2.2, label="ค่าเฉลี่ยคะแนน ณ แต่ละนาที")
co = np.polyfit(rs_.WaitingTime.astype(float), rs_.SatisfactionScore.astype(float), 1)
ax.plot([0, 30], np.polyval(co, [0, 30]), ls="--", color="#333", label=f"เส้นแนวโน้มเชิงเส้น (ความชัน {co[0]:.3f}/นาที)")
ax.set_xlabel("ระยะเวลารอ (นาที)"); ax.set_ylabel("คะแนนความพึงพอใจ (1–5)"); ax.set_ylim(.5, 5.5); ax.legend(frameon=False, fontsize=8)
ax.set_title("Scatter: เวลารอ vs ความพึงพอใจ (jitter เพื่อลดการทับกัน)")
save(fig, EDA / "2_3_scatter_wait_satisfaction.png")

cn = s[["Quantity", "WaitingTime", "SatisfactionScore", "NetSales", "SaleHour", "DiscountRate"]]
cn = cn[s.is_valid_fin]
corr_p = cn.corr(method="pearson").round(3); corr_s = cn.corr(method="spearman").round(3)
corr_p.to_csv(EDA / "corr_pearson.csv", encoding="utf-8-sig"); corr_s.to_csv(EDA / "corr_spearman.csv", encoding="utf-8-sig")
fig, ax = plt.subplots(figsize=(6.5, 5.2))
im = ax.imshow(corr_s, cmap="RdBu_r", vmin=-1, vmax=1); ax.set_xticks(range(len(corr_s)), corr_s.columns, rotation=45, ha="right")
ax.set_yticks(range(len(corr_s)), corr_s.index)
for i in range(len(corr_s)):
    for j in range(len(corr_s)): ax.text(j, i, f"{corr_s.iloc[i, j]:.2f}", ha="center", va="center", fontsize=8)
fig.colorbar(im); ax.set_title("Spearman correlation ของตัวแปรเชิงตัวเลข")
save(fig, EDA / "2_3_correlation.png")

loc_dow = finb.groupby(["LocationType", "DayOfWeek"]).NetSales.sum().unstack().reindex(columns=DOW)
nbr = finb.groupby("LocationType").BranchID.nunique()
loc_dow_avg = loc_dow.div(DOW_DAYS, axis=1).div(nbr, axis=0)      # บาท/วัน/สาขา
loc_dow_avg.round(1).to_csv(EDA / "stratified_location_x_dow.csv", encoding="utf-8-sig")
fig, ax = plt.subplots(figsize=(10, 3.6))
im = ax.imshow(loc_dow_avg, cmap="YlGn"); ax.set_xticks(range(7), DOW); ax.set_yticks(range(len(loc_dow_avg)), loc_dow_avg.index)
for i in range(loc_dow_avg.shape[0]):
    for j in range(7): ax.text(j, i, f"{loc_dow_avg.iloc[i, j]:,.0f}", ha="center", va="center", fontsize=8)
ax.set_title("วิเคราะห์แบ่งชั้น: ยอดขายสุทธิเฉลี่ย (บาท/วัน/สาขา) ทำเล × วันในสัปดาห์"); fig.colorbar(im)
save(fig, EDA / "2_3_stratified_location_dow.png")

grp = finb.groupby("LocationType").agg(net_per_line=("NetSales", "mean"), qty_per_line=("Quantity", "mean"))
grp["wait_mean"] = s[s.is_valid_branch].groupby("LocationType").WaitingTime.mean()
grp["sat_mean"] = s[s.is_valid_branch].groupby("LocationType").SatisfactionScore.mean()
grp.round(3).to_csv(EDA / "group_compare_location.csv", encoding="utf-8-sig")

# 2.4 outliers + missing patterns
out = []
for k in ["Quantity", "WaitingTime", "NetSales"]:
    v = num[k].dropna(); q1, q3 = v.quantile([.25, .75]); lo, hi = q1 - 1.5 * (q3 - q1), q3 + 1.5 * (q3 - q1)
    z = (v - v.mean()) / v.std()
    out.append(dict(variable=k, q1=q1, q3=q3, lower=lo, upper=hi, n_iqr_outliers=int(((v < lo) | (v > hi)).sum()),
                    pct_iqr=round(((v < lo) | (v > hi)).mean() * 100, 2), n_z_gt3=int((z.abs() > 3).sum()),
                    handling="คงไว้ (ค่าอยู่ในโดเมนตามกฎธุรกิจ เป็นการซื้อจำนวนมาก/รอนานจริง)"))
out.append(dict(variable="Business-rule invalid", n_iqr_outliers=None,
                handling="Quantity 0/-1 (12), WaitingTime 999/-5 (12), Score 0/6 (12) → flag/NaN ใน 01_clean.py"))
out = pd.DataFrame(out); out.to_csv(EDA / "outliers.csv", index=False, encoding="utf-8-sig")
R["outliers"] = out.round(2).astype(object).where(out.notna(), "").to_dict("records")

miss_cols = ["BranchID", "ProductID", "PaymentMethod", "WaitingTime", "SatisfactionScore"]
raw = pd.read_csv(ROOT / "raw" / "Data-Sales.csv", dtype=str, encoding="utf-8-sig", keep_default_na=False).drop_duplicates()
M = pd.DataFrame({"BranchID": raw.BranchID.str.strip() == "", "ProductID(invalid)": raw.ProductID == "P999",
                  "PaymentMethod": raw.PaymentMethod == "", "WaitingTime": raw.WaitingTime == "",
                  "SatisfactionScore": raw.SatisfactionScore == ""})
co = M.astype(int).T.dot(M.astype(int)); co.to_csv(EDA / "missing_co_occurrence.csv", encoding="utf-8-sig")
miss = (M.mean() * 100).round(3).rename("missing_pct"); miss.to_csv(EDA / "missing_by_field.csv", encoding="utf-8-sig")
R["missing"] = miss.to_dict(); R["missing_co"] = co.to_dict()
# satisfaction missing vs channel/branch (MCAR check)
mcar = s.assign(miss=~s.IsRated).groupby("BranchID").miss.mean().mul(100).round(2)
mcar.to_csv(EDA / "sat_missing_by_branch.csv", encoding="utf-8-sig")
fig, ax = plt.subplots(1, 2, figsize=(12, 3.8))
ax[0].bar(miss.index, miss.values, color=C2); ax[0].set_title("สัดส่วนค่าว่าง/ไม่ถูกต้อง รายฟิลด์ (%)")
ax[0].tick_params(axis="x", rotation=20); ax[0].set_ylabel("%")
for x, v in enumerate(miss.values): ax[0].text(x, v, f"{v:.2f}%", ha="center", va="bottom", fontsize=8)
im = ax[1].imshow(co, cmap="Oranges"); ax[1].set_xticks(range(5), co.columns, rotation=20); ax[1].set_yticks(range(5), co.index)
for i in range(5):
    for j in range(5): ax[1].text(j, i, co.iloc[i, j], ha="center", va="center", fontsize=8)
ax[1].set_title("การขาดหายร่วมกัน (จำนวนแถว)")
save(fig, EDA / "2_4_missing_pattern.png")

# ======================================================================= ภารกิจที่ 3
# ---- Q1 branch performance
tot = agg_fin(fin.assign(all="รวมทั้งร้าน"), "all").iloc[0]
R["kpi"] = dict(lines=int(len(s)), fin_lines=int(len(fin)), units=int(tot.units), gross=tot.gross, discount=tot.discount,
                net=tot.net, cogs=tot.cogs, gp=tot.gp, gm_pct=tot.gm_pct, net_per_day=tot.net / DAYS,
                gp_per_day=tot.gp / DAYS, wait_mean=s.WaitingTime.mean(), wait_over10_pct=s.WaitOver10.dropna().astype(bool).mean() * 100,
                sat_mean=s.SatisfactionScore.mean(), rated_pct=s.IsRated.mean() * 100,
                drinks_units=int(fin[fin.Unit == "แก้ว"].Quantity.sum()), bakery_units=int(fin[fin.Unit == "ชิ้น"].Quantity.sum()))
q1 = agg_fin(finb, ["BranchID", "BranchName", "LocationType"]).reset_index()
q1["net_per_day"] = q1.net / DAYS; q1["gp_per_day"] = q1.gp / DAYS; q1["share_net_pct"] = q1.net / q1.net.sum() * 100
q1["net_per_line"] = q1.net / q1.lines
q1 = q1.sort_values("net", ascending=False); q1.round(2).to_csv(RES / "Q1_branch_performance.csv", index=False, encoding="utf-8-sig")
q1loc = agg_fin(finb, "LocationType"); q1loc["net_per_branch_day"] = q1loc.net / nbr / DAYS
q1loc.round(2).to_csv(RES / "Q1_location_performance.csv", encoding="utf-8-sig")
R["q1"] = q1.round(2).to_dict("records"); R["q1_loc"] = q1loc.round(2).reset_index().to_dict("records")
R["unknown_branch_net"] = fin[~fin.is_valid_branch].NetSales.sum()
fig, ax = plt.subplots(1, 2, figsize=(13, 4.3), gridspec_kw={"width_ratios": [2, 1]})
x = np.arange(len(q1)); lab = q1.BranchName.str.replace("สาขา", "")
ax[0].bar(x - .27, q1.net / 1e3, .27, label="ยอดขายสุทธิ", color=C1); ax[0].bar(x, q1.cogs / 1e3, .27, label="ต้นทุนสินค้า", color=GREY)
ax[0].bar(x + .27, q1.gp / 1e3, .27, label="กำไรขั้นต้น", color=C2); ax[0].set_xticks(x, lab); ax[0].set_ylabel("พันบาท")
ax[0].set_title("ยอดขายสุทธิ ต้นทุน และกำไรขั้นต้น รายสาขา (พันบาท)"); ax[0].legend(frameon=False)
for i, v in enumerate(q1.net / 1e3): ax[0].text(i - .27, v, f"{v:,.0f}", ha="center", va="bottom", fontsize=7)
ax[1].barh(lab[::-1], q1.gm_pct[::-1], color=C3); ax[1].set_xlim(0, 68); ax[1].set_title("อัตรากำไรขั้นต้น (%)")
ax[1].axvline(tot.gm_pct, color="#333", ls="--", lw=1); ax[1].text(tot.gm_pct, len(q1) - .4, f" ทั้งร้าน {tot.gm_pct:.1f}%", fontsize=7)
for i, v in enumerate(q1.gm_pct[::-1]): ax[1].text(v, i, f" {v:.1f}%", va="center", fontsize=8)
ax[1].set_xlabel("% (แกนเริ่มที่ 0)")
save(fig, RES / "Q1_branch.png")

# ---- Q2 menu planning
q2 = agg_fin(fin, ["ProductID", "ProductName", "Category", "ProductType", "Unit", "UnitPrice", "UnitCost"]).reset_index()
q2["unit_margin"] = q2.UnitPrice - q2.UnitCost; q2["unit_margin_pct"] = q2.unit_margin / q2.UnitPrice * 100
q2["units_rank"] = q2.units.rank(ascending=False).astype(int); q2["gp_rank"] = q2.gp.rank(ascending=False).astype(int)
q2["gp_share_pct"] = q2.gp / q2.gp.sum() * 100
q2 = q2.sort_values("gp", ascending=False); q2.round(2).to_csv(RES / "Q2_product_performance.csv", index=False, encoding="utf-8-sig")
R["q2"] = q2.round(2).to_dict("records")
R["q2_cat"] = agg_fin(fin, "Category").round(2).reset_index().to_dict("records")
# matrix popularity vs profit (menu engineering)
mu, mg = q2.units.mean(), (q2.gp / q2.units).mean()
q2["gp_per_unit"] = q2.gp / q2.units
q2["quadrant"] = np.select([(q2.units >= mu) & (q2.gp_per_unit >= mg), (q2.units >= mu), (q2.gp_per_unit >= mg)],
                           ["Star (ขายดี+กำไรสูง)", "Plowhorse (ขายดี กำไร/หน่วยต่ำ)", "Puzzle (กำไร/หน่วยสูง ขายน้อย)"], "Dog (ขายน้อย กำไรต่ำ)")
q2[["ProductID", "ProductName", "units", "gp_per_unit", "quadrant"]].round(2).to_csv(RES / "Q2_menu_matrix.csv", index=False, encoding="utf-8-sig")
R["q2_matrix"] = q2[["ProductName", "units", "gp_per_unit", "quadrant"]].round(2).to_dict("records")
# matcha vs mocha trend
def grp_name(pid):
    return "มัทฉะ (P010+P011)" if pid in ("P010", "P011") else ("มอคค่า (P005)" if pid == "P005" else None)
mm = fin.assign(g=fin.ProductID.map(grp_name)).dropna(subset=["g"])
mmt = mm.groupby(["YearMonth", "g"]).Quantity.sum().unstack()
mmt_day = mmt.div(mon.days, axis=0)
mmt_day.round(2).to_csv(RES / "Q2_matcha_vs_mocha_monthly.csv", encoding="utf-8-sig")
xi = np.arange(len(mmt_day)); slopes = {c: np.polyfit(xi, mmt_day[c], 1)[0] for c in mmt_day}
h1, h2 = mmt.iloc[:6].sum(), mmt.iloc[6:].sum()
d1, d2 = mon.days.iloc[:6].sum(), mon.days.iloc[6:].sum()   # 182 / 183 วัน
R["q2_mm"] = dict(monthly_units=mmt.to_dict(), slope_units_per_day_per_month=slopes,
                  h1=h1.to_dict(), h2=h2.to_dict(), growth_pct=(((h2 / d2) / (h1 / d1) - 1) * 100).to_dict(),
                  first_month=mmt.iloc[0].to_dict(), last_month=mmt.iloc[-1].to_dict(),
                  ratio_first=float(mmt["มัทฉะ (P010+P011)"].iloc[0] / mmt["มอคค่า (P005)"].iloc[0]), ratio_last=float(mmt["มัทฉะ (P010+P011)"].iloc[-1] / mmt["มอคค่า (P005)"].iloc[-1]),
                  gp=mm.groupby("g").GrossProfit.sum().to_dict())
fig, ax = plt.subplots(1, 2, figsize=(13, 4.6))
top = q2.sort_values("units", ascending=True).tail(10)
ax[0].barh(top.ProductName, top.units, color=C1); ax[0].set_title("Top 10 เมนูยอดนิยม (จำนวนหน่วย)"); ax[0].set_xlabel("หน่วย")
for i, v in enumerate(top.units): ax[0].text(v, i, f" {v:,}", va="center", fontsize=8)
topg = q2.sort_values("gp", ascending=True).tail(10)
ax[1].barh(topg.ProductName, topg.gp / 1e3, color=C2); ax[1].set_title("Top 10 เมนูสร้างกำไรขั้นต้น (พันบาท)"); ax[1].set_xlabel("พันบาท")
for i, v in enumerate(topg.gp / 1e3): ax[1].text(v, i, f" {v:,.1f}", va="center", fontsize=8)
save(fig, RES / "Q2_top_menu.png")
fig, ax = plt.subplots(figsize=(11, 4))
for c, col in [("มัทฉะ (P010+P011)", C1), ("มอคค่า (P005)", C3)]:
    ax.plot(mmt_day.index, mmt_day[c], marker="o", color=col, label=c)
    ax.plot(mmt_day.index, np.polyval(np.polyfit(xi, mmt_day[c], 1), xi), ls="--", color=col, alpha=.6)
ax.set_title("แนวโน้มมัทฉะ vs มอคค่า: จำนวนแก้วเฉลี่ยต่อวัน รายเดือน (เส้นประ = แนวโน้มเชิงเส้น)")
ax.set_ylabel("แก้ว/วัน"); ax.legend(frameon=False); ax.tick_params(axis="x", rotation=45)
save(fig, RES / "Q2_matcha_vs_mocha.png")
fig, ax = plt.subplots(figsize=(9, 6))
colors = {"Star": C1, "Plow": C2, "Puzz": "#4A7FB5", "Dog ": GREY}
for _, r in q2.iterrows():
    ax.scatter(r.units, r.gp_per_unit, color=colors[r.quadrant[:4]], s=40)
    ax.annotate(r.ProductName, (r.units, r.gp_per_unit), fontsize=7, xytext=(3, 2), textcoords="offset points")
ax.axvline(mu, color="#999", ls="--"); ax.axhline(mg, color="#999", ls="--")
ax.set_xlabel("จำนวนหน่วยที่ขาย (ความนิยม)"); ax.set_ylabel("กำไรขั้นต้นต่อหน่วย (บาท)")
ax.set_title("Menu Engineering: ความนิยม × กำไรต่อหน่วย")
save(fig, RES / "Q2_menu_matrix.png")

# ---- Q3 weekly holiday
dow_all = finb.groupby("DayOfWeek").agg(net=("NetSales", "sum"), gp=("GrossProfit", "sum"), units=("Quantity", "sum")).reindex(DOW)
dow_all["days"] = DOW_DAYS; dow_all["net_per_day"] = dow_all.net / dow_all.days; dow_all["gp_per_day"] = dow_all.gp / dow_all.days
dow_all["units_per_day"] = dow_all.units / dow_all.days
dow_all["index_vs_avg"] = dow_all.gp_per_day / dow_all.gp_per_day.mean() * 100
dow_all.round(2).to_csv(RES / "Q3_dow_all_branches.csv", encoding="utf-8-sig")
dow_br = finb.groupby(["BranchName", "DayOfWeek"]).GrossProfit.sum().unstack().reindex(columns=DOW).div(DOW_DAYS, axis=1)
dow_br_net = finb.groupby(["BranchName", "DayOfWeek"]).NetSales.sum().unstack().reindex(columns=DOW).div(DOW_DAYS, axis=1)
dow_br.round(2).to_csv(RES / "Q3_dow_by_branch_gp_per_day.csv", encoding="utf-8-sig")
dow_br_net.round(2).to_csv(RES / "Q3_dow_by_branch_net_per_day.csv", encoding="utf-8-sig")
pick = pd.DataFrame({"holiday_by_gp": dow_br.idxmin(axis=1), "gp_per_day_on_holiday": dow_br.min(axis=1),
                     "branch_avg_gp_per_day": dow_br.mean(axis=1), "second_lowest": dow_br.apply(lambda r: r.nsmallest(2).index[1], axis=1),
                     "gap_to_second_pct": dow_br.apply(lambda r: (r.nsmallest(2).iloc[1] / r.min() - 1) * 100, axis=1),
                     "holiday_by_net": dow_br_net.idxmin(axis=1)})
pick["loss_pct_of_week"] = pick.gp_per_day_on_holiday / (dow_br.mul(DOW_DAYS, axis=1).sum(axis=1) / DAYS * 7) * 100
loc_map = finb.drop_duplicates("BranchName").set_index("BranchName").LocationType
pick.insert(0, "LocationType", loc_map.reindex(pick.index))
pick.round(2).to_csv(RES / "Q3_holiday_by_branch.csv", encoding="utf-8-sig")
same = dow_all.gp_per_day.idxmin()
sep_loss = pick.gp_per_day_on_holiday.sum(); same_loss = dow_br[same].sum()
R["q3"] = dict(all=dow_all.round(2).reset_index().to_dict("records"), same_day=same,
               same_day_gp_loss_per_week=same_loss, separate_gp_loss_per_week=sep_loss,
               saving_per_year=(same_loss - sep_loss) * 52, by_branch=pick.round(2).reset_index().to_dict("records"),
               matrix_gp=dow_br.round(1).reset_index().to_dict("records"))
fig, ax = plt.subplots(1, 2, figsize=(14, 4.5), gridspec_kw={"width_ratios": [1, 1.5]})
cols = [C2 if d == same else C1 for d in DOW]
ax[0].bar(DOW, dow_all.gp_per_day, color=cols); ax[0].set_title("กำไรขั้นต้นเฉลี่ยต่อวัน (ทุกสาขารวม) ตามวันในสัปดาห์")
ax[0].set_ylabel("บาท/วัน"); ax[0].set_ylim(0, dow_all.gp_per_day.max() * 1.12)
for i, v in enumerate(dow_all.gp_per_day): ax[0].text(i, v, f"{v:,.0f}", ha="center", va="bottom", fontsize=8)
ax[0].set_xlabel("หมายเหตุ: หารด้วยจำนวนวันจริง (จันทร์ 53 วัน อื่น ๆ 52 วัน)", fontsize=8)
z = dow_br.sub(dow_br.mean(axis=1), axis=0).div(dow_br.mean(axis=1), axis=0) * 100
im = ax[1].imshow(z, cmap="RdYlGn", vmin=-25, vmax=25); ax[1].set_xticks(range(7), DOW); ax[1].set_yticks(range(len(z)), z.index)
for i in range(z.shape[0]):
    for j in range(7):
        ax[1].text(j, i, f"{dow_br.iloc[i, j]:,.0f}", ha="center", va="center", fontsize=8,
                   fontweight="bold" if dow_br.columns[j] == pick.holiday_by_gp.iloc[i] else "normal")
ax[1].set_title("กำไรขั้นต้นเฉลี่ย บาท/วัน รายสาขา (สี = % ต่างจากค่าเฉลี่ยสาขา; ตัวหนา = วันต่ำสุด)"); fig.colorbar(im, label="% vs เฉลี่ย")
save(fig, RES / "Q3_holiday.png")

# ---- Q4 promotion
q4 = agg_fin(fin, "Promotion"); q4["qty_per_line"] = q4.units / q4.lines; q4["net_per_line"] = q4.net / q4.lines
q4["gp_per_line"] = q4.gp / q4.lines; q4["share_lines_pct"] = q4.lines / q4.lines.sum() * 100
q4.round(3).to_csv(RES / "Q4_promotion.csv", encoding="utf-8-sig")
q4loc = agg_fin(finb, ["LocationType", "Promotion"]); q4loc["qty_per_line"] = q4loc.units / q4loc.lines
q4loc["gp_per_line"] = q4loc.gp / q4loc.lines
q4loc["share_lines_pct"] = q4loc.lines / q4loc.groupby(level=0).lines.transform("sum") * 100
q4loc.round(3).to_csv(RES / "Q4_promotion_by_location.csv", encoding="utf-8-sig")
# lift on promo days: compare daily volume on promo days vs normal days
dd = fin.assign(cups=fin.Quantity.where(fin.Unit == "แก้ว", 0)).groupby("SaleDate").agg(  # cups = เฉพาะเครื่องดื่ม (หน่วย แก้ว) ไม่รวมเบเกอรี (ชิ้น)
    lines=("SaleID", "count"), units=("Quantity", "sum"), cups=("cups", "sum"), net=("NetSales", "sum"), gp=("GrossProfit", "sum"))
dd = dd.reindex(pd.date_range("2025-12-01", "2026-11-30"), fill_value=0)
dd["special_day"] = dd.index.day.isin([5, 10, 15, 20, 25, 30]); dd["season_month"] = dd.index.month.isin([12, 1, 4, 5, 11])
dd["day_type"] = np.select([dd.special_day & dd.season_month, dd.special_day, dd.season_month],
                           ["วันพิเศษในเดือนฤดูกาล", "วันพิเศษ (นอกฤดูกาล)", "เดือนฤดูกาล (วันปกติ)"], "วันปกติ นอกฤดูกาล")
lift = dd.groupby("day_type").agg(days=("lines", "size"), lines_per_day=("lines", "mean"), units_per_day=("units", "mean"), cups_per_day=("cups", "mean"),
                                  net_per_day=("net", "mean"), gp_per_day=("gp", "mean"))
base = lift.loc["วันปกติ นอกฤดูกาล"]
for c in ["units_per_day", "cups_per_day", "net_per_day", "gp_per_day"]: lift[c + "_lift_pct"] = (lift[c] / base[c] - 1) * 100
lift.round(2).to_csv(RES / "Q4_promo_day_lift.csv", encoding="utf-8-sig")
# location lift of special-day + season by location
ddl = finb.groupby(["LocationType", "SaleDate"]).agg(units=("Quantity", "sum"), net=("NetSales", "sum"), gp=("GrossProfit", "sum")).reset_index()
ddl["SaleDate"] = pd.to_datetime(ddl.SaleDate)
full = pd.MultiIndex.from_product([ddl.LocationType.unique(), pd.date_range("2025-12-01", "2026-11-30")], names=["LocationType", "SaleDate"])
ddl = ddl.set_index(["LocationType", "SaleDate"]).reindex(full, fill_value=0).reset_index()
ddl["day_type"] = dd.day_type.reindex(ddl.SaleDate).values
lloc = ddl.groupby(["LocationType", "day_type"])[["units", "net", "gp"]].mean().div(nbr, axis=0, level=0)
lloc_base = lloc.xs("วันปกติ นอกฤดูกาล", level=1)
lloc_lift = (lloc.div(lloc_base, level=0) - 1) * 100
lloc_lift.round(2).to_csv(RES / "Q4_promo_lift_by_location.csv", encoding="utf-8-sig")
stud = finb[finb.Promotion == "ส่วนลดนักเรียนและนักศึกษา"].groupby("LocationType").SaleID.count() / finb.groupby("LocationType").SaleID.count() * 100
R["q4"] = dict(promo=q4.round(3).reset_index().to_dict("records"), by_loc=q4loc.round(3).reset_index().to_dict("records"),
               lift=lift.round(2).reset_index().to_dict("records"), lift_loc=lloc_lift.round(2).reset_index().to_dict("records"),
               student_share_by_loc=stud.round(2).to_dict(), discount_total=tot.discount)
fig, ax = plt.subplots(1, 3, figsize=(15, 4.3))
pl = q4.reindex(["ราคาปกติ", "ส่วนลดนักเรียนและนักศึกษา", "โปรโมชั่นวันพิเศษ", "โปรโมชั่นตามฤดูกาล"])
lbl = ["ปกติ 0%", "นักเรียน 10%", "วันพิเศษ 15%", "ฤดูกาล 20%"]
ax[0].bar(lbl, pl.qty_per_line, color=[GREY, C1, C2, C3]); ax[0].set_title("หน่วยเฉลี่ยต่อรายการขาย"); ax[0].set_ylabel("หน่วย/รายการ")
for i, v in enumerate(pl.qty_per_line): ax[0].text(i, v, f"{v:.2f}", ha="center", va="bottom", fontsize=8)
ax[1].bar(lbl, pl.gm_pct, color=[GREY, C1, C2, C3]); ax[1].set_title("อัตรากำไรขั้นต้น (%)"); ax[1].set_ylim(0, 70)
for i, v in enumerate(pl.gm_pct): ax[1].text(i, v, f"{v:.1f}%", ha="center", va="bottom", fontsize=8)
lt = lift.reindex(["วันปกติ นอกฤดูกาล", "วันพิเศษ (นอกฤดูกาล)", "เดือนฤดูกาล (วันปกติ)", "วันพิเศษในเดือนฤดูกาล"])
ax[2].bar(["ปกติ", "วันพิเศษ", "ฤดูกาล", "พิเศษ+ฤดูกาล"], lt.gp_per_day, color=[GREY, C2, C3, C1])
ax[2].set_title("กำไรขั้นต้นเฉลี่ยต่อวัน ตามประเภทวัน (บาท/วัน)")
for i, (v, l) in enumerate(zip(lt.gp_per_day, lt.gp_per_day_lift_pct)): ax[2].text(i, v, f"{v:,.0f}\n({l:+.0f}%)", ha="center", va="bottom", fontsize=8)
ax[2].set_ylim(0, lt.gp_per_day.max() * 1.25)
save(fig, RES / "Q4_promotion.png")
fig, ax = plt.subplots(figsize=(10, 4))
piv = lloc_lift.gp.unstack().reindex(columns=["วันพิเศษ (นอกฤดูกาล)", "เดือนฤดูกาล (วันปกติ)", "วันพิเศษในเดือนฤดูกาล"])
piv.plot.bar(ax=ax, color=[C2, C3, C1], rot=0); ax.axhline(0, color="#333")
ax.set_title("ส่วนเพิ่มกำไรขั้นต้นต่อวันต่อสาขา เทียบวันปกติ (%) แยกตามทำเล"); ax.set_ylabel("% เทียบวันปกตินอกฤดูกาล"); ax.legend(frameon=False, fontsize=8)
for cont in ax.containers: ax.bar_label(cont, fmt="%+.0f%%", fontsize=7)
save(fig, RES / "Q4_promo_lift_location.png")

# ---- Q5 service quality
sv = s[s.WaitingTime.notna()].copy(); sv["over10"] = sv.WaitingTime > 10
def svc(by):
    g = sv.groupby(by).agg(lines=("SaleID", "count"), over10=("over10", "sum"), wait_mean=("WaitingTime", "mean"),
                           wait_median=("WaitingTime", "median"))
    g["over10_pct"] = g.over10 / g.lines * 100
    g["sat_mean"] = sv.groupby(by).SatisfactionScore.mean()
    return g
q5b = svc(["BranchID", "BranchName", "LocationType"]); q5b = q5b[q5b.index.get_level_values(0) != "UNKNOWN"]
q5p = svc("TimePeriod").reindex(["เช้า", "กลางวัน", "บ่าย", "เย็น"]); q5c = svc("SalesChannel"); q5t = svc("ProductType")
q5d = svc("DayOfWeek").reindex(DOW); q5q = svc(pd.cut(sv.Quantity, [0, 1, 2, 3, 5, 15], labels=["1", "2", "3", "4-5", "6-15"]))
q5bp = sv[sv.is_valid_branch].groupby(["BranchName", "TimePeriod"]).over10.mean().unstack().reindex(columns=["เช้า", "กลางวัน", "บ่าย", "เย็น"]) * 100
for n, d in [("branch", q5b), ("period", q5p), ("channel", q5c), ("ptype", q5t), ("dow", q5d), ("qty", q5q), ("branch_x_period", q5bp)]:
    d.round(3).to_csv(RES / f"Q5_wait_by_{n}.csv", encoding="utf-8-sig")
rated = sv[sv.SatisfactionScore.notna()]
sv["wbin"] = pd.cut(sv.WaitingTime, [-1, 5, 10, 15, 20, 30], labels=["0-5", "6-10", "11-15", "16-20", "21-30"])
ws = sv.groupby("wbin", observed=True).agg(lines=("SaleID", "count"), sat_mean=("SatisfactionScore", "mean"),
                                           low_sat_pct=("SatisfactionScore", lambda x: (x.dropna() <= 2).mean() * 100))
ws.round(3).to_csv(RES / "Q5_satisfaction_by_wait_bin.csv", encoding="utf-8-sig")
r_p = rated.WaitingTime.corr(rated.SatisfactionScore); r_s = rated.WaitingTime.rank().corr(rated.SatisfactionScore.rank())  # Spearman = Pearson of ranks
sat_le10 = rated[~rated.over10].SatisfactionScore.mean(); sat_gt10 = rated[rated.over10].SatisfactionScore.mean()
low_le10 = (rated[~rated.over10].SatisfactionScore <= 2).mean() * 100; low_gt10 = (rated[rated.over10].SatisfactionScore <= 2).mean() * 100
R["q5"] = dict(over10_n=int(sv.over10.sum()), over10_pct=sv.over10.mean() * 100, valid_wait_n=len(sv), rated_n=len(rated),
               pearson=r_p, spearman=r_s, sat_le10=sat_le10, sat_gt10=sat_gt10, low_le10=low_le10, low_gt10=low_gt10,
               by_branch=q5b.round(3).reset_index().to_dict("records"), by_period=q5p.round(3).reset_index().to_dict("records"),
               by_channel=q5c.round(3).reset_index().to_dict("records"), by_ptype=q5t.round(3).reset_index().to_dict("records"),
               by_qty=q5q.round(3).reset_index().astype({"Quantity": str}).to_dict("records"),
               by_wait_bin=ws.round(3).reset_index().astype({"wbin": str}).to_dict("records"),
               branch_x_period=q5bp.round(2).reset_index().to_dict("records"))
fig, ax = plt.subplots(1, 2, figsize=(14, 4.5))
b = q5b.reset_index().sort_values("over10_pct")
ax[0].barh(b.BranchName.str.replace("สาขา", ""), b.over10_pct, color=C2); ax[0].set_title("% รายการที่รอเกิน 10 นาที รายสาขา")
ax[0].axvline(sv.over10.mean() * 100, color="#333", ls="--", label=f"เฉลี่ยทุกสาขา {sv.over10.mean() * 100:.1f}%"); ax[0].legend(loc="lower right", fontsize=8); ax[0].set_xlabel("% ของรายการที่มีเวลารอ (แกนเริ่มที่ 0)")
for i, v in enumerate(b.over10_pct): ax[0].text(v, i, f" {v:.1f}%", va="center", fontsize=8)
ax2 = ax[1]; ax2.bar(ws.index.astype(str), ws.sat_mean, color=C1); ax2.set_ylim(0, 5.6)
ax2.set_title(f"คะแนนพึงพอใจเฉลี่ยตามช่วงเวลารอ (Spearman rho = {r_s:.2f})"); ax2.set_xlabel("ระยะเวลารอ (นาที)"); ax2.set_ylabel("คะแนนเฉลี่ย · แกนเริ่มที่ 0 (1–5)")
for i, (v, l) in enumerate(zip(ws.sat_mean, ws.low_sat_pct)): ax2.text(i, v, f"{v:.2f}\n(≤2: {l:.0f}%)", ha="center", va="bottom", fontsize=8)
save(fig, RES / "Q5_service.png")
fig, ax = plt.subplots(figsize=(8, 3.8))
im = ax.imshow(q5bp, cmap="Reds"); ax.set_xticks(range(4), q5bp.columns); ax.set_yticks(range(len(q5bp)), q5bp.index)
for i in range(q5bp.shape[0]):
    for j in range(4): ax.text(j, i, f"{q5bp.iloc[i, j]:.1f}%", ha="center", va="center", fontsize=8)
ax.set_title("% รอเกิน 10 นาที: สาขา × ช่วงเวลา"); fig.colorbar(im)
save(fig, RES / "Q5_branch_period.png")

def conv(o):
    if isinstance(o, (np.integer,)): return int(o)
    if isinstance(o, (np.floating,)): return None if np.isnan(o) else float(o)
    if isinstance(o, (np.bool_,)): return bool(o)
    return str(o)
(RES / "results.json").write_text(json.dumps(R, ensure_ascii=False, indent=1, default=conv), encoding="utf-8")

print("KPI", {k: round(v, 2) if isinstance(v, float) else v for k, v in R["kpi"].items()})
print(q1[["BranchName", "LocationType", "lines", "units", "net", "cogs", "gp", "gm_pct", "net_per_day"]].round(1).to_string())
print(q1loc.round(1).to_string())
print(q2[["ProductName", "units", "units_rank", "net", "gp", "gp_rank", "unit_margin", "gm_pct", "quadrant"]].round(1).to_string())
print(mmt.to_string()); print({k: round(v, 3) for k, v in slopes.items()}, R["q2_mm"]["growth_pct"])
print(dow_all.round(1).to_string()); print(dow_br.round(0).to_string()); print(pick.round(1).to_string())
print("same", same, same_loss, "sep", sep_loss)
print(q4.round(2).to_string()); print(q4loc.round(2).to_string()); print(lift.round(1).to_string()); print(lloc_lift.round(1).to_string())
print(stud.round(1))
print(q5b.round(2).to_string()); print(q5p.round(2).to_string()); print(q5c.round(2).to_string()); print(q5t.round(2).to_string())
print(q5q.round(2).to_string()); print(q5d.round(2).to_string()); print(ws.round(2).to_string()); print(q5bp.round(1).to_string())
print("r", r_p, r_s, sat_le10, sat_gt10, low_le10, low_gt10)
print(desc.to_string()); print(out.to_string()); print(miss, co, mcar, sep="\n")
print(loc_dow_avg.round(0).to_string()); print(grp.round(2).to_string()); print(corr_s.to_string()); print(mon.round(0).to_string())

# ======================================================================= สรุป Insight 3–5 ข้อ + ข้อจำกัด
K = R["kpi"]; q5 = R["q5"]
best_loc = loc_dow_avg.stack().idxmax(); worst_loc = loc_dow_avg.stack().idxmin()
ins = f"""# EDA Insights (ข้อมูล v1.0 · 1 ธ.ค. 2568 – 30 พ.ย. 2569 · 365 วัน)

| # | Insight (What) | ตัวเลขอ้างอิง | แล้วทำอะไรต่อ (Now What) → เชื่อมภารกิจ 3 |
|---|---|---|---|
| 1 | ลูกค้าส่วนใหญ่ซื้อ 1–2 หน่วยต่อรายการ และยิ่งซื้อหลายหน่วยยิ่งรอนาน | Quantity mean±sd = {desc.set_index('variable').loc['Quantity','mean']:.2f}±{desc.set_index('variable').loc['Quantity','sd']:.2f}; รอเกิน 10 นาที: 1 หน่วย {q5q.over10_pct.iloc[0]:.1f}% → 4–5 หน่วย {q5q.over10_pct.iloc[3]:.1f}% | ข้อ 5: แจ้งเวลารอ/แยกคิวออร์เดอร์ใหญ่ |
| 2 | ทำเลกำหนดวันขายดี: {best_loc[0]} วัน{best_loc[1]} สูงสุด, {worst_loc[0]} วัน{worst_loc[1]} ต่ำสุด | {loc_dow_avg.stack().max():,.0f} vs {loc_dow_avg.stack().min():,.0f} บาท/วัน/สาขา (Δ {(loc_dow_avg.stack().max()/loc_dow_avg.stack().min()-1)*100:.0f}%) | ข้อ 3: เลือกวันหยุดแยกตามสาขา |
| 3 | เวลารอสัมพันธ์เชิงลบระดับปานกลางกับความพึงพอใจ | Spearman ρ = {q5['spearman']:.2f}, Pearson r = {q5['pearson']:.2f} (n = {q5['rated_n']:,}); คะแนน ≤10 นาที {q5['sat_le10']:.2f} vs >10 นาที {q5['sat_gt10']:.2f} | ข้อ 5: KPI รอเกิน 10 นาที < 10% |
| 4 | ยอดขายมีฤดูกาล: พ.ย. สูงสุด, เม.ย.–พ.ค. ต่ำสุด (ช่วงปิดภาคเรียน) | สูงสุด {mon.net_per_day.max():,.0f} ({mon.net_per_day.idxmax()}) vs ต่ำสุด {mon.net_per_day.min():,.0f} บาท/วัน ({mon.net_per_day.idxmin()}); Δ {(mon.net_per_day.max()/mon.net_per_day.min()-1)*100:.0f}% | ข้อ 2/4: วางสต็อกและโปรตามฤดูกาล/ทำเล |
| 5 | ข้อมูลขาดหายน้อย และไม่พบการขาดร่วมกัน | ค่าว่างสูงสุด SatisfactionScore {R['missing']['SatisfactionScore']:.1f}% (720 แถว = ลูกค้าไม่ได้ประเมิน); co-missing ระหว่างฟิลด์ = 0 แถว | ใช้ข้อมูลตามตัวชี้วัด (ไม่ลบทั้งแถว ไม่เติมคะแนน) · ข้อจำกัด: ยืนยันไม่ได้ว่าการไม่ประเมินเป็นแบบสุ่ม |

**Outliers:** Quantity IQR-outlier (>3.5 หน่วย) {out.iloc[0].n_iqr_outliers:.0f} แถว ({out.iloc[0].pct_iqr:.1f}%), WaitingTime (>17.5 นาที) {out.iloc[1].n_iqr_outliers:.0f} แถว ({out.iloc[1].pct_iqr:.1f}%) — อยู่ในโดเมนธุรกิจ จึงคงไว้; ค่าผิดกฎธุรกิจ (999, −5, 0, −1, 6) จัดการแล้วใน 01_clean.py

**ข้อจำกัด:** ข้อมูล 12 เดือน (แยกฤดูกาลกับแนวโน้มระยะยาวไม่ได้) · ไม่มี CustomerID/OrderID · ความสัมพันธ์ไม่ใช่เหตุและผล · กำไรเป็นกำไรขั้นต้น
"""
(ROOT / "02_Method" / "EDA_Insights.md").write_text(ins, encoding="utf-8")
