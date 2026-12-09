# -*- coding: utf-8 -*-
"""
ภารกิจที่ 1 : การเตรียมและจัดการข้อมูล (Data Preparation) — ร้านกาแฟภูเหนือ
รัน:  python src/01_clean.py      (Python 3.13, pandas 3.x, openpyxl)
อินพุต:  raw/Branches.csv, raw/Products.csv, raw/Data-Sales.csv
เอาต์พุต: 01_Data/*.csv|xlsx, 02_Method/quality_*.csv, 02_Method/cleaning_log.csv
"""
import sys, json
from pathlib import Path
import numpy as np
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
RAW, OUT, MET = ROOT / "raw", ROOT / "01_Data", ROOT / "02_Method"
OUT.mkdir(exist_ok=True); MET.mkdir(exist_ok=True)
DATA_VERSION = "v1.0 (cleaned 2026-12-09)"

def rd(name):
    return pd.read_csv(RAW / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)

br, pr, s_raw = rd("Branches.csv"), rd("Products.csv"), rd("Data-Sales.csv")
s = s_raw.copy()
log = []          # cleaning log: step, issue, rows_affected, action, reason
def L(step, issue, n, action, reason):
    log.append(dict(step=step, issue=issue, rows_affected=int(n), action=action, reason=reason))

# ---------------------------------------------------------------- 1.1 profile (BEFORE)
def profile(df, name, pk, fks=None):
    rows = []
    for c in df.columns:
        v = df[c].astype(str).str.strip()
        rows.append(dict(table=name, field=c, dtype=str(df[c].dtype), n_rows=len(df),
                         blank=int((v == "").sum() + df[c].isna().sum()),
                         blank_pct=round(((v == "") | df[c].isna()).mean() * 100, 3),
                         n_unique=int(df[c].nunique()), example=str(df[c].iloc[0])))
    p = pd.DataFrame(rows)
    meta = dict(table=name, rows=len(df), cols=df.shape[1], pk=pk,
                pk_dup=int(df[pk].duplicated().sum()), full_row_dup=int(df.duplicated().sum()),
                dup_rate_pct=round(df.duplicated().mean() * 100, 3))
    if fks:
        for fk, (ref, refkey) in fks.items():
            ok = df[fk].isin(ref[refkey])
            meta[f"fk_{fk}_match_pct"] = round(ok.mean() * 100, 3)
            meta[f"fk_{fk}_unmatched"] = int((~ok).sum())
    return p, meta

fk = {"BranchID": (br, "BranchID"), "ProductID": (pr, "ProductID")}
prof_before = []; meta_before = []
for df, nm, pk, f in [(br, "Branches", "BranchID", None), (pr, "Products", "ProductID", None),
                      (s_raw, "Sales", "SaleID", fk)]:
    p, m = profile(df, nm, pk, f); prof_before.append(p); meta_before.append(m)

# ---------------------------------------------------------------- 1.2 clean Sales
n0 = len(s)
# (a) exact duplicate rows (SaleID + every field identical)
d = s.duplicated()
L("1.2a", "แถวซ้ำทุกฟิลด์ (รวม SaleID)", d.sum(), "ลบแถวซ้ำ เก็บแถวแรก",
  "SaleID เป็น PK ต้องไม่ซ้ำ และข้อมูลทุกฟิลด์เหมือนกัน = บันทึกซ้ำ")
s = s[~d].copy()

# trim whitespace on all text
for c in s.columns: s[c] = s[c].str.strip()

# (b) SaleDate: mixed formats yyyy-mm-dd and dd/mm/yyyy
iso = pd.to_datetime(s.SaleDate, format="%Y-%m-%d", errors="coerce")
dmy = pd.to_datetime(s.SaleDate, format="%d/%m/%Y", errors="coerce")
L("1.2b", "SaleDate รูปแบบ dd/mm/yyyy", (iso.isna() & dmy.notna()).sum(),
  "แปลงเป็น yyyy-mm-dd", "คู่มือ: กรณีใช้ / ให้ตีความเป็นวัน/เดือน/ปี")
s["SaleDate"] = iso.fillna(dmy)
assert s.SaleDate.notna().all()
assert s.SaleDate.between("2025-12-01", "2026-11-30").all()

# (c) BranchID blank -> unrecoverable
m = s.BranchID == ""
L("1.2c", "BranchID ว่าง", m.sum(), "แทนด้วย 'UNKNOWN' + flag; ไม่ใช้ในการวิเคราะห์รายสาขา",
  "กู้คืนไม่ได้ (ไม่มีฟิลด์อื่นบอกสาขา) — ยังใช้ได้ในยอดรวมร้าน/รายเมนู")
s.loc[m, "BranchID"] = "UNKNOWN"

# (d) ProductID not in master (P999)
m = ~s.ProductID.isin(pr.ProductID)
L("1.2d", "ProductID ไม่มีใน Products (" + ",".join(sorted(s.ProductID[m].unique())) + ")", m.sum(),
  "flag is_valid_product=False; ไม่ใช้ในตัวชี้วัดการเงิน/เมนู",
  "ไม่มีราคา/ต้นทุนให้คำนวณ — ไม่คาดเดาค่า; ยังใช้ในการวิเคราะห์บริการได้")

# (e) Quantity with unit text e.g. '1 แก้ว'
q_txt = s.Quantity.str.contains(r"[^\d\-]", regex=True)
L("1.2e", "Quantity มีหน่วยปนเช่น '1 แก้ว'", q_txt.sum(), "ตัดหน่วยออก เหลือจำนวนเต็ม",
  "หน่วยอยู่ใน Products.Unit อยู่แล้ว")
s["Quantity"] = pd.to_numeric(s.Quantity.str.extract(r"(-?\d+)")[0], errors="coerce").astype("Int64")
m = ~s.Quantity.between(1, 15)
L("1.2f", "Quantity นอกโดเมน 1–15 (0 / ติดลบ)", m.sum(), "flag is_valid_qty=False; ไม่ใช้ในตัวชี้วัดการเงิน",
  "จำนวนขาย 0 หรือติดลบไม่สมเหตุผลตามกฎธุรกิจ และกู้คืนค่าจริงไม่ได้")
s["is_valid_qty"] = ~m

# (g) DiscountRate: '%' text & inconsistent with Promotion -> Promotion is master
PROMO_RATE = {"ราคาปกติ": 0.00, "ส่วนลดนักเรียนและนักศึกษา": 0.10,
              "โปรโมชั่นวันพิเศษ": 0.15, "โปรโมชั่นตามฤดูกาล": 0.20}
pct = s.DiscountRate.str.endswith("%")
L("1.2g", "DiscountRate เขียนเป็น % เช่น '10%'", pct.sum(), "แปลงเป็นทศนิยม 0.10", "ให้อยู่ในโดเมน 0.00–0.20")
raw_rate = np.where(pct, pd.to_numeric(s.DiscountRate.str.rstrip("%"), errors="coerce") / 100,
                    pd.to_numeric(s.DiscountRate, errors="coerce"))
exp = s.Promotion.map(PROMO_RATE)
mism = ~np.isclose(raw_rate, exp)
L("1.2h", "DiscountRate ไม่ตรงกับชื่อ Promotion", mism.sum(), "กำหนด DiscountRate ใหม่ตาม Promotion",
  "คู่มือ: ให้ชื่อ Promotion เป็นข้อมูลอ้างอิงหลักในการกำหนด DiscountRate")
s["DiscountRate_raw"] = raw_rate
s["DiscountRate"] = exp

# (i) SalesChannel spelling/language
ch_map = {"หน้าร้าน": "หน้าร้าน", "Walk-in": "หน้าร้าน", "สั่งล่วงหน้า": "สั่งล่วงหน้า", "Pre-order": "สั่งล่วงหน้า"}
m = ~s_raw.loc[s.index, "SalesChannel"].isin(["หน้าร้าน", "สั่งล่วงหน้า"])
L("1.2i", "SalesChannel ช่องว่างเกิน / ภาษาอังกฤษ (Walk-in, Pre-order)", m.sum(),
  "ปรับเป็น หน้าร้าน / สั่งล่วงหน้า", "ปรับมาตรฐานโดเมนตามคู่มือ")
s["SalesChannel"] = s.SalesChannel.map(ch_map)
assert s.SalesChannel.notna().all()

# (j) PaymentMethod blank
m = s.PaymentMethod == ""
L("1.2j", "PaymentMethod ว่าง", m.sum(), "แทนด้วย 'ไม่ระบุ'", "ไม่กระทบยอดขาย; ไม่คาดเดาวิธีชำระ")
s.loc[m, "PaymentMethod"] = "ไม่ระบุ"

# (k) WaitingTime blank / out of domain 0–30
w = pd.to_numeric(s.WaitingTime, errors="coerce")
L("1.2k", "WaitingTime ว่าง", w.isna().sum(), "คงเป็นค่าว่าง (NaN)", "ไม่ทราบค่า — ตัดออกเฉพาะการวิเคราะห์เวลารอ")
bad = w.notna() & ~w.between(0, 30)
L("1.2l", "WaitingTime นอกโดเมน 0–30 (" + ",".join(map(str, sorted(w[bad].unique().astype(int)))) + ")",
  bad.sum(), "แปลงเป็นค่าว่าง (NaN)", "ค่าผิดพลาดการบันทึก (999 = รหัสพิเศษ, ติดลบเป็นไปไม่ได้)")
s["WaitingTime"] = w.where(~bad).astype("Int64")

# (m) SatisfactionScore blank (=not evaluated) / out of domain 1–5
sc = pd.to_numeric(s.SatisfactionScore, errors="coerce")
L("1.2m", "SatisfactionScore ว่าง (ไม่ได้ประเมิน)", sc.isna().sum(), "คงเป็นค่าว่าง ไม่แทนด้วย 0",
  "คู่มือ: ค่าว่าง = ไม่ได้ประเมิน ไม่ใช่คะแนน 0")
bad = sc.notna() & ~sc.between(1, 5)
L("1.2n", "SatisfactionScore นอกโดเมน 1–5 (0, 6)", bad.sum(), "แปลงเป็นค่าว่าง (NaN)", "นอกสเกล 1–5")
s["SatisfactionScore"] = sc.where(~bad).astype("Int64")

# (o) business-rule checks that passed (documented as evidence)
day, mon = s.SaleDate.dt.day, s.SaleDate.dt.month
L("1.2o", "ตรวจกฎ: โปรวันพิเศษต้องอยู่วันที่ 5,10,15,20,25,30",
  ((s.Promotion == "โปรโมชั่นวันพิเศษ") & ~day.isin([5, 10, 15, 20, 25, 30])).sum(), "ไม่มีข้อผิดพลาด", "ผ่าน")
L("1.2p", "ตรวจกฎ: โปรฤดูกาลต้องอยู่เดือน ธ.ค./ม.ค./เม.ย./พ.ค./พ.ย.",
  ((s.Promotion == "โปรโมชั่นตามฤดูกาล") & ~mon.isin([12, 1, 4, 5, 11])).sum(), "ไม่มีข้อผิดพลาด", "ผ่าน")
tt = pd.to_datetime(s.SaleTime, format="%H:%M")
L("1.2q", "ตรวจกฎ: SaleTime อยู่ระหว่าง 07:00–17:59",
  (~s.SaleTime.between("07:00", "17:59")).sum(), "ไม่มีข้อผิดพลาด", "ผ่าน")

# ---------------------------------------------------------------- 1.3 join + derived variables
s = s.merge(pr, on="ProductID", how="left").merge(br[["BranchID", "BranchName", "Province", "LocationType"]],
                                                   on="BranchID", how="left")
s["BranchName"] = s.BranchName.fillna("ไม่ระบุสาขา"); s["LocationType"] = s.LocationType.fillna("ไม่ระบุ")
s["is_valid_product"] = s.ProductName.notna()
s["is_valid_branch"] = s.BranchID != "UNKNOWN"
s["is_valid_fin"] = s.is_valid_product & s.is_valid_qty      # ใช้กับตัวชี้วัดการเงิน
for c in ["UnitPrice", "UnitCost"]: s[c] = pd.to_numeric(s[c])
TH_DOW = ["จันทร์", "อังคาร", "พุธ", "พฤหัสบดี", "ศุกร์", "เสาร์", "อาทิตย์"]
TH_MON = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
s["DayOfWeekNo"] = s.SaleDate.dt.day_of_week + 1               # 1=จันทร์
s["DayOfWeek"] = s.SaleDate.dt.day_of_week.map(dict(enumerate(TH_DOW)))
s["YearMonth"] = s.SaleDate.dt.strftime("%Y-%m")
s["MonthName"] = s.SaleDate.dt.month.map(lambda m: TH_MON[m - 1])
hr = pd.to_datetime(s.SaleTime, format="%H:%M").dt.hour      # คำนวณหลัง merge เพื่อให้ index ตรงกับแถว
s["SaleHour"] = hr
assert (s.SaleHour == s.SaleTime.str[:2].astype(int)).all(), "SaleHour ไม่ตรงกับ SaleTime"
s["TimePeriod"] = np.select([hr < 11, hr < 14, hr < 17], ["เช้า", "กลางวัน", "บ่าย"], "เย็น")
q = s.Quantity.astype("float")
fin = s.is_valid_fin
s["GrossSales"] = np.where(fin, q * s.UnitPrice, np.nan)
s["DiscountAmount"] = s.GrossSales * s.DiscountRate
s["NetSales"] = s.GrossSales - s.DiscountAmount
s["COGS"] = np.where(fin, q * s.UnitCost, np.nan)
s["GrossProfit"] = s.NetSales - s.COGS
s["WaitOver10"] = np.where(s.WaitingTime.isna(), pd.NA, s.WaitingTime > 10)
s["IsRated"] = s.SatisfactionScore.notna()
s["SaleDate"] = s.SaleDate.dt.strftime("%Y-%m-%d")

cols = ["SaleID", "SaleDate", "SaleTime", "YearMonth", "MonthName", "DayOfWeekNo", "DayOfWeek", "SaleHour",
        "TimePeriod", "BranchID", "BranchName", "Province", "LocationType", "ProductID", "ProductName",
        "Category", "ProductType", "Unit", "Quantity", "UnitPrice", "UnitCost", "Promotion", "DiscountRate",
        "DiscountRate_raw", "SalesChannel", "PaymentMethod", "WaitingTime", "WaitOver10", "SatisfactionScore",
        "IsRated", "GrossSales", "DiscountAmount", "NetSales", "COGS", "GrossProfit",
        "is_valid_branch", "is_valid_product", "is_valid_qty", "is_valid_fin"]
s = s[cols].sort_values("SaleID").reset_index(drop=True)

# ---------------------------------------------------------------- AFTER profile + reconciliation
p_after, m_after = profile(s.assign(BranchID=s.BranchID.replace("UNKNOWN", "")), "Sales(cleaned)", "SaleID", fk)
prof = pd.concat(prof_before + [p_after]); prof.insert(0, "stage", ["before"] * sum(map(len, prof_before)) + ["after"] * len(p_after))
prof.to_csv(MET / "quality_field_profile.csv", index=False, encoding="utf-8-sig")
meta = pd.DataFrame(meta_before + [m_after]); meta.insert(0, "stage", ["before"] * 3 + ["after"])
meta.to_csv(MET / "quality_table_summary.csv", index=False, encoding="utf-8-sig")
pd.DataFrame(log).to_csv(MET / "cleaning_log.csv", index=False, encoding="utf-8-sig")

# reconciliation: raw-naive totals vs cleaned totals
raw = s_raw.copy()
raw["q"] = pd.to_numeric(raw.Quantity.str.extract(r"(-?\d+)")[0], errors="coerce")
rr = raw.DiscountRate.str.rstrip("%").astype(float); rr = np.where(raw.DiscountRate.str.endswith("%"), rr / 100, rr)
raw = raw.merge(pr[["ProductID", "UnitPrice", "UnitCost"]], on="ProductID", how="left")
raw["UnitPrice"] = pd.to_numeric(raw.UnitPrice); raw["UnitCost"] = pd.to_numeric(raw.UnitCost)
raw_net = (raw.q * raw.UnitPrice * (1 - rr)).sum(); raw_cogs = (raw.q * raw.UnitCost).sum()
c = s[s.is_valid_fin]
w_raw = pd.to_numeric(s_raw.WaitingTime, errors="coerce"); sc_raw = pd.to_numeric(s_raw.SatisfactionScore, errors="coerce")
recon = pd.DataFrame([
    ["จำนวนแถว", len(s_raw), len(s), len(s) - len(s_raw), "ลบแถวซ้ำ 36 แถว"],
    ["แถวที่ใช้คำนวณการเงิน", len(s_raw), int(s.is_valid_fin.sum()), int(s.is_valid_fin.sum()) - len(s_raw),
     "ไม่นับ P999 และ Quantity ≤0 และแถวซ้ำ"],
    ["จำนวนหน่วยขาย", raw.q.sum(), c.Quantity.sum(), c.Quantity.sum() - raw.q.sum(), ""],
    ["ยอดขายสุทธิ (บาท)", round(raw_net, 2), round(c.NetSales.sum(), 2), round(c.NetSales.sum() - raw_net, 2),
     "แถวซ้ำ + ส่วนลดที่แก้ตาม Promotion + qty ผิด"],
    ["ต้นทุนสินค้า (บาท)", round(raw_cogs, 2), round(c.COGS.sum(), 2), round(c.COGS.sum() - raw_cogs, 2), ""],
    ["WaitingTime เฉลี่ย (นาที)", round(w_raw.mean(), 3), round(s.WaitingTime.mean(), 3),
     round(s.WaitingTime.mean() - w_raw.mean(), 3), "ตัด 999 และ -5 ออก"],
    ["Satisfaction เฉลี่ย", round(sc_raw.mean(), 3), round(s.SatisfactionScore.mean(), 3),
     round(s.SatisfactionScore.mean() - sc_raw.mean(), 3), "ตัด 0 และ 6 ออก"],
], columns=["metric", "raw_before", "cleaned_after", "diff", "explain"])
# sanity: sum of parts == total
assert abs(c.NetSales.sum() - c.groupby("BranchID").NetSales.sum().sum()) < 1e-6
assert abs((c.GrossSales - c.DiscountAmount - c.NetSales).abs().sum()) < 1e-6
recon.to_csv(MET / "reconciliation.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------- เกณฑ์ 3.5.1.1: FK check ก่อน–หลัง (แยกตามชุดที่ใช้จริง)
fkrows = []
for stage, df, note in [("before (raw ทั้งหมด)", s_raw, "ข้อมูลดิบ 18,036 แถว"),
                        ("after (ทั้งหมด รวมแถว flag)", s.assign(BranchID=s.BranchID.replace("UNKNOWN", "")), "18,000 แถว คงแถวไว้แต่ติด flag"),
                        ("after (ชุดวิเคราะห์รายสาขา: is_valid_branch)", s[s.is_valid_branch], "ใช้ในข้อ 1,3,4,5 รายสาขา"),
                        ("after (ชุดการเงิน: is_valid_fin)", s[s.is_valid_fin], "ใช้ในยอดขาย/ต้นทุน/กำไร")]:
    fkrows.append(dict(stage=stage, rows=len(df),
                       branch_fk_match_pct=round(df.BranchID.isin(br.BranchID).mean() * 100, 3),
                       product_fk_match_pct=round(df.ProductID.isin(pr.ProductID).mean() * 100, 3),
                       saleid_dup_pct=round(df.SaleID.duplicated().mean() * 100, 3), note=note))
pd.DataFrame(fkrows).to_csv(MET / "fk_check_before_after.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------- เกณฑ์ 3.5.1.1/3.5.1.2.3: ตรวจโดเมนค่า ก่อน–หลัง
def dom(df, stage):
    q = pd.to_numeric(df.Quantity.astype(str).str.extract(r"^(-?\d+)$")[0], errors="coerce")
    w = pd.to_numeric(df.WaitingTime, errors="coerce"); sc = pd.to_numeric(df.SatisfactionScore, errors="coerce")
    dr = df.DiscountRate.astype(str)
    rows = [("SaleDate", "yyyy-mm-dd ในช่วง 2025-12-01..2026-11-30", (~df.SaleDate.astype(str).str.match(r"^\d{4}-\d{2}-\d{2}$")).sum()),
            ("BranchID", "B001–B006", (~df.BranchID.isin(br.BranchID)).sum()),
            ("ProductID", "P001–P025", (~df.ProductID.isin(pr.ProductID)).sum()),
            ("Quantity", "จำนวนเต็ม 1–15", (~q.between(1, 15)).sum()),
            ("DiscountRate", "0.00/0.10/0.15/0.20 ตรงกับ Promotion",
             (~(pd.to_numeric(dr, errors="coerce").round(2) == df.Promotion.map(PROMO_RATE))).sum()),
            ("SalesChannel", "หน้าร้าน / สั่งล่วงหน้า", (~df.SalesChannel.isin(["หน้าร้าน", "สั่งล่วงหน้า"])).sum()),
            ("PaymentMethod", "QR Code / เงินสด / บัตรเครดิต/เดบิต (+ไม่ระบุหลังทำ)", (~df.PaymentMethod.isin(["QR Code", "เงินสด", "บัตรเครดิต/เดบิต", "ไม่ระบุ"])).sum()),
            ("WaitingTime", "จำนวนเต็ม 0–30 นาที หรือว่าง", (w.notna() & ~w.between(0, 30)).sum()),
            ("SatisfactionScore", "1–5 หรือว่าง (=ไม่ได้ประเมิน)", (sc.notna() & ~sc.between(1, 5)).sum())]
    return [dict(stage=stage, field=f, rule=r, violations=int(n), violation_pct=round(n / len(df) * 100, 3)) for f, r, n in rows]
domain = pd.DataFrame(dom(s_raw, "before") + dom(s.assign(SaleDate=s.SaleDate, BranchID=s.BranchID.where(s.is_valid_branch, "UNKNOWN"),
                                                          Quantity=s.Quantity.astype(str)), "after"))
FLAGNOTE = {"BranchID": "คงแถวไว้ + is_valid_branch=False → ไม่ใช้ในตัวชี้วัดรายสาขา (0% ในชุดรายสาขา)",
            "ProductID": "คงแถวไว้ + is_valid_fin=False → ไม่ใช้ในตัวชี้วัดการเงิน (0% ในชุดการเงิน)",
            "Quantity": "คงแถวไว้ + is_valid_qty=False → ไม่ใช้ในตัวชี้วัดการเงิน (0% ในชุดการเงิน)"}
domain["after_handling"] = np.where(domain.stage.eq("after"), domain.field.map(FLAGNOTE).fillna("ผ่าน"), "")
domain.to_csv(MET / "domain_check_before_after.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------- เกณฑ์ 3.5.1.2.1: ผลกระทบต่อสถิติ ก่อน–หลัง
q_raw = pd.to_numeric(s_raw.Quantity.str.extract(r"(-?\d+)")[0], errors="coerce")
imp = []
for name, b, a in [("Quantity", q_raw, s.Quantity[s.is_valid_qty].astype(float)),
                   ("WaitingTime", w_raw, s.WaitingTime.astype(float)),
                   ("SatisfactionScore", sc_raw, s.SatisfactionScore.astype(float))]:
    for stage, v in [("before", b), ("after", a)]:
        v2 = v.dropna()
        imp.append(dict(variable=name, stage=stage, n=len(v2), missing=int(v.isna().sum()), mean=round(v2.mean(), 3),
                        median=v2.median(), sd=round(v2.std(), 3), min=v2.min(), max=v2.max()))
pd.DataFrame(imp).to_csv(MET / "stats_impact_before_after.csv", index=False, encoding="utf-8-sig")

# ---------------------------------------------------------------- เกณฑ์ 3.5.1.2: กราฟก่อน–หลัง (missing map + boxplot)
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
for f in ["C:/Windows/Fonts/LeelawUI.ttf", "C:/Windows/Fonts/tahoma.ttf"]:
    if Path(f).exists():
        font_manager.fontManager.addfont(f); plt.rcParams["font.family"] = font_manager.FontProperties(fname=f).get_name(); break
fig, ax = plt.subplots(1, 3, figsize=(15, 4.4))
mb = domain.pivot(index="field", columns="stage", values="violations").reindex(domain.field.unique())
mb_miss = pd.DataFrame({"before": [(s_raw[c].str.strip() == "").sum() for c in ["BranchID", "PaymentMethod", "WaitingTime", "SatisfactionScore"]],
                        "after (ค่าว่าง/NaN ที่ตั้งใจคงไว้)": [(~s.is_valid_branch).sum(), (s.PaymentMethod == "ไม่ระบุ").sum(), s.WaitingTime.isna().sum(), s.SatisfactionScore.isna().sum()]},
                       index=["BranchID", "PaymentMethod", "WaitingTime", "SatisfactionScore"])
x = np.arange(len(mb)); ax[0].bar(x - .2, mb["before"], .4, label="ก่อน", color="#C8873A"); ax[0].bar(x + .2, mb["after"], .4, label="หลัง (ที่เหลือ = แถวติด flag ไม่นำไปคำนวณ)", color="#2F6B4F"); ax[0].set_ylim(0, 88)
ax[0].set_xticks(x, mb.index, rotation=35, ha="right", fontsize=8); ax[0].set_title("จำนวนค่าผิดโดเมน/รูปแบบ ก่อน–หลัง (แถว)"); ax[0].legend(frameon=False, loc="upper right", fontsize=8)
for i, (b_, a_) in enumerate(zip(mb["before"], mb["after"])):
    ax[0].text(i - .2, b_, str(b_), ha="center", va="bottom", fontsize=7); ax[0].text(i + .2, a_, str(a_), ha="center", va="bottom", fontsize=7)
ax[1].boxplot([w_raw.dropna(), s.WaitingTime.dropna().astype(float)], tick_labels=["ก่อน (มี 999, -5)", "หลัง"], flierprops=dict(markersize=2))
ax[1].set_yscale("symlog"); ax[1].set_title("Boxplot WaitingTime ก่อน–หลัง (แกน symlog)"); ax[1].set_ylabel("นาที")
ax[2].boxplot([q_raw.dropna(), s.Quantity[s.is_valid_qty].astype(float)], tick_labels=["ก่อน (มี 0, -1)", "หลัง (1–15)"], flierprops=dict(markersize=2))
ax[2].set_title("Boxplot Quantity ก่อน–หลัง"); ax[2].set_ylabel("หน่วย")
fig.text(0.01, 0.005, "ที่มา: Data-Sales.csv (raw) vs Sales_cleaned.csv v1.0 | ค่าว่างที่เหลือ (WaitingTime/Satisfaction) ตั้งใจคงไว้เป็น NaN ตามคู่มือ", fontsize=7, color="#666")
fig.tight_layout(rect=(0, 0.03, 1, 1)); fig.savefig(MET / "1_2_before_after.png", dpi=130); plt.close(fig)
mb_miss.to_csv(MET / "missing_before_after.csv", encoding="utf-8-sig")

# ---------------------------------------------------------------- outputs
s.to_csv(OUT / "Sales_cleaned.csv", index=False, encoding="utf-8-sig")
s.sample(200, random_state=42).sort_values("SaleID").to_csv(OUT / "Sales_sample_200.csv", index=False, encoding="utf-8-sig")
br.to_csv(OUT / "Branches_cleaned.csv", index=False, encoding="utf-8-sig")
pr.to_csv(OUT / "Products_cleaned.csv", index=False, encoding="utf-8-sig")
with pd.ExcelWriter(OUT / "PhuNuea_cleaned.xlsx") as xw:
    s.to_excel(xw, sheet_name="Sales", index=False); br.to_excel(xw, sheet_name="Branches", index=False)
    pr.to_excel(xw, sheet_name="Products", index=False); pd.DataFrame(log).to_excel(xw, sheet_name="CleaningLog", index=False)
    recon.to_excel(xw, sheet_name="Reconciliation", index=False)

print(pd.DataFrame(log)[["step", "issue", "rows_affected"]].to_string())
print(recon.to_string()); print(meta.to_string())
print("DONE", len(s), "rows", DATA_VERSION)
