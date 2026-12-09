# -*- coding: utf-8 -*-
"""
ภารกิจที่ 4 : สร้างแดชบอร์ด HTML ไฟล์เดียว (ฝังข้อมูล ไม่ต้องใช้อินเทอร์เน็ต)
รัน: python src/03_build_dashboard.py   -> 04_Dashboard/PhuNuea_Dashboard.html
เปิด: ดับเบิลคลิกไฟล์ HTML (Chrome / Edge)
"""
import json, datetime as dt
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "04_Dashboard"; OUT.mkdir(exist_ok=True)
s = pd.read_csv(ROOT / "01_Data" / "Sales_cleaned.csv", encoding="utf-8-sig")
br = pd.read_csv(ROOT / "01_Data" / "Branches_cleaned.csv", encoding="utf-8-sig")
pr = pd.read_csv(ROOT / "01_Data" / "Products_cleaned.csv", encoding="utf-8-sig")
log = pd.read_csv(ROOT / "02_Method" / "cleaning_log.csv", encoding="utf-8-sig")
rec = pd.read_csv(ROOT / "02_Method" / "reconciliation.csv", encoding="utf-8-sig").fillna("")

PROMOS = [("ราคาปกติ", 0.0), ("ส่วนลดนักเรียนและนักศึกษา", 0.10), ("โปรโมชั่นวันพิเศษ", 0.15), ("โปรโมชั่นตามฤดูกาล", 0.20)]
CH = ["หน้าร้าน", "สั่งล่วงหน้า"]; PAY = sorted(s.PaymentMethod.unique())
bidx = {b: i for i, b in enumerate(br.BranchID)}; pidx = {p: i for i, p in enumerate(pr.ProductID)}
d0 = pd.Timestamp("2025-12-01")
nul = lambda v: [None if pd.isna(x) else int(x) for x in v]
D = dict(
    version="v1.0", built=dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
    branches=[dict(id=r.BranchID, name=r.BranchName, loc=r.LocationType) for r in br.itertuples()],
    products=[dict(id=r.ProductID, name=r.ProductName, cat=r.Category, type=r.ProductType, unit=r.Unit,
                   price=float(r.UnitPrice), cost=float(r.UnitCost)) for r in pr.itertuples()],
    promos=[dict(name=n, rate=r) for n, r in PROMOS], channels=CH, pays=PAY,
    id=s.SaleID.str[1:].astype(int).tolist(),
    d=((pd.to_datetime(s.SaleDate) - d0).dt.days).tolist(),
    h=s.SaleTime.str[:2].astype(int).tolist(), mi=s.SaleTime.str[3:].astype(int).tolist(),
    b=[bidx.get(x, -1) for x in s.BranchID], p=[pidx.get(x, -1) for x in s.ProductID],
    q=s.Quantity.astype(int).tolist(), pr=s.Promotion.map({n: i for i, (n, _) in enumerate(PROMOS)}).astype(int).tolist(),
    ch=s.SalesChannel.map({c: i for i, c in enumerate(CH)}).astype(int).tolist(),
    pay=s.PaymentMethod.map({c: i for i, c in enumerate(PAY)}).astype(int).tolist(),
    w=nul(s.WaitingTime), s=nul(s.SatisfactionScore), fin=s.is_valid_fin.astype(int).tolist(),
    unknownBranchRows=int((~s.is_valid_branch).sum()), ratedMissing=int((~s.IsRated).sum()),
    log=log.to_dict("records"), recon=rec.to_dict("records"),
)
# ---- หลักฐาน EDA + การเตรียมข้อมูล (แสดงในหน้า "สำรวจข้อมูล" และ "คุณภาพข้อมูล") — อ่านจากไฟล์ผลลัพธ์ชุดเดียวกัน
M, E = ROOT / "02_Method", ROOT / "02_Method" / "eda"
rd = lambda p, **k: (lambda d: d.astype(object).where(d.notna(), ""))(pd.read_csv(p, encoding="utf-8-sig", **k))
ins = [l for l in (M / "EDA_Insights.md").read_text(encoding="utf-8").splitlines() if l.startswith("| ") and l[2:3].isdigit()]
ins = [[c.strip() for c in l.strip("|").split("|")] for l in ins]
miss = rd(E / "missing_by_field.csv"); miss.columns = ["field", "missing_pct"]
D["eda"] = dict(
    desc=rd(E / "descriptive_stats.csv").to_dict("records"),
    outliers=rd(E / "outliers.csv").to_dict("records"),
    missing=miss.to_dict("records"),
    insights=[dict(n=r[0], what=r[1], num=r[2], now=r[3]) for r in ins],
)
D["prep"] = dict(
    fk=rd(M / "fk_check_before_after.csv").to_dict("records"),
    domain=rd(M / "domain_check_before_after.csv").to_dict("records"),
    impact=rd(M / "stats_impact_before_after.csv").to_dict("records"),
    dict=rd(M / "Data_Dictionary.csv").to_dict("records"),
)
# ---- Timeliness: ข้อมูลล่าสุดถึงเมื่อไร ห่างจากวันจัดทำกี่วัน
last = pd.to_datetime(s.SaleDate + " " + s.SaleTime).max(); first = pd.to_datetime(s.SaleDate).min(); now = dt.datetime.now()
raw_m = max((ROOT / "raw" / f).stat().st_mtime for f in ["Data-Sales.csv", "Branches.csv", "Products.csv"] if (ROOT / "raw" / f).exists())
ndays = pd.to_datetime(s.SaleDate).nunique()
TL = [dict(item="ช่วงข้อมูล", value=f"{first:%Y-%m-%d} ถึง {last:%Y-%m-%d}", note="ครบ 12 เดือน"),
      dict(item="ข้อมูลถึง (รายการล่าสุด)", value=f"{last:%Y-%m-%d %H:%M}", note="ใช้เป็นเวลาตัดข้อมูลเดียวกันทุกหน้า/สไลด์"),
      dict(item="จำนวนวันที่มีข้อมูล", value=f"{ndays} / {(last.normalize() - first).days + 1} วัน", note="ไม่มีวันขาดหาย" if ndays == (last.normalize() - first).days + 1 else "มีวันขาดหาย"),
      dict(item="ได้รับไฟล์ข้อมูลดิบ", value=dt.datetime.fromtimestamp(raw_m).strftime("%Y-%m-%d"), note="วันที่แก้ไขล่าสุดของไฟล์ใน raw/"),
      dict(item="ตรวจสอบ/สร้างรายงาน", value=now.strftime("%Y-%m-%d %H:%M"), note="รันอัตโนมัติด้วย run_all.ps1"),
      dict(item="ความล่าช้าของข้อมูล", value=f"{(now.date() - last.date()).days} วัน", note="นับจากรายการล่าสุดถึงวันจัดทำรายงาน")]
D["timeliness"] = TL
pd.DataFrame(TL).to_csv(ROOT / "02_Method" / "timeliness.csv", index=False, encoding="utf-8-sig")
payload = "window.DASH=" + json.dumps(D, ensure_ascii=False, separators=(",", ":")) + ";"
html = (ROOT / "src" / "dashboard_template.html").read_text(encoding="utf-8").replace("/*__DATA__*/", payload, 1).replace("__ASOF__", f"{last:%Y-%m-%d %H:%M}")
(OUT / "PhuNuea_Dashboard.html").write_text(html, encoding="utf-8")
print("dashboard size KB", round(len(html.encode()) / 1024))
# GitHub Pages (main branch, /docs): สำเนาเดียวกันสำหรับลิงก์ออนไลน์สาธารณะ
PAGES = ROOT / "docs"; PAGES.mkdir(exist_ok=True)
(PAGES / "index.html").write_text(html, encoding="utf-8")
(PAGES / ".nojekyll").write_text("", encoding="utf-8")
# root redirect: ใช้ได้ทั้งกรณีตั้ง Pages เป็น /(root) หรือ /docs
(ROOT / "index.html").write_text('<!DOCTYPE html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
    '<title>ภูเหนือ Dashboard</title><meta http-equiv="refresh" content="0; url=docs/"><link rel="canonical" href="docs/"></head>'
    '<body style="font-family:sans-serif;padding:24px">กำลังเปิดแดชบอร์ด… ถ้าไม่ไปอัตโนมัติ <a href="docs/">คลิกที่นี่</a></body></html>', encoding="utf-8")
(ROOT / ".nojekyll").write_text("", encoding="utf-8")
