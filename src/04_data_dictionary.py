# -*- coding: utf-8 -*-
"""ภารกิจที่ 1.4 : Data Dictionary + รวมหลักฐานการตรวจสอบเป็น Excel  -> 02_Method/Method_Evidence.xlsx"""
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]; M = ROOT / "02_Method"
s = pd.read_csv(ROOT / "01_Data" / "Sales_cleaned.csv", encoding="utf-8-sig")
DD = [
 # field, table, description, type, unit/domain, source
 ("SaleID", "Sales", "รหัสรายการขาย (PK) ไม่ซ้ำหลังลบแถวซ้ำ", "text", "S00001–S18000", "ต้นฉบับ"),
 ("SaleDate", "Sales", "วันที่ขาย (ปรับ dd/mm/yyyy เป็น ISO)", "date", "2025-12-01 ถึง 2026-11-30", "ต้นฉบับ (ปรับรูปแบบ)"),
 ("SaleTime", "Sales", "เวลาลูกค้ามาถึงและยืนยันรายการ", "time HH:MM", "07:00–17:59", "ต้นฉบับ"),
 ("YearMonth", "Sales", "ปี-เดือน ของ SaleDate", "text", "2025-12 … 2026-11", "สร้างใหม่"),
 ("MonthName", "Sales", "ชื่อเดือนภาษาไทยย่อ", "text", "ม.ค.–ธ.ค.", "สร้างใหม่"),
 ("DayOfWeekNo", "Sales", "ลำดับวันในสัปดาห์", "int", "1=จันทร์ … 7=อาทิตย์", "สร้างใหม่"),
 ("DayOfWeek", "Sales", "ชื่อวันในสัปดาห์", "text", "จันทร์–อาทิตย์", "สร้างใหม่"),
 ("SaleHour", "Sales", "ชั่วโมงของ SaleTime", "int", "7–17", "สร้างใหม่"),
 ("TimePeriod", "Sales", "ช่วงเวลาตามคู่มือ", "text", "เช้า 07–10:59 / กลางวัน 11–13:59 / บ่าย 14–16:59 / เย็น 17–17:59", "สร้างใหม่"),
 ("BranchID", "Sales/Branches", "รหัสสาขา (FK) ค่าว่าง → UNKNOWN", "text", "B001–B006, UNKNOWN", "ต้นฉบับ (ปรับ)"),
 ("BranchName", "Branches", "ชื่อสาขา", "text", "สาขากำแพงเพชร …", "join"),
 ("Province", "Branches", "จังหวัด", "text", "6 จังหวัด", "join"),
 ("LocationType", "Branches", "ลักษณะทำเล", "text", "ย่านชุมชนเมือง / แหล่งท่องเที่ยว / ใกล้สถานศึกษา / ไม่ระบุ", "join"),
 ("OpenTime/CloseTime", "Branches", "เวลาเปิด–ปิด", "time", "07:00 / 18:00", "ต้นฉบับ"),
 ("ProductID", "Sales/Products", "รหัสสินค้า (FK) P999 = ไม่พบใน Products", "text", "P001–P025 (+P999 flagged)", "ต้นฉบับ"),
 ("ProductName", "Products", "ชื่อเมนู", "text", "อเมริกาโนเย็น …", "join"),
 ("Category", "Products", "ประเภทสินค้า", "text", "กาแฟ / ชาและมัทฉะ / โกโก้และนม / เครื่องดื่มอื่น ๆ / เบเกอรี", "join"),
 ("ProductType", "Products", "ลักษณะสินค้า", "text", "ร้อน / เย็น / เบเกอรี", "join"),
 ("Unit", "Products", "หน่วยนับ", "text", "แก้ว / ชิ้น", "join"),
 ("Quantity", "Sales", "จำนวนสินค้าต่อรายการ (ตัดคำหน่วยออก)", "int", "1–15 หน่วย (0/-1 flagged)", "ต้นฉบับ (ปรับ)"),
 ("UnitPrice", "Products", "ราคาขายต่อหน่วย", "float", "บาท 35–95", "join"),
 ("UnitCost", "Products", "ต้นทุนต่อหน่วย", "float", "บาท 14–48", "join"),
 ("Promotion", "Sales", "ประเภทโปรโมชั่น (ข้อมูลอ้างอิงหลัก)", "text", "ราคาปกติ / ส่วนลดนักเรียนและนักศึกษา / โปรโมชั่นวันพิเศษ / โปรโมชั่นตามฤดูกาล", "ต้นฉบับ"),
 ("DiscountRate", "Sales", "อัตราส่วนลดที่กำหนดจาก Promotion", "float", "0.00 / 0.10 / 0.15 / 0.20", "ต้นฉบับ (แก้ตามกฎ)"),
 ("DiscountRate_raw", "Sales", "อัตราส่วนลดตามที่บันทึกเดิม (หลังแปลง %)", "float", "0.00–0.20", "ต้นฉบับ (เก็บเพื่อตรวจสอบ)"),
 ("SalesChannel", "Sales", "ช่องทางการสั่งซื้อ (รวม Walk-in/Pre-order)", "text", "หน้าร้าน / สั่งล่วงหน้า", "ต้นฉบับ (ปรับ)"),
 ("PaymentMethod", "Sales", "วิธีชำระเงิน ค่าว่าง → ไม่ระบุ", "text", "QR Code / เงินสด / บัตรเครดิต/เดบิต / ไม่ระบุ", "ต้นฉบับ (ปรับ)"),
 ("WaitingTime", "Sales", "ระยะเวลารอรับสินค้า (นอกโดเมน → ว่าง)", "int", "0–30 นาที, ว่าง", "ต้นฉบับ (ปรับ)"),
 ("WaitOver10", "Sales", "รอเกิน 10 นาทีหรือไม่", "bool", "True/False/ว่าง", "สร้างใหม่"),
 ("SatisfactionScore", "Sales", "คะแนนพึงพอใจ ว่าง = ไม่ได้ประเมิน", "int", "1–5, ว่าง", "ต้นฉบับ (ปรับ)"),
 ("IsRated", "Sales", "มีการประเมินความพึงพอใจหรือไม่", "bool", "True/False", "สร้างใหม่"),
 ("GrossSales", "Sales", "ยอดขายก่อนส่วนลด = Quantity × UnitPrice", "float", "บาท", "สร้างใหม่"),
 ("DiscountAmount", "Sales", "จำนวนเงินส่วนลด = GrossSales × DiscountRate", "float", "บาท", "สร้างใหม่"),
 ("NetSales", "Sales", "ยอดขายสุทธิ = GrossSales − DiscountAmount", "float", "บาท", "สร้างใหม่"),
 ("COGS", "Sales", "ต้นทุนสินค้า = Quantity × UnitCost", "float", "บาท", "สร้างใหม่"),
 ("GrossProfit", "Sales", "กำไรขั้นต้น = NetSales − COGS", "float", "บาท", "สร้างใหม่"),
 ("is_valid_branch", "Sales", "BranchID ถูกต้อง (ใช้กับตัวชี้วัดรายสาขา)", "bool", "True/False", "สร้างใหม่"),
 ("is_valid_product", "Sales", "ProductID พบใน Products", "bool", "True/False", "สร้างใหม่"),
 ("is_valid_qty", "Sales", "Quantity อยู่ในช่วง 1–15", "bool", "True/False", "สร้างใหม่"),
 ("is_valid_fin", "Sales", "ใช้ในตัวชี้วัดการเงินได้ (product & qty ถูกต้อง)", "bool", "True/False", "สร้างใหม่"),
]
dd = pd.DataFrame(DD, columns=["field", "table", "description", "data_type", "unit_domain", "source"])
ex = []
for f in dd.field:
    c = f.split("/")[0]
    ex.append(str(s[c].dropna().iloc[0]) if c in s.columns else ("07:00" if "Time" in f else ""))
dd["example"] = ex
dd.to_csv(M / "Data_Dictionary.csv", index=False, encoding="utf-8-sig")
sheets = {"DataDictionary": dd}
for n in ["quality_table_summary", "quality_field_profile", "cleaning_log", "reconciliation", "fk_check_before_after", "domain_check_before_after", "stats_impact_before_after", "missing_before_after"]:
    sheets[n[:31]] = pd.read_csv(M / f"{n}.csv", encoding="utf-8-sig")
for p in sorted((M / "eda").glob("*.csv")):
    sheets[("EDA_" + p.stem)[:31]] = pd.read_csv(p, encoding="utf-8-sig")
with pd.ExcelWriter(M / "Method_Evidence.xlsx") as xw:
    for k, v in sheets.items(): v.to_excel(xw, sheet_name=k, index=False)
res = {}
for p in sorted((ROOT / "03_Results").glob("*.csv")):
    res[p.stem[:31]] = pd.read_csv(p, encoding="utf-8-sig")
with pd.ExcelWriter(ROOT / "03_Results" / "Q1-Q5_Results.xlsx") as xw:
    for k, v in res.items(): v.to_excel(xw, sheet_name=k, index=False)
print("ok", len(dd), "fields;", len(sheets), "method sheets;", len(res), "result sheets")
