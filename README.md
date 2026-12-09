# ร้านกาแฟภูเหนือ — ผลงานการแข่งขัน Data Analytics (ปวช. ประเภททีม) ภาคเหนือ ครั้งที่ 38

ชุดข้อมูล: 1 ธ.ค. 2568 – 30 พ.ย. 2569 (365 วัน) · เวอร์ชันข้อมูล **v1.0 (cleaned 2026-12-09)**

## โครงสร้างไฟล์ (ตรงกับ "ผลงานที่ต้องส่งมอบ")

| ผลงาน | ไฟล์ |
|---|---|
| **1. Data** | `01_Data/Sales_cleaned.csv` (18,000 แถว 39 คอลัมน์), `Branches_cleaned.csv`, `Products_cleaned.csv`, `PhuNuea_cleaned.xlsx` (ทุกตาราง + CleaningLog + Reconciliation), **ไฟล์ทดสอบขนาดเล็ก** `Sales_sample_200.csv` |
| **2. Method** | `02_Method/Data_Dictionary.csv`, `Method_Evidence.xlsx` (Data Dictionary, โปรไฟล์ก่อน–หลัง, Cleaning Log, Reconciliation, ผล EDA), `quality_*.csv`, `cleaning_log.csv`, `reconciliation.csv`, **`fk_check_before_after.csv`, `domain_check_before_after.csv`, `stats_impact_before_after.csv`, `1_2_before_after.png`**, `eda/*.png|csv`, **`EDA_Insights.md`, `Method_Report.md`**, สคริปต์ใน `src/` |
| **3. Dashboard** | `03_Dashboard/PhuNuea_Dashboard.html` (ไฟล์เดียว ออฟไลน์, มี breadcrumb) + `User_Manual_Infographic.png/.pdf` (คู่มือ 1 หน้า) + `evidence/performance_test.md` |
| **Online** | `docs/index.html` = สำเนาแดชบอร์ดสำหรับ GitHub Pages (สร้างโดย 03_build_dashboard.py) |
| **4. Presentation** | `04_Presentation/PhuNuea_Presentation.pptx` (10 สไลด์ ~9:10 นาที + ไฟล์ภาคผนวก PhuNuea_Appendix_QA 16 หน้าสำหรับ Q&A, มีโน้ตพูด + PDF) + `Presentation_Script.md` (สคริปต์พูด + เตรียม Q&A) + หลักฐาน `03_Results/*.csv|png`, `Q1-Q5_Results.xlsx`, `results.json` |

**สำหรับกรรมการ:** เริ่มที่ `QUICK_GUIDE_กรรมการ.md` (จับคู่เกณฑ์ → ไฟล์หลักฐาน)

## วิธีเปิดแดชบอร์ด
**ออนไลน์ (ไม่ต้องล็อกอิน):** https://toyotaasa49-del.github.io/phunuea-coffee-analytics/ · **ออนไลน์สำรอง:** https://claude.ai/artifact/3v7rdJh317Md69qAhadkfF · **ออฟไลน์ (สำรอง):** ไฟล์ด้านล่าง

ดับเบิลคลิก `03_Dashboard/PhuNuea_Dashboard.html` → เปิดด้วย Chrome หรือ Edge (ไม่ต้องติดตั้ง/ไม่ต้องใช้อินเทอร์เน็ต)
- เมนูบน: ภาพรวม · ข้อ 1–5 · ข้อมูล (ค้นหา/ส่งออก CSV) · คุณภาพข้อมูล (Cleaning log + ทดสอบความเร็ว)
- ตัวกรอง: สาขา ทำเล ช่วงวันที่ ประเภทสินค้า ช่องทาง · ปุ่ม ↺ รีเซ็ต · ปุ่ม 🖨️ PDF · ปุ่ม 🌓 โหมดมืด
- ทดสอบความเร็ว: หน้า "คุณภาพข้อมูล" → ▶ ทดสอบเปลี่ยนตัวกรอง 20 ครั้ง → ⬇ CSV

## วิธีรันซ้ำ (Reproducible)
เครื่องมือ: Python 3.13, pandas 3.1, numpy, matplotlib 3.11, openpyxl, python-pptx, Pillow (Windows 11, ฟอนต์ Leelawadee UI)
```
pip install -r requirements.txt
.
un_all.ps1                     # รันทุกขั้นในคำสั่งเดียว (หรือ bash run_all.sh)
# หรือทีละขั้น:
python src/01_clean.py            # ภารกิจ 1: ตรวจ/ทำความสะอาด/สร้างตัวแปร → 01_Data, 02_Method
python src/02_analysis.py         # ภารกิจ 2–3: EDA + ตอบคำถาม 5 ข้อ → 02_Method/eda, 03_Results
python src/03_build_dashboard.py  # ภารกิจ 4: สร้างแดชบอร์ด → 03_Dashboard
python src/04_data_dictionary.py  # ภารกิจ 1.4: Data Dictionary + Excel หลักฐาน
python src/05_slides.py           # ภารกิจ 5: สไลด์ → 04_Presentation
python src/06_user_manual.py      # คู่มือ Infographic → 03_Dashboard
```
ข้อมูลต้นฉบับอยู่ใน `raw/` (ไม่แก้ไข)

## สรุปการทำความสะอาด (รายละเอียดใน `02_Method/cleaning_log.csv`)
| ปัญหา | แถว | การจัดการ |
|---|---|---|
| แถวซ้ำทุกฟิลด์ | 36 | ลบ |
| SaleDate รูปแบบ dd/mm/yyyy | 60 | แปลงเป็น ISO (ตามคู่มือ) |
| BranchID ว่าง | 12 | UNKNOWN + ไม่ใช้ในรายสาขา |
| ProductID P999 | 18 | flag ไม่ใช้ในการเงิน |
| Quantity มีคำหน่วย / 0, −1 | 30 / 12 | ตัดหน่วย / flag ไม่ใช้ |
| DiscountRate เป็น % / ไม่ตรง Promotion | 30 / 36 | แปลง / ใช้ Promotion เป็นหลัก (ตามคู่มือ) |
| SalesChannel ภาษาอังกฤษ/ช่องว่าง | 60 | ปรับมาตรฐาน |
| PaymentMethod ว่าง | 54 | "ไม่ระบุ" |
| WaitingTime ว่าง / 999, −5 | 90 / 12 | NaN |
| SatisfactionScore ว่าง / 0, 6 | 720 / 12 | NaN (ไม่ใช่ 0) |

Reconciliation: ยอดขายสุทธิ raw 1,856,605.25 → cleaned 1,853,799.75 บาท (−2,805.50; −0.15%)

## คำตอบหลัก
1. **ผลประกอบการ**: ยอดขายสุทธิ 1,853,800 บาท กำไรขั้นต้น 1,061,711 บาท (57.27%). เชียงใหม่ยอดสูงสุด (402,759) แต่อัตรากำไรต่ำสุด 55.35%; แพร่/กำแพงเพชร 58.62% สูงสุด
2. **สินค้า**: ยอดนิยม อเมริกาโนเย็น (4,066 แก้ว); กำไรสูงสุด เอสเปรสโซเย็น (152,441 บาท). มัทฉะลาเต้ +54% (ยอด/วัน ครึ่งหลัง vs ครึ่งแรก) vs มอคค่า +15%; มัทฉะอัตรากำไรต่ำ ~46%
3. **วันหยุด**: พร้อมกันทุกสาขา = **วันพุธ**; แยกสาขา: กำแพงเพชร อาทิตย์ · น่าน พุธ · ลำปาง เสาร์ · เชียงราย พุธ · เชียงใหม่ อาทิตย์ · แพร่ อังคาร (เสียกำไรน้อยกว่า ~25,000 บาท/ปี)
4. **โปรโมชั่น**: โปรวันพิเศษหน่วย/วัน +7% แต่กำไร/วัน −8% (ไม่คุ้ม); โปรฤดูกาลเหมาะแหล่งท่องเที่ยว (+22% กำไร/วัน); ส่วนลดนักเรียนเหมาะใกล้สถานศึกษา (37% ของรายการ)
5. **บริการ**: รอเกิน 10 นาที 18.6% (เชียงใหม่ 22.5% สูงสุด); Spearman ρ = −0.44; คะแนน 4.24 → 3.44 เมื่อรอ >10 นาที; หน้าร้าน 21.2% vs สั่งล่วงหน้า 8.3%

## ข้อจำกัด
กำไรเป็นกำไรขั้นต้น · ไม่มี CustomerID/OrderID · โปรโมชั่นไม่มีกลุ่มควบคุม (ความสัมพันธ์ ไม่ใช่เหตุและผล) · ข้อมูล 12 เดือน · ใช้ AI ช่วยแนะนำโค้ด ทีมตรวจทานตัวเลขด้วย reconciliation และ assert ในโค้ด
