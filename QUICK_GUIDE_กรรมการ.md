# Quick Guide สำหรับกรรมการ — ร้านกาแฟภูเหนือ (5 นาที)

1. **เปิด Dashboard ออนไลน์ (ไม่ต้องล็อกอิน):** https://toyotaasa49-del.github.io/phunuea-coffee-analytics/ · สำรอง: https://claude.ai/artifact/3v7rdJh317Md69qAhadkfF · **สำรองออฟไลน์:** ดับเบิลคลิก `03_Dashboard/PhuNuea_Dashboard.html` (Chrome/Edge, ออฟไลน์ ไม่ต้องล็อกอิน)
   - **บัญชีทดสอบ:** ชื่อผู้ใช้ `judge` · รหัสผ่าน `PhuNuea2569` · สิทธิ์: ดู/กรอง/ค้นหา/ส่งออกได้ทุกหน้า (อ่านอย่างเดียว) · ปุ่ม "ออก" มุมขวาบน
   - **มือถือ:** เปิดลิงก์เดียวกันได้เลย · กดปุ่ม ⚙ ตัวกรอง เพื่อเปิด/ปิดตัวกรอง · ปัดซ้าย–ขวาที่กราฟเพื่อดูเต็ม
2. **ดูคู่มือ 1 หน้า:** `03_Dashboard/User_Manual_Infographic.pdf`
3. **ดูสไลด์:** `04_Presentation/PhuNuea_Presentation.pptx` (ชุดหลัก 12 สไลด์ + ภาคผนวกสำหรับ Q&A, มีโน้ตพูด + เวลา) · สคริปต์พูดและคำถามที่คาดว่าจะถาม: `04_Presentation/Presentation_Script.md`
4. **รันซ้ำทั้งหมด:** `pip install -r requirements.txt` แล้ว `.\run_all.ps1` (≈1 นาที)

## จับคู่เกณฑ์ → หลักฐาน
| เกณฑ์ | ไฟล์หลักฐาน |
|---|---|
| 3.5.1.1 ตรวจคุณภาพ (missing, key, FK, domain) | `02_Method/quality_table_summary.csv`, `quality_field_profile.csv`, `fk_check_before_after.csv`, `domain_check_before_after.csv` |
| 3.5.1.2 จัดการข้อมูล + ก่อน–หลัง | `02_Method/cleaning_log.csv` (เหตุผลทุกขั้น), `stats_impact_before_after.csv`, `1_2_before_after.png`, `reconciliation.csv` |
| 3.5.1.3 ข้อมูลพร้อมใช้ + Data Dictionary | `01_Data/Sales_cleaned.csv` (+ .xlsx, sample 200), `02_Method/Data_Dictionary.csv` |
| 3.5.2 EDA (สถิติ, กราฟ, แบ่งชั้น, insight) | `02_Method/eda/*`, `02_Method/EDA_Insights.md` |
| 3.5.3 ตอบ 5 คำถาม | `03_Results/Q1–Q5_*.csv/png`, `Q1-Q5_Results.xlsx`, สไลด์ 8–14 |
| 3.5.4 Dashboard (ใช้งาน/ตัวกรอง/insight/ความเร็ว) | Dashboard + `03_Dashboard/evidence/performance_test.md` |
| 3.5.5 นำเสนอ/คู่มือ | สไลด์, Infographic, README.md, `02_Method/Method_Report.md` |

## ตัวเลขตรวจทานเร็ว (ไม่กรอง)
ยอดขายสุทธิ 1,853,799.75 บาท · กำไรขั้นต้น 1,061,710.75 บาท (57.27%) · 18,000 รายการ (ชุดการเงิน 17,970)
