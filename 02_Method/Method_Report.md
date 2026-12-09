# รายงานวิธีการ (Method) — ร้านกาแฟภูเหนือ · ข้อมูล v1.0

## 1. Pipeline (ทำซ้ำได้: `.\run_all.ps1`)
| ขั้น | สคริปต์ | Input → Output |
|---|---|---|
| 1 เตรียมข้อมูล | src/01_clean.py | raw/*.csv → 01_Data/Sales_cleaned.csv (18,000×39), cleaning_log, reconciliation, FK/domain check, กราฟก่อน–หลัง |
| 2 EDA + ภารกิจ 3 | src/02_analysis.py | Sales_cleaned → 02_Method/eda/*, 03_Results/Q1–Q5, EDA_Insights.md |
| 3 Dashboard | src/03_build_dashboard.py | Sales_cleaned → 04_Dashboard/PhuNuea_Dashboard.html (offline) |
| 4 Data Dictionary | src/04_data_dictionary.py | → Data_Dictionary.csv, Method_Evidence.xlsx (22 sheets), Q1-Q5_Results.xlsx |
| 5 สไลด์ | src/05_slides.py | → 05_Presentation/PhuNuea_Presentation.pptx (10 หน้า), PhuNuea_Appendix_QA.pptx, Presentation_Script.md |
| 6 คู่มือ | src/06_user_manual.py | → 04_Dashboard/User_Manual_Infographic.png/.pdf |
| 7 Quick Guide | src/07_quick_guide.py | → 00_QUICK_GUIDE_กรรมการ.png/.pdf |
| 8 สคริปต์ PDF | src/08_script_pdf.py | → 05_Presentation/Presentation_Script.pdf |

ตรวจความถูกต้อง: assert ในโค้ด (ผลรวมรายสาขา = ยอดรวม, Gross − Discount = Net, ชั่วโมงขายตรงกับเวลาขาย) และคำนวณตัวเลขหลักซ้ำแบบอิสระจากข้อมูลดิบ ได้ผลตรงกันทุกตัว

## 2. ข้อมูลก่อน–หลัง (หลักฐาน)
- `quality_table_summary.csv` — แถว/คอลัมน์/คีย์ซ้ำ/FK match ก่อน–หลัง
- `fk_check_before_after.csv` — FK match: ชุดรายสาขา BranchID **100%**, ชุดการเงิน ProductID **100%**
- `domain_check_before_after.csv` — ค่าผิดโดเมน 9 ฟิลด์ ก่อน→หลัง (ที่เหลือ = แถวติด flag ไม่ถูกนำไปคำนวณ)
- `stats_impact_before_after.csv` — mean/sd/min/max ก่อน–หลัง (เช่น WaitingTime sd 18.58 → 4.09)
- `1_2_before_after.png` — กราฟแท่งค่าผิดโดเมน + boxplot ก่อน–หลัง
- `reconciliation.csv` — ยอดรวมก่อน–หลังพร้อมคำอธิบายส่วนต่าง; assert ผลรวมรายสาขา = ยอดรวม, Gross − Discount = Net

## 3. หลักการตัดสินใจ
- **ลบ** เฉพาะแถวซ้ำทั้งแถว (36) · **แก้** รูปแบบ (วันที่ 60, "1 แก้ว" 30, "10%" 30, ช่องทาง 60) · **คงแถว + flag** (BranchID ว่าง 12, P999 18, qty ≤0 12) · **NaN** (WaitingTime 999/−5, คะแนน 0/6, ค่าว่าง) · ส่วนลดยึด Promotion (แก้ 36)
- ใช้ข้อมูลตามตัวชี้วัด: การเงินใช้ `is_valid_fin`, รายสาขาใช้ `is_valid_branch`, คะแนนใช้เฉพาะที่ประเมิน
- ค่าเฉลี่ยต่อวันหารด้วยจำนวนวันในปฏิทิน (จันทร์ 53 วัน วันอื่น 52)

## 4. ข้อจำกัด
ข้อมูล 12 เดือน · ไม่มีรหัสลูกค้า/ออร์เดอร์ · ความสัมพันธ์ ≠ เหตุและผล · กำไรขั้นต้นไม่รวมค่าเช่า/ค่าแรง
