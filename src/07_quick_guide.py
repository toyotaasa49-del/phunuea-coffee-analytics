# -*- coding: utf-8 -*-
"""Quick Guide สำหรับกรรมการ 1 หน้า -> 00_QUICK_GUIDE_กรรมการ.png / .pdf (ที่โฟลเดอร์หลัก)"""
import json
from pathlib import Path
import logging, matplotlib
logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = Path(__file__).resolve().parents[1]
R = json.loads((ROOT / "03_Results" / "results.json").read_text(encoding="utf-8"))
K = R["kpi"]
plt.rcParams["font.family"] = ["Leelawadee UI", "Segoe UI Symbol"]
GREEN, ORANGE, INK, MUTED, SOFT, WHITE = "#2F6B4F", "#C8873A", "#1F2A24", "#5F6B64", "#E8F0EA", "#FFFFFF"
URL = "https://toyotaasa49-del.github.io/phunuea-coffee-analytics/"

fig = plt.figure(figsize=(8.27, 11.69)); ax = fig.add_axes([0, 0, 1, 1]); ax.set_xlim(0, 100); ax.set_ylim(0, 141.4); ax.axis("off")
def box(x, y, w, h, fc=SOFT, ec="none"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.2", fc=fc, ec=ec, lw=1))
def t(x, y, s, size=9, color=INK, bold=False, ha="left", va="top"):
    ax.text(x, y, s, fontsize=size, color=color, fontweight="bold" if bold else "normal", ha=ha, va=va, linespacing=1.45)
def head(x, y, n, s):
    ax.add_patch(plt.Circle((x + 2.2, y - 2.0), 2.0, color=ORANGE)); t(x + 2.2, y - 2.0, n, 10, WHITE, True, "center", "center")
    t(x + 5.6, y - 0.4, s, 12, GREEN, True)

# ---- หัว
box(0, 128.4, 100, 13, GREEN)
t(5, 138.6, "Quick Guide สำหรับกรรมการ", 20, WHITE, True)
t(5, 133.0, "ร้านกาแฟภูเหนือ · การวิเคราะห์ข้อมูล 1 ปี (1 ธ.ค. 2568 – 30 พ.ย. 2569) · ตรวจครบใน 5 นาที", 10, SOFT)

# ---- 1 เปิดระบบ
y = 125
head(4, y, "1", "เปิดระบบ (ใช้ได้ทั้งคอมและมือถือ)")
box(4, 99.4, 92, 20.3, SOFT)
t(7, 117.6, "ลิงก์ออนไลน์", 9, MUTED); t(7, 114.6, URL, 11.5, GREEN, True)
t(7, 109.4, "บัญชีทดสอบ", 9, MUTED)
t(7, 106.4, "ชื่อผู้ใช้   judge", 11.5, INK, True); t(40, 106.4, "รหัสผ่าน   PhuNuea2569", 11.5, INK, True)
t(7, 102.2 + 0.2, "สิทธิ์: ดู กรอง ค้นหา ส่งออก CSV ได้ทุกหน้า (อ่านอย่างเดียว) · สำรองออฟไลน์: เปิดไฟล์ 04_Dashboard/PhuNuea_Dashboard.html", 8.5, MUTED)

# ---- 2 ตรวจ 3 ขั้น
y = 98
head(4, y, "2", "ตรวจการใช้งาน 3 ขั้น")
steps = [("ล็อกอิน", "หน้าภาพรวมแสดงตัวเลขหลัก\nและการ์ดคำตอบ 5 ข้อ"),
         ("คลิกการ์ดคำตอบ", "เข้าหน้าข้อ 1–5 ได้ใน 1 คลิก\nเปลี่ยนตัวกรอง ข้อสรุปคำนวณใหม่"),
         ("หน้า \"คุณภาพข้อมูล\"", "ดูขั้นตอนทำความสะอาด\nกดปุ่ม ▶ ทดสอบความเร็วได้สด")]
for i, (a, b) in enumerate(steps):
    x = 4 + i * 31
    box(x, 78.5, 29.5, 14.5, SOFT)
    t(x + 2.5, 91.0, a, 10.5, GREEN, True); t(x + 2.5, 86.6, b, 8.8)
    if i < 2: t(x + 30.3, 85.6, "›", 16, MUTED, True, "center", "center")
t(4, 77.0, "บนมือถือ: กดปุ่ม \"⚙ ตัวกรอง\" เพื่อเปิด/ปิดตัวกรอง · ปัดซ้าย–ขวาที่กราฟเพื่อดูเต็ม", 8.5, MUTED)

# ---- 3 อยากดูอะไร -> เปิดไฟล์ไหน
y = 72.5
head(4, y, "3", "อยากดูอะไร → เปิดไฟล์ไหน")
rows = [("ข้อมูล", "ทำความสะอาดอย่างไร", "02_Method/cleaning_log.csv (เหตุผลทุกขั้น) · 1_2_before_after.png · reconciliation.csv"),
        ("", "", "ข้อมูลพร้อมใช้ 01_Data/Sales_cleaned.csv · คำอธิบายตัวแปร 02_Method/Data_Dictionary.csv"),
        ("สำรวจ", "สถิติ แนวโน้ม ความสัมพันธ์", "แดชบอร์ดหน้า \"สำรวจข้อมูล\" · 02_Method/eda/"),
        ("คำตอบ", "ผลวิเคราะห์ 5 ข้อ", "03_Results/ (ตาราง + กราฟ ข้อ 1–5) · Q1-Q5_Results.xlsx"),
        ("ระบบ", "แดชบอร์ดและวิธีใช้", "ลิงก์ด้านบน · 04_Dashboard/User_Manual_Infographic.pdf"),
        ("", "ผลทดสอบความเร็ว", "04_Dashboard/evidence/performance_test.md · ปุ่มทดสอบในแดชบอร์ด"),
        ("นำเสนอ", "สไลด์", "05_Presentation/PhuNuea_Presentation.pdf (10 หน้า)"),
        ("", "สคริปต์ + หลักฐานตอบคำถาม", "06_Speaker_Script/Presentation_Script.pdf · 05_Presentation/PhuNuea_Appendix_QA.pdf"),
        ("วิธีทำ", "สรุปขั้นตอนทั้งหมด", "02_Method/Method_Report.md · โค้ดทั้งหมดในโฟลเดอร์ src/")]
y0, rh = 66.8, 3.55
box(4, y0 - rh * len(rows) - 0.8, 92, rh * len(rows) + 1.6, WHITE, "#C9D6CE")
for i, (a, b, c) in enumerate(rows):
    yy = y0 - i * rh
    if a and i: ax.plot([5.5, 94.5], [yy + 0.9, yy + 0.9], color="#E1E8E3", lw=0.8)
    t(6, yy, a, 8.8, ORANGE, True); t(15, yy, b, 8.8, INK, True); t(41, yy, c, 8.0, INK)

# ---- 4 ตัวเลขตรวจทาน + 5 โฟลเดอร์
y = 32.5
head(4, y, "4", "ตัวเลขหลัก (ทั้งปี ไม่กรอง)")
nums = [(f"{K['net']:,.0f}", "ยอดขายสุทธิ (บาท)"), (f"{K['gp']:,.0f}", "กำไรขั้นต้น (บาท)"),
        (f"{K['gm_pct']:.2f}%", "อัตรากำไรขั้นต้น"), (f"{K['lines']:,}", "รายการขาย")]
for i, (a, b) in enumerate(nums):
    x = 4 + i * 11.6 if False else 4 + (i % 2) * 22.6
    yy = 26.5 - (i // 2) * 9.5
    box(x, yy - 7.6, 21.4, 8.6, SOFT)
    t(x + 1.8, yy - 0.6, a, 12.5, GREEN, True); t(x + 1.8, yy - 4.6, b, 8.2, MUTED)
head(51, y, "5", "โฟลเดอร์ (เรียงตามลำดับงาน)")
tree = [("01_Data", "ข้อมูลที่ทำความสะอาดแล้ว"), ("02_Method", "วิธีทำ + หลักฐานก่อน–หลัง + EDA"),
        ("03_Results", "คำตอบ 5 ข้อ (ตาราง/กราฟ)"), ("04_Dashboard", "แดชบอร์ด + คู่มือ + ผลความเร็ว"),
        ("05_Presentation", "สไลด์ + ภาคผนวก Q&A"), ("06_Speaker_Script", "สคริปต์พูด (แยกจากสไลด์)"), ("src · raw", "โค้ดทั้งหมด · ข้อมูลดิบ (ไม่แก้ไข)")]
for i, (a, b) in enumerate(tree):
    yy = 27.2 - i * 2.95
    t(52.5, yy, a, 8.8, GREEN, True); t(70, yy, b, 8.2)
t(52.5, 6.9, "รันใหม่ทั้งหมด: pip install -r requirements.txt แล้ว .\\run_all.ps1", 8.2, MUTED)

box(0, 0, 100, 4.6, GREEN)
t(50, 2.3, "ทุกตัวเลขตรวจย้อนได้: raw → src/*.py → 03_Results → แดชบอร์ด/สไลด์ (ชุดข้อมูล v1.0)", 8.5, WHITE, False, "center", "center")

for ext in ("png", "pdf"):
    fig.savefig(ROOT / f"00_QUICK_GUIDE_กรรมการ.{ext}", dpi=200)
print("ok quick guide")
