"""Infographic คู่มือการใช้งาน Dashboard (PNG + PDF) -> 04_Dashboard/User_Manual_Infographic.png/.pdf"""
import json, sys
from pathlib import Path
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.patches import FancyBboxPatch

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "04_Dashboard"
for f in ["C:/Windows/Fonts/LeelawUI.ttf", "C:/Windows/Fonts/tahoma.ttf"]:
    if Path(f).exists():
        font_manager.fontManager.addfont(f); plt.rcParams["font.family"] = font_manager.FontProperties(fname=f).get_name(); break
fb = "C:/Windows/Fonts/LeelaUIb.ttf"
BOLD = font_manager.FontProperties(fname=fb) if Path(fb).exists() else None
SYM = font_manager.FontProperties(fname="C:/Windows/Fonts/seguisym.ttf", size=15)
G, B, INK, MUT, BG = "#2F6B4F", "#C8873A", "#1F2A24", "#5F6B65", "#F4F1EA"
R = json.loads((ROOT / "03_Results" / "results.json").read_text(encoding="utf-8"))

fig = plt.figure(figsize=(8.27, 11.69))  # A4
ax = fig.add_axes([0, 0, 1, 1]); ax.set_xlim(0, 100); ax.set_ylim(0, 141.4); ax.axis("off")
fig.patch.set_facecolor("white")

def box(x, y, w, h, fc=BG, ec="none"):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.6", fc=fc, ec=ec, lw=1))
def T(x, y, s, size=9, c=INK, bold=False, **kw):
    ax.text(x, y, s, fontsize=size, color=c, fontproperties=BOLD if bold and BOLD else None, va="top", **kw) if not (bold and BOLD) else \
        ax.text(x, y, s, fontsize=size, color=c, fontproperties=BOLD.copy(), va="top", **kw)
def TB(x, y, s, size=9, c=INK, **kw):
    fp = BOLD.copy() if BOLD else font_manager.FontProperties(); fp.set_size(size)
    ax.text(x, y, s, color=c, fontproperties=fp, va="top", **kw)

# header
ax.add_patch(plt.Rectangle((0, 128), 100, 13.4, fc=G))
TB(5, 138.5, "คู่มือใช้งาน Dashboard ร้านกาแฟภูเหนือ", 20, "white")
ax.text(5, 132.3, "ฉบับย่อ 1 หน้า · สำหรับผู้บริหารและกรรมการ · ข้อมูล v1.0 (1 ธ.ค. 2568 – 30 พ.ย. 2569, 18,000 รายการ)",
        fontsize=9.5, color="#E3EFE8", va="top")
ax.text(5, 129.9, "จัดทำโดย ทีม 4 อศจ.กำแพงเพชร · วิทยาลัยเทคนิคกำแพงเพชร · นายธนกฤต กระจ่างพุ่ม · นายปิยวัฒน์ วิไลสุข", fontsize=8.5, color="#E3EFE8", va="top")

# step 1-3 row
steps = [("1", "เปิด + ล็อกอิน", "คอม/มือถือ เปิดลิงก์\ntoyotaasa49-del.github.io/\nphunuea-coffee-analytics\nชื่อผู้ใช้: judge\nรหัสผ่าน: PhuNuea2569"),
         ("2", "ดูภาพรวม", "ตัวเลขหลัก 7 ตัวด้านบน\n+ การ์ดคำตอบ 5 ข้อ\nคลิกการ์ด = เข้าหน้ารายละเอียด"),
         ("3", "กรองข้อมูล", "สาขา · ทำเล · ช่วงวันที่\nประเภทสินค้า · ช่องทาง\nทุกกราฟ/ข้อความคำนวณใหม่")]
for i, (n, h, d) in enumerate(steps):
    x = 5 + i * 31
    box(x, 101, 28, 24)
    ax.add_patch(plt.Circle((x + 4.5, 120.5), 3, fc=B)); TB(x + 4.5, 122.3, n, 14, "white", ha="center")
    TB(x + 9, 122.6, h, 13, G)
    ax.text(x + 2.5, 115.5, d, fontsize=9, color=INK, va="top", linespacing=1.5)

# navigation map
TB(5, 97, "แผนที่หน้า (เมนูด้านบน · มี breadcrumb และลิงก์ กลับหน้าภาพรวม ทุกหน้า)", 12, G)
pages = [("ภาพรวม", "KPI + คำตอบ 5 ข้อ"), ("1 ผลประกอบการ", "ยอดขาย/กำไรรายสาขา"), ("2 สินค้า", "เมนูขายดี, มัทฉะ vs มอคค่า"),
         ("3 วันหยุด", "กำไร/วัน ตามวันในสัปดาห์"), ("4 โปรโมชั่น", "ผลโปรตามทำเล"), ("5 บริการ", "รอ >10 นาที vs ความพึงพอใจ"),
         ("ข้อมูล", "ค้นหา/เรียง/ส่งออก CSV"), ("สำรวจ · คุณภาพข้อมูล", "สถิติ/กราฟ EDA · ก่อน–หลัง · ความเร็ว")]
for i, (p, d) in enumerate(pages):
    x = 5 + (i % 4) * 23; y = 92 - (i // 4) * 11
    box(x, y - 9, 21.5, 9, fc="white", ec=G)
    TB(x + 1.5, y - 1.2, p, 9.5, INK); ax.text(x + 1.5, y - 5, d, fontsize=7.5, color=MUT, va="top")

# how to read an insight
box(5, 47, 90, 22)
TB(8, 66.5, "อ่านกล่องสรุปในแต่ละหน้าอย่างไร", 12, G)
for i, (k, d) in enumerate([("What", "เกิดอะไรขึ้น — ตัวเลขหลักตามตัวกรองปัจจุบัน"),
                            ("So What", "สำคัญอย่างไรต่อธุรกิจ — เทียบกับค่าเฉลี่ย/กลุ่มอื่น"),
                            ("Now What", "ควรทำอะไร — ใคร ทำอะไร วัดผลด้วย KPI ใด"),
                            ("ข้อจำกัด", "ข้อควรระวังในการตีความ (เช่น กำไรขั้นต้น ≠ กำไรสุทธิ)")]):
    TB(10, 61 - i * 3.6, k, 10, B); ax.text(27, 61 - i * 3.6, d, fontsize=9.5, color=INK, va="top")

# tools row
TB(5, 43, "เครื่องมือ", 12, G)
tools = [("↺", "รีเซ็ตตัวกรอง"), ("⬇", "ส่งออก CSV\nทุกตาราง"), ("⎙", "บันทึก PDF\n(ปุ่มพิมพ์)"), ("☾", "โหมดมืด"), ("⚙", "มือถือ: ปุ่มตัวกรอง\nปัดกราฟซ้าย–ขวา")]
for i, (ic, d) in enumerate(tools):
    x = 5 + i * 18.2
    box(x, 28, 16.5, 12, fc="white", ec="#D8D2C4")
    ax.text(x + 8.25, 38.6, ic, fontsize=15, ha="center", va="top", color=G, fontproperties=SYM)
    ax.text(x + 8.25, 33.2, d, fontsize=8.5, ha="center", va="top", color=INK, linespacing=1.3)

# key answers
k = R["kpi"]; q5 = R["q5"]
box(5, 6, 90, 19, fc=G)
TB(8, 23, "คำตอบสำคัญที่ควรเห็นเมื่อเปิด (ไม่กรอง)", 11.5, "white")
lines = [f"ยอดขายสุทธิ {k['net']:,.0f} บาท · กำไรขั้นต้น {k['gp']:,.0f} บาท · อัตรากำไร {k['gm_pct']:.1f}%",
         "สาขายอดขายสูงสุด เชียงใหม่ · วันหยุดร่วมที่เสียกำไรน้อยสุด วันพุธ",
         "โปรวันพิเศษ: ขายได้จำนวนแก้วเพิ่ม แต่กำไร/วันลด · โปรฤดูกาลได้ผลที่แหล่งท่องเที่ยว",
         f"รอเกิน 10 นาที {q5['over10_pct']:.1f}% · ความพึงพอใจ จาก {q5['sat_le10']:.2f} เหลือ {q5['sat_gt10']:.2f}"]
for i, l in enumerate(lines):
    ax.text(8, 18.8 - i * 3.2, "• " + l, fontsize=9.5, color="white", va="top")
ax.text(5, 3.2, "ปัญหาที่พบบ่อย: หน้าว่าง: ตรวจว่าวันที่เริ่ม ≤ วันที่สิ้นสุด หรือกดรีเซ็ตตัวกรอง · ตัวอักษรเพี้ยน: เปิดด้วย Chrome/Edge รุ่นล่าสุด",
        fontsize=8, color=MUT, va="top")

fig.savefig(OUT / "User_Manual_Infographic.png", dpi=150)

# หน้า 2: ภาพหน้าจอจริงของแดชบอร์ด
from matplotlib.backends.backend_pdf import PdfPages
import matplotlib.image as mpimg
EV = OUT / "evidence"
fig2 = plt.figure(figsize=(8.27, 11.69)); fig2.patch.set_facecolor("white")
a2 = fig2.add_axes([0, 0, 1, 1]); a2.set_xlim(0, 100); a2.set_ylim(0, 141.4); a2.axis("off")
a2.add_patch(plt.Rectangle((0, 132), 100, 9.4, fc=G))
fp = BOLD.copy() if BOLD else font_manager.FontProperties(); fp.set_size(17)
a2.text(5, 139, "ภาพหน้าจอจริง: หน้าตาแดชบอร์ด", color="white", fontproperties=fp, va="top")
shots = [("dashboard_login_screenshot.jpg", "1. หน้าเข้าสู่ระบบ",
          """กรอกชื่อผู้ใช้และรหัสผ่าน
แล้วกด "เข้าสู่ระบบ"

ปุ่มรูปตาท้ายช่องรหัสผ่าน
= แสดง/ซ่อนรหัสที่พิมพ์
ช่วยตรวจว่าพิมพ์ถูกก่อนกด

บัญชีทดสอบอยู่ใน Quick Guide""", 91),
         ("dashboard_overview_screenshot.jpg", "2. หน้าภาพรวม",
          """แถวบน: เมนู 9 หน้า + ตัวกรอง
สาขา · ทำเล · วันที่ · ประเภท · ช่องทาง

ตัวเลขหลัก 7 ตัว
การ์ดคำตอบ 5 ข้อ (คลิกดูรายละเอียด)
กราฟยอดขายรายเดือน/รายสาขา

ปุ่มขวาบน: PDF · ออก · โหมดมืด""", 49),
         ("dashboard_q1_screenshot.jpg", "3. หน้ารายละเอียด (ตัวอย่าง ข้อ 1)",
          """กล่องสรุป What / So What / Now What
คำนวณใหม่ตามตัวกรองทุกครั้ง

ชี้ที่แท่งหรือจุดในกราฟ
เพื่อดูตัวเลขจริง

ตารางท้ายหน้า: คลิกหัวคอลัมน์
เพื่อเรียง · ปุ่ม CSV เพื่อส่งออก""", 7)]
for f, h, d, y in shots:
    im = mpimg.imread(EV / f); w = 50; hh = w * im.shape[0] / im.shape[1] * (8.27 / 11.69) * (141.4 / 100)
    ax_im = fig2.add_axes([46 / 100, y / 141.4, w / 100, hh / 141.4]); ax_im.imshow(im); ax_im.axis("off")
    a2.add_patch(FancyBboxPatch((45.4, y - 0.6), w + 1.2, hh + 1.2, boxstyle="round,pad=0,rounding_size=1", fc="none", ec="#D8D2C4", lw=1))
    hp = BOLD.copy() if BOLD else font_manager.FontProperties(); hp.set_size(12.5)
    a2.text(5, y + hh, h, color=G, fontproperties=hp, va="top")
    a2.text(5, y + hh - 5, d, fontsize=9, color=INK, va="top", linespacing=1.55)
with PdfPages(OUT / "User_Manual_Infographic.pdf") as pdf:
    pdf.savefig(fig); pdf.savefig(fig2)
print("ok")
