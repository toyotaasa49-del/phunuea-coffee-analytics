# -*- coding: utf-8 -*-
"""ภารกิจที่ 5 : สร้างสไลด์นำเสนอ -> 04_Presentation/PhuNuea_Presentation.pptx (python-pptx)"""
import json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

ROOT = Path(__file__).resolve().parents[1]; RES = ROOT / "03_Results"; EDA = ROOT / "02_Method" / "eda"
OUT = ROOT / "04_Presentation"; OUT.mkdir(exist_ok=True)
R = json.loads((RES / "results.json").read_text(encoding="utf-8"))
K = R["kpi"]
FONT = "Leelawadee UI"
GREEN, ORANGE, BROWN, INK, MUTED, SOFT = (RGBColor(0x2F, 0x6B, 0x4F), RGBColor(0xC8, 0x87, 0x3A), RGBColor(0x7A, 0x4E, 0x2D),
                                          RGBColor(0x1F, 0x2A, 0x24), RGBColor(0x5F, 0x6B, 0x64), RGBColor(0xE8, 0xF0, 0xEA))
f0 = lambda v: f"{v:,.0f}"; f1 = lambda v: f"{v:,.1f}"; f2 = lambda v: f"{v:,.2f}"
SRC = "ที่มา: Sales_cleaned.csv v1.0 · ช่วงข้อมูล 1 ธ.ค. 2568 – 30 พ.ย. 2569 (365 วัน) · กำไร = กำไรขั้นต้น"


from pptx.oxml.ns import qn
def setfont(r):
    r.font.name = FONT
    rPr = r._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set("typeface", FONT)

prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BL = prs.slide_layouts[6]
W, H = prs.slide_width, prs.slide_height

def tb(sl, x, y, w, h, text, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = sl.shapes.add_textbox(x, y, w, h); tf = box.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = align
        segs = ln if isinstance(ln, list) else [(ln, bold, color)]
        for t, b, c in segs:
            r = p.add_run(); r.text = t; r.font.size = Pt(size); r.font.bold = b; r.font.color.rgb = c; setfont(r)
        p.space_after = Pt(6)
    return box

def rect(sl, x, y, w, h, fill, line=None):
    s = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h); s.fill.solid(); s.fill.fore_color.rgb = fill
    if line is None: s.line.fill.background()
    s.shadow.inherit = False; return s

n_slide = [0]
def base(title, section=None, src=True):
    sl = prs.slides.add_slide(BL); n_slide[0] += 1
    rect(sl, 0, 0, W, Inches(0.12), GREEN)
    if section: tb(sl, Inches(0.5), Inches(0.22), Inches(8), Inches(0.35), section, 12, True, ORANGE)
    tb(sl, Inches(0.5), Inches(0.5), Inches(12.3), Inches(0.9), title, 22 if len(title) < 75 else 20, True, INK)
    if src: tb(sl, Inches(0.5), Inches(7.05), Inches(11), Inches(0.3), SRC, 9, False, MUTED)
    tb(sl, Inches(12.2), Inches(7.05), Inches(0.8), Inches(0.3), str(n_slide[0]), 9, False, MUTED, PP_ALIGN.RIGHT)
    return sl

def bullets(sl, x, y, w, h, items, size=15):
    lines = []
    for it in items:
        if isinstance(it, tuple):  # (label, text)
            lines.append([(it[0] + " ", True, GREEN), (it[1], False, INK)])
        else: lines.append([("• ", True, GREEN), (it, False, INK)])
    return tb(sl, x, y, w, h, lines, size)

def img(sl, path, x, y, w=None, h=None):
    return sl.shapes.add_picture(str(path), x, y, width=w, height=h)

def table(sl, x, y, w, rows, colw=None, size=11, header_fill=GREEN):
    t = sl.shapes.add_table(len(rows), len(rows[0]), x, y, w, Inches(0.3) * len(rows)).table
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j); c.text = str(v)
            for p in c.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if j == 0 or isinstance(v, str) and not v.replace(",", "").replace(".", "").replace("%", "").replace("-", "").replace("+", "").isdigit() else PP_ALIGN.RIGHT
                for rr in p.runs: rr.font.size = Pt(size); setfont(rr); rr.font.bold = i == 0; rr.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else INK
            c.fill.solid(); c.fill.fore_color.rgb = header_fill if i == 0 else (SOFT if i % 2 == 0 else RGBColor(255, 255, 255))
            c.margin_left = c.margin_right = Inches(0.06); c.margin_top = c.margin_bottom = Inches(0.03)
    if colw:
        for j, cw in enumerate(colw): t.columns[j].width = Inches(cw)
    return t

def callout(sl, x, y, w, h, what, so, now):
    rect(sl, x, y, w, h, SOFT)
    tb(sl, x + Inches(0.15), y + Inches(0.1), w - Inches(0.3), h - Inches(0.2),
       [[("What → ", True, GREEN), (what, False, INK)], [("So What → ", True, ORANGE), (so, False, INK)],
        [("Now What → ", True, BROWN), (now, False, INK)]], 13)

# ---------------------------------------------------------------- 1 title
sl = prs.slides.add_slide(BL); n_slide[0] += 1
rect(sl, 0, 0, W, H, GREEN)
tb(sl, Inches(0.8), Inches(1.6), Inches(11.5), Inches(1.2), "ร้านกาแฟภูเหนือ: ข้อมูล 1 ปีบอกอะไรผู้บริหาร", 40, True, RGBColor(255, 255, 255))
tb(sl, Inches(0.8), Inches(2.8), Inches(11.5), Inches(1.5),
   ["การวิเคราะห์ผลประกอบการ สินค้า วันหยุด โปรโมชั่น และคุณภาพบริการ 6 สาขา",
    "ข้อมูล 1 ธ.ค. 2568 – 30 พ.ย. 2569 (365 วัน) · ชุดข้อมูล v1.0 · 18,000 รายการขาย"], 20, False, RGBColor(0xE8, 0xF0, 0xEA))
tb(sl, Inches(0.8), Inches(5.6), Inches(11.5), Inches(0.8),
   "การแข่งขันทักษะวิชาชีพ ระดับภาคเหนือ ครั้งที่ 38 · ทักษะการวิเคราะห์ข้อมูล (Data Analytics) ระดับ ปวช. ประเภททีม", 14, False, RGBColor(255, 255, 255))

# ---------------------------------------------------------------- 2 problem / goal
sl = base("ผู้บริหารต้องตัดสินใจ 5 เรื่อง โดยใช้หลักฐานจากข้อมูล", "PROBLEM / GOAL")
qs = [("1", "ผลประกอบการ", "สาขาไหนขายดี กำไรดี อัตรากำไรเท่าไร"), ("2", "วางแผนสินค้า", "เมนูยอดนิยม เมนูสร้างกำไร มัทฉะ vs มอคค่า"),
      ("3", "วันหยุดประจำสัปดาห์", "หยุดพร้อมกัน หรือแยกตามสาขา"), ("4", "ทบทวนโปรโมชั่น", "โปรไหนคุ้ม เหมาะกับทำเลใด"),
      ("5", "คุณภาพบริการ", "รอเกิน 10 นาที กับความพึงพอใจ")]
for i, (n, t, d) in enumerate(qs):
    x = Inches(0.5 + i * 2.5)
    rect(sl, x, Inches(1.7), Inches(2.3), Inches(3.2), SOFT)
    tb(sl, x + Inches(0.15), Inches(1.8), Inches(2), Inches(0.8), n, 36, True, ORANGE)
    tb(sl, x + Inches(0.15), Inches(2.6), Inches(2), Inches(0.6), t, 17, True, GREEN)
    tb(sl, x + Inches(0.15), Inches(3.3), Inches(2), Inches(1.5), d, 13)
bullets(sl, Inches(0.5), Inches(5.2), Inches(12.3), Inches(1.6),
        [("เป้าหมาย:", "ตรวจสอบและทำความสะอาดข้อมูล → วิเคราะห์ตามสูตรในคู่มือ → แดชบอร์ดที่กรองได้ → ข้อเสนอพร้อมผู้รับผิดชอบ"),
         ("ขอบเขต:", "ข้อมูลสังเคราะห์ 6 สาขา 25 เมนู; กำไรในงานนี้คือกำไรขั้นต้น (ยังไม่หักค่าเช่า ค่าแรง ค่าน้ำไฟ)")], 15)

# ---------------------------------------------------------------- 3 method
sl = base("วิธีทำงาน: ทำซ้ำได้ด้วยสคริปต์ 6 ขั้น (run_all.ps1) และตรวจตัวเลขก่อน–หลังทุกขั้น", "METHOD")
steps = [("01_clean.py", "ตรวจโครงสร้าง คีย์ ค่าว่าง ข้อมูลซ้ำ\nทำความสะอาด 14 ประเด็น\nสร้างตัวแปร + flag"),
         ("02_analysis.py", "EDA: สถิติ การกระจาย\nแนวโน้ม สหสัมพันธ์ Outlier\nตอบคำถาม 5 ข้อ"),
         ("03_build_dashboard.py", "HTML ไฟล์เดียว ออฟไลน์\nตัวกรอง ค้นหา เรียง\nส่งออก CSV / PDF"),
         ("04_data_dictionary.py", "Data Dictionary 40 ฟิลด์\nรวมหลักฐานเป็น Excel"),
         ("05_slides.py", "สไลด์ชุดนี้\nดึงตัวเลขจาก results.json"),
         ("06_user_manual.py", "คู่มือ Infographic\n1 หน้า (PNG/PDF)")]
for i, (n, d) in enumerate(steps):
    x = Inches(0.5 + i * 2.08)
    rect(sl, x, Inches(1.7), Inches(1.95), Inches(0.6), GREEN)
    tb(sl, x, Inches(1.75), Inches(1.95), Inches(0.5), n, 11, True, RGBColor(255, 255, 255), PP_ALIGN.CENTER)
    tb(sl, x + Inches(0.05), Inches(2.4), Inches(1.9), Inches(1.6), d.split("\n"), 11)
bullets(sl, Inches(0.5), Inches(4.3), Inches(12.3), Inches(2.6), [
    ("สูตร (ตามคู่มือ):", "ยอดขายสุทธิ = Qty×ราคา×(1−ส่วนลด) · ต้นทุน = Qty×ต้นทุน/หน่วย · กำไรขั้นต้น = สุทธิ−ต้นทุน · อัตรากำไร = Σกำไร ÷ Σยอดขายสุทธิ"),
    ("ค่าเฉลี่ยต่อวัน:", "หารด้วยจำนวนวันตามปฏิทิน (365 วัน); เปรียบเทียบวันในสัปดาห์หารด้วยจำนวนวันนั้นจริง (จันทร์ 53 วัน วันอื่น 52 วัน)"),
    ("ใช้ข้อมูลให้เหมาะกับตัวชี้วัด:", "การเงินใช้ 17,970 แถวที่ราคา/จำนวนถูกต้อง · รายสาขาตัดแถวไม่ระบุสาขา · เวลารอใช้ 17,898 แถว · ความพึงพอใจใช้ 17,268 แถวที่ประเมิน"),
    ("เครื่องมือ:", "Python 3.13 + pandas 3.1, matplotlib 3.11, python-pptx · AI ช่วยแนะนำโค้ด ทีมตรวจทานตัวเลขซ้ำด้วยการ reconcile")], 14)

# ---------------------------------------------------------------- 4 data quality
sl = base("พบปัญหาคุณภาพข้อมูล 14 ประเด็น: แก้ได้ทั้งหมดโดยไม่คาดเดาค่า", "METHOD · DATA PREPARATION")
rows = [["ปัญหา", "แถว", "การจัดการ"],
        ["แถวซ้ำทุกฟิลด์ (SaleID ซ้ำ)", "36", "ลบ เก็บแถวแรก"],
        ["SaleDate รูปแบบ dd/mm/yyyy", "60", "แปลงเป็น yyyy-mm-dd"],
        ["BranchID ว่าง", "12", "UNKNOWN + ไม่ใช้ในรายสาขา"],
        ["ProductID = P999 (ไม่มีใน Products)", "18", "flag; ไม่ใช้ในการเงิน"],
        ["Quantity มีคำ 'แก้ว/ชิ้น' / ค่า 0, -1", "30 / 12", "ตัดหน่วย / flag ไม่ใช้"],
        ["DiscountRate เป็น % / ไม่ตรง Promotion", "30 / 36", "แปลงทศนิยม / ใช้ Promotion เป็นหลัก"],
        ["SalesChannel Walk-in, Pre-order, ช่องว่าง", "60", "ปรับเป็น หน้าร้าน/สั่งล่วงหน้า"],
        ["PaymentMethod ว่าง", "54", "'ไม่ระบุ'"],
        ["WaitingTime ว่าง / 999, -5", "90 / 12", "คงว่าง / แปลงเป็นว่าง"],
        ["Satisfaction ว่าง / 0, 6", "720 / 12", "ว่าง = ไม่ได้ประเมิน / แปลงเป็นว่าง"]]
table(sl, Inches(0.5), Inches(1.5), Inches(7.6), rows, [3.6, 1.0, 3.0], 11)
rec = [["Reconciliation", "ก่อน", "หลัง", "ผลต่าง"], ["จำนวนแถว", "18,036", "18,000", "−36"],
       ["แถวใช้คำนวณการเงิน", "18,036", "17,970", "−66"], ["ยอดขายสุทธิ (บาท)", "1,856,605", "1,853,800", "−2,806"],
       ["ต้นทุนสินค้า (บาท)", "793,435", "792,089", "−1,346"], ["เวลารอเฉลี่ย (นาที)", "7.79", "7.46", "−0.33"]]
table(sl, Inches(8.4), Inches(1.5), Inches(4.5), rec, [1.9, 0.9, 0.9, 0.8], 11, BROWN)
bullets(sl, Inches(8.4), Inches(3.6), Inches(4.5), Inches(3), [
    "Key link rate ก่อน: BranchID 99.93%, ProductID 99.90% → แถวไม่เชื่อมถูก flag แยก ไม่ทิ้ง",
    "ตรวจกฎธุรกิจผ่าน 100%: วันโปรพิเศษ, เดือนโปรฤดูกาล, เวลา 07:00–17:59",
    "ตรวจ Σยอดรายสาขา = ยอดรวม และ Gross−Discount = Net (assert ในโค้ด)"], 12)

# ---------------------------------------------------------------- 4b before/after evidence
import pandas as _pd
fkc = _pd.read_csv(ROOT / "02_Method" / "fk_check_before_after.csv", encoding="utf-8-sig")
sl = base("ก่อน–หลังทำความสะอาด: ค่าผิดโดเมนเหลือ 0 ในชุดที่ใช้คำนวณ, FK ตรง 100%", "METHOD · BEFORE / AFTER")
img(sl, ROOT / "02_Method" / "1_2_before_after.png", Inches(0.4), Inches(1.4), w=Inches(12.5))
rows = [["ชุดข้อมูล", "แถว", "BranchID ตรง %", "ProductID ตรง %", "SaleID ซ้ำ %"]] + [
    [r.stage, f"{r.rows:,}", f"{r.branch_fk_match_pct:.2f}", f"{r.product_fk_match_pct:.2f}", f"{r.saleid_dup_pct:.2f}"] for r in fkc.itertuples()]
table(sl, Inches(0.5), Inches(5.35), Inches(8.2), rows, [3.8, 0.9, 1.2, 1.2, 1.1], 10)
bullets(sl, Inches(8.9), Inches(5.3), Inches(4.1), Inches(1.7), [
    "แถวที่ยังผิด (BranchID 12, P999 18, qty≤0 12) คงไว้แต่ติด flag ไม่เข้าการคำนวณ",
    "WaitingTime SD 18.58 → 4.09 หลังตัด 999/−5"], 11)

# ---------------------------------------------------------------- 5 EDA distributions
sl = base("EDA: ลูกค้าส่วนใหญ่ซื้อ 1–2 หน่วย และรอเฉลี่ย 7.5 นาที แต่หางขวายาว", "EDA")
img(sl, EDA / "2_2_distributions.png", Inches(0.4), Inches(1.4), h=Inches(5.5))
d = {r["variable"]: r for r in R["desc"]}
rows = [["ตัวแปร", "Mean", "Median", "SD", "IQR", "Min–Max"]] + [
    [k, f2(d[k]["mean"]), f2(d[k]["median"]), f2(d[k]["sd"]), f2(d[k]["iqr"]), f"{d[k]['min']:g}–{d[k]['max']:g}"]
    for k in ["Quantity", "WaitingTime", "SatisfactionScore", "NetSales"]]
table(sl, Inches(9.1), Inches(1.5), Inches(3.9), rows, [1.25, 0.55, 0.55, 0.5, 0.45, 0.6], 9)
bullets(sl, Inches(9.1), Inches(3.4), Inches(3.9), Inches(3.5), [
    "Quantity เบ้ขวา (skew 2.6): 58% ซื้อ 1 หน่วย; IQR-outlier ≥4 หน่วย 5.4% — คงไว้เพราะอยู่ในโดเมน 1–15",
    "WaitingTime เกือบสมมาตร กลาง 7 นาที; >17.5 นาที (IQR) 2.5%",
    "ความพึงพอใจกระจุก 4–5 (mean 4.09)",
    "ค่าว่างไม่เกิดร่วมกันในแถวเดียว (co-missing = 0) → ลักษณะสุ่ม ไม่กระทบผลรวม"], 12)

# ---------------------------------------------------------------- 6 EDA trend & stratified
sl = base("EDA: ทำเลกำหนดวันขายดี — ท่องเที่ยวพีคเสาร์–อาทิตย์ ใกล้สถานศึกษาตก", "EDA")
img(sl, EDA / "2_3_stratified_location_dow.png", Inches(0.4), Inches(1.4), w=Inches(7.6))
img(sl, EDA / "2_3_monthly_trend.png", Inches(0.4), Inches(4.3), w=Inches(7.6))
bullets(sl, Inches(8.3), Inches(1.5), Inches(4.7), Inches(5.3), [
    ("แบ่งชั้น ทำเล×วัน:", "แหล่งท่องเที่ยวเสาร์ 1,209 บาท/วัน/สาขา vs พุธ 625 (≈2 เท่า); ใกล้สถานศึกษาอาทิตย์ 572 vs อังคาร 981"),
    ("แนวโน้มเวลา (rolling 7/30 วัน):", "พ.ย. สูงสุด 5,963 บาท/วัน · เม.ย.–พ.ค. ต่ำสุด ~4,440 (ปิดภาคเรียน)"),
    ("สหสัมพันธ์ (Spearman):", "เวลารอ–ความพึงพอใจ −0.44 (ลบปานกลาง) · จำนวนหน่วย–เวลารอ +0.16 (บวกอ่อน)"),
    ("ข้อจำกัด:", "ข้อมูลเพียง 12 เดือน แยกฤดูกาลกับแนวโน้มระยะยาวไม่ได้")], 13)
img(sl, EDA / "2_3_scatter_wait_satisfaction.png", Inches(8.3), Inches(4.25), h=Inches(2.75))

# ---------------------------------------------------------------- 7 Q1
q1 = R["q1"]; top, low = q1[0], q1[-1]; gm = sorted(q1, key=lambda r: -r["gm_pct"])
sl = base(f"ข้อ 1: เชียงใหม่ขายมากสุด แต่อัตรากำไรต่ำสุด {f2(gm[-1]['gm_pct'])}% · ชุมชนเมืองอัตรากำไรสูงสุด", "FINDINGS · Q1")
img(sl, RES / "Q1_branch.png", Inches(0.4), Inches(1.4), w=Inches(8.4))
rows = [["สาขา", "ยอดขายสุทธิ", "กำไรขั้นต้น", "อัตรากำไร"]] + [[r["BranchName"].replace("สาขา", ""), f0(r["net"]), f0(r["gp"]), f"{f2(r['gm_pct'])}%"] for r in q1]
rows.append(["รวมร้าน*", f0(K["net"]), f0(K["gp"]), f"{f2(K['gm_pct'])}%"])
table(sl, Inches(9.0), Inches(1.5), Inches(4.0), rows, [1.1, 1.1, 1.0, 0.8], 10)
tb(sl, Inches(9.0), Inches(4.2), Inches(4), Inches(0.4), "*รวมร้านนับ 12 รายการไม่ระบุสาขาด้วย", 9, False, MUTED)
callout(sl, Inches(0.5), Inches(4.75), Inches(12.4), Inches(2.2),
        f"ยอดขายสุทธิรวม {f0(K['net'])} บาท กำไรขั้นต้น {f0(K['gp'])} บาท ({f2(K['gm_pct'])}%). เชียงใหม่ {f0(top['net'])} บาท ({f1(top['share_net_pct'])}%) · ลำปางต่ำสุด {f0(low['net'])} บาท",
        "แพร่/กำแพงเพชร (ชุมชนเมือง) อัตรากำไร 58.6% สูงสุด; สาขาใกล้สถานศึกษา 55–56% เพราะส่วนลดนักเรียน 37% ของรายการ และขายมัทฉะ (อัตรากำไร ~46%) มาก",
        "ผู้จัดการเขต: ตั้งเป้าอัตรากำไรรายสาขา ≥57% · เชียงใหม่/ลำปางทบทวนเงื่อนไขส่วนลดนักเรียน (เช่น ใช้กับเมนูกำไรสูง) · ลำปางเพิ่มยอดวันธรรมดา")

# ---------------------------------------------------------------- 8 Q2 menu
q2 = R["q2"]; pop = sorted(q2, key=lambda r: -r["units"])
sl = base("ข้อ 2: เอสเปรสโซเย็นเป็นเมนูดาว (กำไรสูงสุด) · อเมริกาโนเย็นขายมากสุด", "FINDINGS · Q2")
img(sl, RES / "Q2_top_menu.png", Inches(0.4), Inches(1.4), w=Inches(8.6))
img(sl, RES / "Q2_menu_matrix.png", Inches(9.1), Inches(1.4), w=Inches(4.0))
bul = {r["ProductName"]: r for r in q2}
callout(sl, Inches(0.5), Inches(4.8), Inches(12.4), Inches(2.15),
        f"ยอดนิยม: อเมริกาโนเย็น {f0(bul['อเมริกาโนเย็น']['units'])} แก้ว, เอสเปรสโซเย็น {f0(bul['เอสเปรสโซเย็น']['units'])} แก้ว · กำไรสูงสุด: เอสเปรสโซเย็น {f0(bul['เอสเปรสโซเย็น']['gp'])} บาท (14.4% ของกำไรรวม) · เครื่องดื่ม {f0(K['drinks_units'])} แก้ว เบเกอรี {f0(K['bakery_units'])} ชิ้น",
        f"มัทฉะลาเต้เย็นยอดขายสุทธิสูงสุด ({f0(bul['มัทฉะลาเต้เย็น']['net'])} บาท) แต่อัตรากำไรเพียง {f1(bul['มัทฉะลาเต้เย็น']['gm_pct'])}% · เบเกอรีและเมนูร้อนหลายตัวอยู่กลุ่ม Dog (ขายน้อย กำไรต่ำ)",
        "ฝ่ายจัดซื้อ/เมนู: ดันเอสเปรสโซเย็น ลาเต้เย็น คาปูชิโนเย็นเป็นเมนูแนะนำ · ทำชุดคู่เบเกอรี+กาแฟ · ทบทวนเมนูกลุ่ม Dog ที่ขาย <350 หน่วย/ปี (เช่น คุกกี้ โกโก้ร้อน)")

# ---------------------------------------------------------------- 9 Q2 matcha
mm = R["q2_mm"]; ma, mo = "มัทฉะ (P010+P011)", "มอคค่า (P005)"
sl = base(f"ข้อ 2: มัทฉะโตต่อเนื่อง +{f0(mm['growth_pct'][ma])}% (ยอดเฉลี่ย/วัน ครึ่งปีหลัง vs ครึ่งแรก) มอคค่า +{f0(mm['growth_pct'][mo])}%", "FINDINGS · Q2")
img(sl, RES / "Q2_matcha_vs_mocha.png", Inches(0.4), Inches(1.4), w=Inches(8.6))
rows = [["ตัวชี้วัด", "มัทฉะลาเต้", "มอคค่าเย็น"],
        ["แก้ว ธ.ค. 68", f0(mm["first_month"][ma]), f0(mm["first_month"][mo])],
        ["แก้ว พ.ย. 69", f0(mm["last_month"][ma]), f0(mm["last_month"][mo])],
        ["แก้ว ครึ่งแรก → ครึ่งหลัง", f"{f0(mm['h1'][ma])} → {f0(mm['h2'][ma])}", f"{f0(mm['h1'][mo])} → {f0(mm['h2'][mo])}"],
        ["ความชัน (แก้ว/วัน ต่อเดือน)", f"+{f2(mm['slope_units_per_day_per_month'][ma])}", f"+{f2(mm['slope_units_per_day_per_month'][mo])}"],
        ["อัตราส่วน มัทฉะ:มอคค่า", f"{f1(mm['ratio_first'])}× → {f1(mm['ratio_last'])}×", ""],
        ["กำไรขั้นต้นทั้งปี (บาท)", f0(mm["gp"][ma]), f0(mm["gp"][mo])]]
table(sl, Inches(9.2), Inches(1.5), Inches(3.8), rows, [1.6, 1.2, 1.0], 10)
callout(sl, Inches(0.5), Inches(4.85), Inches(12.4), Inches(2.1),
        "มัทฉะเพิ่มจาก ~7 แก้ว/วัน (ธ.ค.) เป็น ~14.5 แก้ว/วัน (พ.ย.) เป็นแนวโน้มขาขึ้นชัด; มอคค่าลดช่วง ก.พ.–พ.ค. แล้วฟื้นกลับใกล้ระดับเดิม (ทรงตัว)",
        "มัทฉะกลายเป็นเมนูหลัก แต่ต้นทุน 48 บาท/แก้ว (อัตรากำไร 46%) — ยิ่งขายมาก อัตรากำไรรวมยิ่งถูกดึงลง",
        "ฝ่ายจัดซื้อ: วางแผนสต็อกผงมัทฉะเพิ่ม ~50% และเจรจาราคา/สัญญาระยะยาว · ฝ่ายเมนู: ทดลองขนาดแก้ว/ราคาใหม่ · มอคค่า: คงเมนู ไม่เพิ่มสต็อก")

# ---------------------------------------------------------------- 10 Q3
q3 = R["q3"]; bb = q3["by_branch"]
sl = base(f"ข้อ 3: หยุดพร้อมกัน = วัน{q3['same_day']} · หยุดแยกสาขาดีกว่า ~{f0(q3['saving_per_year'])} บาท/ปี", "FINDINGS · Q3")
img(sl, RES / "Q3_holiday.png", Inches(1.2), Inches(1.3), h=Inches(3.55))
rows = [["สาขา", "ทำเล", "วันหยุดที่เสนอ", "กำไร/วัน (บาท)", "วันรอง", "ห่าง %"]] + [
    [r["BranchName"].replace("สาขา", ""), r["LocationType"], r["holiday_by_gp"], f0(r["gp_per_day_on_holiday"]), r["second_lowest"], f1(r["gap_to_second_pct"])] for r in bb]
table(sl, Inches(0.5), Inches(5.0), Inches(6.6), rows, [1.1, 1.4, 1.2, 1.1, 1.0, 0.8], 9)
tb(sl, Inches(7.4), Inches(4.95), Inches(5.6), Inches(2.1), [
    [("What → ", True, GREEN), (f"ทุกสาขารวม วันพุธกำไรต่ำสุด 2,704 บาท/วัน (ต่ำกว่าเฉลี่ย 7%) · หยุดพร้อมกันเสีย {f0(q3['same_day_gp_loss_per_week'])} บาท/สัปดาห์ vs แยกสาขา {f0(q3['separate_gp_loss_per_week'])}", False, INK)],
    [("So What → ", True, ORANGE), ("วันพุธเป็นวันขายดีของเชียงใหม่ (672) แต่วันอาทิตย์ต่ำสุด (385) · ลำปางเสาร์/อาทิตย์ต่างกัน 0.3% เลือกได้ทั้งสองวัน", False, INK)],
    [("Now What → ", True, BROWN), ("ผู้จัดการสาขา: ใช้วันหยุดแยกตามตาราง; ถ้าบริหารรวมต้องวันเดียว ใช้วันพุธ · ข้อจำกัด: สมมติลูกค้าไม่ย้ายไปซื้อวันอื่น", False, INK)]], 12)

# ---------------------------------------------------------------- 11 Q4
q4 = {r["Promotion"]: r for r in R["q4"]["promo"]}; lift = {r["day_type"]: r for r in R["q4"]["lift"]}
sl = base("ข้อ 4: โปรวันพิเศษเพิ่มจำนวนขาย +7% แต่กำไรต่อวันลดลง −8% — ไม่คุ้ม", "FINDINGS · Q4")
img(sl, RES / "Q4_promotion.png", Inches(0.9), Inches(1.35), h=Inches(3.5))
rows = [["โปรโมชั่น", "รายการ", "หน่วย/รายการ", "ยอดขายสุทธิ", "ส่วนลด", "กำไรขั้นต้น", "อัตรากำไร"]] + [
    [k, f0(q4[k]["lines"]), f2(q4[k]["qty_per_line"]), f0(q4[k]["net"]), f0(q4[k]["discount"]), f0(q4[k]["gp"]), f"{f1(q4[k]['gm_pct'])}%"]
    for k in ["ราคาปกติ", "ส่วนลดนักเรียนและนักศึกษา", "โปรโมชั่นวันพิเศษ", "โปรโมชั่นตามฤดูกาล"]]
table(sl, Inches(0.5), Inches(5.0), Inches(7.4), rows, [2.1, 0.8, 0.9, 1.0, 0.8, 1.0, 0.8], 9)
tb(sl, Inches(8.1), Inches(5.0), Inches(4.9), Inches(2), [
    [("What → ", True, GREEN), (f"ส่วนลดรวม {f0(K['discount'])} บาท · รายการโปรซื้อ 1.70–1.74 หน่วย vs ปกติ 1.63", False, INK)],
    [("So What → ", True, ORANGE), (f"วันพิเศษ: หน่วย/วัน +{f0(lift['วันพิเศษ (นอกฤดูกาล)']['units_per_day_lift_pct'])}% แต่กำไร/วัน {f0(lift['วันพิเศษ (นอกฤดูกาล)']['gp_per_day_lift_pct'])}% · วันพิเศษซ้อนเดือนฤดูกาล กำไร/วัน {f0(lift['วันพิเศษในเดือนฤดูกาล']['gp_per_day_lift_pct'])}%", False, INK)]], 12)

# ---------------------------------------------------------------- 12 Q4 location
ll = {(r["LocationType"], r["day_type"]): r for r in R["q4"]["lift_loc"]}; st = R["q4"]["student_share_by_loc"]
sl = base("ข้อ 4: โปรฤดูกาลเหมาะแหล่งท่องเที่ยว (+22% กำไร/วัน) · ส่วนลดนักเรียนเหมาะใกล้สถานศึกษา", "FINDINGS · Q4")
img(sl, RES / "Q4_promo_lift_location.png", Inches(0.4), Inches(1.4), w=Inches(7.6))
rows = [["ทำเล", "โปรที่เหมาะ", "ควรทบทวน"],
        ["ย่านชุมชนเมือง", "ราคาปกติ (อัตรากำไร 60.2%)", f"วันพิเศษ (กำไร/วัน {f0(ll[('ย่านชุมชนเมือง','วันพิเศษ (นอกฤดูกาล)')]['gp'])}%)"],
        ["แหล่งท่องเที่ยว", f"ฤดูกาล (+{f0(ll[('แหล่งท่องเที่ยว','เดือนฤดูกาล (วันปกติ)')]['gp'])}% กำไร/วัน)", f"วันพิเศษ ({f0(ll[('แหล่งท่องเที่ยว','วันพิเศษ (นอกฤดูกาล)')]['gp'])}%)"],
        ["ใกล้สถานศึกษา", f"ส่วนลดนักเรียน ({f0(st['ใกล้สถานศึกษา'])}% ของรายการ)", f"ฤดูกาล ({f0(ll[('ใกล้สถานศึกษา','เดือนฤดูกาล (วันปกติ)')]['gp'])}% ตรงช่วงปิดเทอม)"]]
table(sl, Inches(8.2), Inches(1.5), Inches(4.8), rows, [1.4, 1.8, 1.6], 10)
callout(sl, Inches(0.5), Inches(4.75), Inches(12.4), Inches(2.2),
        "เดือนฤดูกาล (ธ.ค. ม.ค. เม.ย. พ.ค. พ.ย.) แหล่งท่องเที่ยวขายเพิ่ม +35% หน่วย/วัน แม้ลด 20%; สาขาใกล้สถานศึกษาลดลง −16% กำไร/วัน; ส่วนลดนักเรียนที่ทำเลอื่นมีเพียง 4–5% ของรายการ",
        "ประสิทธิผลของโปรขึ้นกับทำเล ไม่ควรใช้โปรเดียวกันทุกสาขา; ข้อจำกัด: เดือนฤดูกาลซ้อนกับฤดูท่องเที่ยว/ปิดเทอม จึงเป็นความสัมพันธ์ ไม่ใช่เหตุและผล",
        "ฝ่ายการตลาด: ① ยกเลิกโปรวันพิเศษ 15% → เปลี่ยนเป็น 'ซื้อ 2 แก้วลด' หรือของแถมเบเกอรี ② โปรฤดูกาลเฉพาะน่าน/เชียงราย ③ ใกล้สถานศึกษา: คงส่วนลดนักเรียน งดโปรฤดูกาลช่วงปิดเทอม · ทดลอง A/B 1 ไตรมาส")

# ---------------------------------------------------------------- 13 Q5
q5 = R["q5"]
sl = base(f"ข้อ 5: รอเกิน 10 นาที {f1(q5['over10_pct'])}% — คะแนนพึงพอใจลด {f2(q5['sat_le10'])} → {f2(q5['sat_gt10'])}", "FINDINGS · Q5")
img(sl, RES / "Q5_service.png", Inches(0.4), Inches(1.4), w=Inches(8.4))
img(sl, RES / "Q5_branch_period.png", Inches(8.9), Inches(1.4), w=Inches(4.2))
bullets(sl, Inches(8.9), Inches(3.5), Inches(4.2), Inches(1.3), [
    "หน้าร้าน 21.2% vs สั่งล่วงหน้า 8.3%", "ซื้อ 1 หน่วย 15% → 4–5 หน่วย 35%", "กลางวัน–บ่าย ~20% (คอขวด)"], 12)
callout(sl, Inches(0.5), Inches(4.85), Inches(12.4), Inches(2.1),
        f"รอเกิน 10 นาที {f0(q5['over10_n'])} รายการ; เชียงใหม่ 22.5% เชียงราย 20.7% สูงสุด · Spearman ρ = {f2(q5['spearman'])}, Pearson r = {f2(q5['pearson'])} (ลบระดับปานกลาง, n = {f0(q5['rated_n'])})",
        f"รอ >10 นาที สัดส่วนคะแนน ≤2 เพิ่มจาก {f1(q5['low_le10'])}% เป็น {f1(q5['low_gt10'])}% · รอ 21–30 นาที คะแนนเฉลี่ยเหลือ 2.33",
        "ผู้จัดการสาขาเชียงใหม่/เชียงราย: เพิ่มบาริสต้า 1 คน 11:00–16:59 · ฝ่ายการตลาด: ดันสั่งล่วงหน้าผ่าน QR · ตั้ง KPI รอ>10 นาที <10% และติดตามรายสัปดาห์จากแดชบอร์ด")

# ---------------------------------------------------------------- 14 recommendations
sl = base("ข้อเสนอแนะ: 7 การกระทำ พร้อมผู้รับผิดชอบและตัวชี้วัด", "RECOMMENDATIONS")
rows = [["#", "การกระทำ", "ผู้รับผิดชอบ", "ตัวชี้วัด / เป้าหมาย", "เวลา"],
        ["1", "ปรับวันหยุดแยกตามสาขา (หรือวันพุธถ้าต้องวันเดียว)", "ผู้จัดการเขต + ผู้จัดการสาขา", "กำไรที่เสียจากวันหยุด ≤ 2,250 บาท/สัปดาห์", "เดือนที่ 1"],
        ["2", "ยกเลิกโปรวันพิเศษ 15% → โปรซื้อคู่/ของแถม", "ฝ่ายการตลาด", "กำไร/วันวันที่ 5,10,...,30 ≥ วันปกติ", "เดือนที่ 1–3"],
        ["3", "โปรฤดูกาลเฉพาะแหล่งท่องเที่ยว; งดช่วงปิดเทอมที่ใกล้สถานศึกษา", "ฝ่ายการตลาด", "อัตรากำไรสาขาใกล้สถานศึกษา ≥ 57%", "รอบฤดูกาลถัดไป"],
        ["4", "เพิ่มสต็อกและเจรจาต้นทุนมัทฉะ / ทดลองปรับราคา", "ฝ่ายจัดซื้อ", "อัตรากำไรมัทฉะ ≥ 50%, ไม่ขาดสต็อก", "ไตรมาส 1"],
        ["5", "ดันเมนูดาว (เอสเปรสโซ/ลาเต้/คาปูชิโนเย็น) + ชุดเบเกอรี", "ฝ่ายเมนู + หน้าร้าน", "สัดส่วนเมนูดาว +5 จุด", "ไตรมาส 1"],
        ["6", "เพิ่มบาริสต้า 11:00–16:59 เชียงใหม่/เชียงราย", "ผู้จัดการสาขา", "รอ >10 นาที < 10%", "เดือนที่ 1"],
        ["7", "ส่งเสริมสั่งล่วงหน้า (QR) + ติดตาม KPI ผ่านแดชบอร์ด", "ฝ่ายการตลาด + ทีมข้อมูล", "สัดส่วนสั่งล่วงหน้า 20% → 30%", "ต่อเนื่อง"]]
table(sl, Inches(0.5), Inches(1.5), Inches(12.3), rows, [0.4, 4.8, 2.4, 3.3, 1.4], 12)
tb(sl, Inches(0.5), Inches(5.6), Inches(12.3), Inches(1.2),
   "ลำดับความสำคัญ: เร็วและลงทุนน้อยก่อน (1, 2, 6) → ต้องทดลอง A/B (3, 5) → ต้องเจรจาภายนอก (4) · ทุกข้อวัดผลได้จากแดชบอร์ดชุดเดียวกัน", 14, False, MUTED)

# ---------------------------------------------------------------- 15 dashboard
sl = base("แดชบอร์ด: ตอบ 5 คำถามได้ภายใน 1–2 คลิก ทั้งออนไลน์และออฟไลน์", "DASHBOARD")
shot = ROOT / "03_Dashboard" / "dashboard_overview_screenshot.jpg"
if shot.exists():
    pic = img(sl, shot, Inches(0.5), Inches(1.35), h=Inches(4.6)); pic.line.color.rgb = RGBColor(0xC8, 0xC8, 0xC8)
    tb(sl, Inches(0.5), Inches(6.0), Inches(6), Inches(0.3), "ภาพหน้าภาพรวม (KPI + การ์ดคำตอบ 5 ข้อ) จากการเปิดใช้งานจริง", 10, False, MUTED)
bullets(sl, Inches(6.75), Inches(1.35), Inches(6.2), Inches(3.3), [
    ("ออนไลน์:", "toyotaasa49-del.github.io/phunuea-coffee-analytics (ไม่ต้องล็อกอิน)"),
    ("ออฟไลน์ (สำรอง):", "ดับเบิลคลิก 03_Dashboard/PhuNuea_Dashboard.html (Chrome/Edge) ไม่ต้องติดตั้ง"),
    ("นำทาง:", "ภาพรวม → การ์ดคำตอบ (1 คลิก) → หน้ารายละเอียด What/So What/Now What; breadcrumb + ลิงก์กลับภาพรวมทุกหน้า"),
    ("ตัวกรอง:", "สาขา ทำเล ช่วงวันที่ ประเภทสินค้า ช่องทาง + รีเซ็ต; ข้อความสรุปคำนวณใหม่ตามตัวกรอง"),
    ("ค้นหา/เรียง/ส่งออก:", "ค้นหาเมนู/รายการขาย, คลิกหัวตารางเรียง, CSV ทุกตาราง, PDF ผ่านปุ่มพิมพ์"),
    ("สถานะ:", "หน้าจอโหลด, ไม่มีข้อมูล, แจ้งวันที่ผิดพร้อมวิธีแก้; รองรับโหมดมืด")], 12)
rows = [["การทดสอบประสิทธิภาพ", "ผล"], ["DOMContentLoaded / คำนวณ+วาดครั้งแรก", "177 / 89 ms"], ["เปลี่ยนตัวกรอง median / p95 / max (n=40)", "27 / 52 / 109 ms"],
        ["ขนาดไฟล์ / แถวที่ฝัง", "660 KB / 18,000"]]
table(sl, Inches(6.75), Inches(4.75), Inches(6.2), rows, [4.2, 2.0], 11)
tb(sl, Inches(6.75), Inches(6.1), Inches(6.2), Inches(0.9),
   "วิธีทดสอบ: performance.now() ครอบการกรอง+คำนวณ+วาด; ปุ่ม ▶ สุ่มเปลี่ยนตัวกรอง 20 ครั้ง ×2 · หลักฐาน 03_Dashboard/evidence/performance_test.md · Windows 11 Pro, Chromium 156, 12 threads", 10, False, MUTED)

# ---------------------------------------------------------------- 16 limitations
sl = base("ข้อจำกัดและขั้นต่อไป", "LIMITATIONS")
bullets(sl, Inches(0.5), Inches(1.5), Inches(6), Inches(5.3), [
    "กำไรเป็นกำไรขั้นต้น ไม่รวมค่าเช่า ค่าแรง ค่าน้ำไฟ — การปิดวันหยุดอาจประหยัดค่าแรงเพิ่ม (ยังไม่ได้นับ)",
    "ไม่มี CustomerID/OrderID → นับลูกค้าหรือใบเสร็จไม่ได้ ใช้ 'รายการขาย' แทน",
    "โปรโมชั่นไม่มีกลุ่มควบคุม และซ้อนกับฤดูกาลท่องเที่ยว/ปิดเทอม → เป็นความสัมพันธ์ ไม่ใช่เหตุและผล",
    "ข้อมูล 12 เดือน แยกฤดูกาลกับแนวโน้มระยะยาวไม่ได้; ข้อมูลเป็นข้อมูลสังเคราะห์",
    "30 แถว (0.17%) ใช้คำนวณการเงินไม่ได้ (P999 18 + จำนวน 0/ติดลบ 12) และ 12 แถวไม่ระบุสาขา — ผลกระทบต่อยอดขายรวม < 0.2%"], 14)
bullets(sl, Inches(6.9), Inches(1.5), Inches(6), Inches(5.3), [
    ("ขั้นต่อไป 1:", "เก็บ OrderID และต้นทุนดำเนินงานรายสาขา เพื่อคำนวณกำไรสุทธิ"),
    ("ขั้นต่อไป 2:", "ทดลอง A/B โปรโมชั่นใหม่ 1 ไตรมาส (สลับสาขาทดลอง/ควบคุม)"),
    ("ขั้นต่อไป 3:", "เชื่อมแดชบอร์ดกับข้อมูลรายวันอัตโนมัติ และแจ้งเตือนเมื่อรอ >10 นาที เกินเป้า"),
    ("ขั้นต่อไป 4:", "ทบทวนผลหลังปรับวันหยุด 3 เดือน เทียบกับค่าประมาณในรายงานนี้")], 14)

# ---------------------------------------------------------------- 18 closing: เชื่อมกลับโจทย์ (เกณฑ์ 3.5.7.1.3)
sl = base("สรุป: ข้อมูล 1 ปีตอบ 5 คำถามของผู้บริหารได้ครบ พร้อมสิ่งที่ต้องทำต่อ", "SUMMARY")
rows = [["คำถามของผู้บริหาร", "คำตอบจากข้อมูล", "ทำอะไรต่อ"],
        ["1 สาขาไหนทำได้ดี?", "เชียงใหม่ยอดสูงสุด 402,759 บาท แต่อัตรากำไรต่ำสุด 55.35%", "คุมส่วนลด/ต้นทุนเชียงใหม่ ให้อัตรากำไร ≥ 57%"],
        ["2 ควรวางแผนเมนูอย่างไร?", "เอสเปรสโซเย็นกำไรสูงสุด · มัทฉะโต +54% แต่กำไรต่ำ ~46%", "สต็อกมัทฉะเพิ่ม + เจรจาต้นทุน"],
        ["3 หยุดวันไหน?", "หยุดพร้อมกัน = วันพุธ · แยกสาขาเสียกำไรน้อยกว่า ~25,032 บาท/ปี", "ใช้วันหยุดแยกตามสาขา"],
        ["4 โปรไหนคุ้ม?", "วันพิเศษ: ขาย +7% แต่กำไร/วัน −8% · ฤดูกาลคุ้มที่แหล่งท่องเที่ยว", "เปลี่ยนโปรวันพิเศษ · โปรฤดูกาลเฉพาะท่องเที่ยว"],
        ["5 รอนานกระทบไหม?", f"รอเกิน 10 นาที {f1(q5['over10_pct'])}% · คะแนน {f2(q5['sat_le10'])} → {f2(q5['sat_gt10'])}", "เพิ่มบาริสต้าช่วงเที่ยง–บ่าย · KPI รอ >10 นาที < 10%"]]
table(sl, Inches(0.5), Inches(1.5), Inches(12.3), rows, [2.6, 5.4, 4.3], 16)
bullets(sl, Inches(0.5), Inches(5.0), Inches(12.3), Inches(1.8), [
    ("ตรวจย้อนกลับได้:", "Sales_cleaned v1.0 → src/*.py → 03_Results → แดชบอร์ด ใช้ตัวเลขชุดเดียวกันทั้งหมด"),
    ("ลองใช้งานจริง:", "toyotaasa49-del.github.io/phunuea-coffee-analytics (บัญชีทดสอบอยู่ใน Quick Guide)")], 14)

# ================================================================ ชุดนำเสนอ 10 หน้า + ไฟล์ภาคผนวก Q&A แยก
from io import BytesIO
from PIL import Image as _Im
OLD = list(prs.slides)                     # 1 title, 2 problem, 3–17 รายละเอียด, 18 สรุปเดิม
APP = OLD[2:17]
q5 = R["q5"]

def fit_img(sl, path, x, y, maxw, maxh):
    w0, h0 = _Im.open(path).size; s = min(maxw / w0, maxh / h0)
    w, h = int(w0 * s), int(h0 * s)
    return sl.shapes.add_picture(str(path), x + (maxw - w) // 2, y, width=w, height=h)

def three(sl, what, so, now, y=Inches(5.35), h=Inches(1.55)):
    for i, (lab, txt, col) in enumerate([("พบว่า", what, GREEN), ("หมายความว่า", so, ORANGE), ("ทำอะไรต่อ", now, BROWN)]):
        x = Inches(0.5 + i * 4.15)
        rect(sl, x, y, Inches(3.95), h, SOFT); rect(sl, x, y, Inches(0.08), h, col)
        tb(sl, x + Inches(0.2), y + Inches(0.08), Inches(3.65), Inches(0.4), lab, 13, True, col)
        tb(sl, x + Inches(0.2), y + Inches(0.45), Inches(3.65), h - Inches(0.5), txt, 15)

def qslide(title, sec, image, what, so, now):
    sl = base(title, sec); fit_img(sl, image, Inches(0.5), Inches(1.3), Inches(12.3), Inches(3.95)); three(sl, what, so, now); return sl

MAIN = [OLD[0]]
# 2 โจทย์ + วิธีทำ
sl = base("โจทย์: ผู้บริหารต้องตัดสินใจ 5 เรื่อง — เราตอบด้วยข้อมูล 4 ขั้น", "PROBLEM → METHOD"); MAIN.append(sl)
qs = ["สาขาไหนทำได้ดี", "วางแผนเมนู", "หยุดวันไหน", "โปรไหนคุ้ม", "รอนานกระทบไหม"]
for i, q in enumerate(qs):
    x = Inches(0.5 + i * 2.48)
    rect(sl, x, Inches(1.5), Inches(2.3), Inches(1.6), SOFT)
    tb(sl, x + Inches(0.15), Inches(1.55), Inches(2.0), Inches(0.7), str(i + 1), 30, True, ORANGE)
    tb(sl, x + Inches(0.15), Inches(2.3), Inches(2.0), Inches(0.7), q, 17, True, GREEN)
steps = [("เตรียมข้อมูล", "ตรวจ + แก้ 14 ปัญหา"), ("สำรวจข้อมูล", "สถิติ แนวโน้ม ความสัมพันธ์"),
         ("ตอบ 5 คำถาม", "สูตรตามคู่มือ เทียบต่อวัน"), ("นำเสนอ", "แดชบอร์ด + สไลด์")]
for i, (t, d) in enumerate(steps):
    x = Inches(0.5 + i * 3.1)
    rect(sl, x, Inches(3.55), Inches(2.85), Inches(1.5), GREEN)
    tb(sl, x + Inches(0.2), Inches(3.65), Inches(2.5), Inches(0.5), f"{i + 1}  {t}", 18, True, RGBColor(255, 255, 255))
    tb(sl, x + Inches(0.2), Inches(4.25), Inches(2.5), Inches(0.7), d, 14, False, RGBColor(0xE8, 0xF0, 0xEA))
    if i < 3: tb(sl, x + Inches(2.85), Inches(3.9), Inches(0.3), Inches(0.5), "›", 26, True, MUTED)
tb(sl, Inches(0.5), Inches(5.5), Inches(12.3), Inches(0.8),
   [[("เครื่องมือ: ", True, GREEN), ("Python (pandas, matplotlib) · สคริปต์ 6 ไฟล์ รันซ้ำได้ด้วยคำสั่งเดียว (run_all.ps1)", False, INK)]], 16)
# 3 ข้อมูลพร้อมใช้
sl = base("ข้อมูลพร้อมใช้: แก้ครบ 14 ปัญหา โดยไม่ทิ้งข้อมูลที่ยังใช้ได้", "DATA QUALITY"); MAIN.append(sl)
cards = [("18,000", "แถวพร้อมใช้", "จาก 18,036 · ลบเฉพาะแถวซ้ำ 36"), ("0", "ค่าผิดรูปแบบ", "ในชุดที่ใช้คำนวณ (ก่อนแก้ 336 จุด)"),
         ("100%", "รหัสเชื่อมตาราง", "สาขา/สินค้า ตรงกันทุกแถวที่ใช้")]
for i, (big, lab, d) in enumerate(cards):
    x = Inches(0.5 + i * 4.15)
    rect(sl, x, Inches(1.6), Inches(3.95), Inches(2.6), SOFT)
    tb(sl, x + Inches(0.25), Inches(1.75), Inches(3.5), Inches(1.0), big, 34, True, GREEN)
    tb(sl, x + Inches(0.25), Inches(2.75), Inches(3.5), Inches(0.5), lab, 18, True, INK)
    tb(sl, x + Inches(0.25), Inches(3.3), Inches(3.5), Inches(0.8), d, 15, False, MUTED)
bullets(sl, Inches(0.5), Inches(4.6), Inches(12.3), Inches(2.3), [
    ("แก้:", "วันที่ผิดรูปแบบ 60 · ส่วนลดไม่ตรงโปรโมชั่น 36 · ช่องทาง/หน่วยเขียนต่างกัน 90"),
    ("ไม่เดาค่า:", "เวลารอ 999/−5 และคะแนน 0/6 → ตั้งเป็นค่าว่าง · แถวที่ใช้ไม่ได้ติดป้ายไว้ ไม่ลบ"),
    ("ผลกระทบ:", "ยอดขายสุทธิเปลี่ยน 1,856,605 → 1,853,800 บาท (−0.15%) อธิบายได้ทุกบาท")], 16)
# 4–8 คำถาม 1–5
MAIN.append(qslide("ข้อ 1: เชียงใหม่ขายมากที่สุด แต่อัตรากำไรต่ำที่สุด", "QUESTION 1 · ผลประกอบการ", RES / "Q1_branch.png",
    "เชียงใหม่ยอดขาย 402,759 บาท (สูงสุด) แต่อัตรากำไร 55.35% (ต่ำสุด)",
    "ส่วนลดนักเรียนกินกำไร · แพร่/กำแพงเพชรกำไรดีสุด 58.6%",
    "ผู้จัดการเชียงใหม่คุมส่วนลดให้อัตรากำไร ≥ 57%"))
MAIN.append(qslide("ข้อ 2: เอสเปรสโซเย็นทำกำไรสูงสุด มัทฉะโตเร็วแต่กำไรบาง", "QUESTION 2 · วางแผนสินค้า", RES / "Q2_top_menu.png",
    "อเมริกาโนเย็นขายมากสุด 4,066 แก้ว · เอสเปรสโซเย็นกำไรสูงสุด 152,441 บาท",
    "มัทฉะโต +54% (มอคค่า +15%) แต่อัตรากำไรแค่ ~46%",
    "ดันเอสเปรสโซเย็นเป็นเมนูดาว · เพิ่มสต็อก + เจรจาต้นทุนมัทฉะ"))
MAIN.append(qslide("ข้อ 3: ถ้าหยุดพร้อมกันให้หยุดวันพุธ — แยกตามสาขาดีกว่า", "QUESTION 3 · วันหยุดประจำสัปดาห์", RES / "Q3_holiday.png",
    "วันพุธกำไรเฉลี่ยต่ำสุด 2,704 บาท/วัน (ทั้งร้าน)",
    "แต่ละสาขาขายดีคนละวันตามทำเล หยุดแยกเสียกำไรน้อยกว่า ~25,032 บาท/ปี",
    "ใช้วันหยุดแยกตามสาขา"))
MAIN.append(qslide("ข้อ 4: โปรวันพิเศษไม่คุ้ม — โปรฤดูกาลคุ้มเฉพาะแหล่งท่องเที่ยว", "QUESTION 4 · โปรโมชั่น", RES / "Q4_promo_lift_location.png",
    "วันพิเศษ: ขายเพิ่ม +7% แต่กำไรต่อวัน −8%",
    "ฤดูกาล: แหล่งท่องเที่ยวกำไร/วัน +22% · ใกล้สถานศึกษา −16%",
    "เปลี่ยนวันพิเศษเป็นโปรซื้อคู่ · โปรฤดูกาลเฉพาะสาขาท่องเที่ยว"))
MAIN.append(qslide(f"ข้อ 5: รอเกิน 10 นาที {f1(q5['over10_pct'])}% ทำให้ความพึงพอใจลดชัดเจน", "QUESTION 5 · คุณภาพบริการ", RES / "Q5_service.png",
    f"คะแนนเฉลี่ย {f2(q5['sat_le10'])} (รอ ≤10 นาที) → {f2(q5['sat_gt10'])} (รอ >10 นาที)",
    "เชียงใหม่รอนานสุด 22.5% · หน้าร้านรอนานกว่าสั่งล่วงหน้า (21% vs 8%)",
    "เพิ่มบาริสต้า 11–17 น. · ดันสั่งล่วงหน้า · KPI รอ >10 นาที < 10%"))
# 9 แดชบอร์ด
sl = base("แดชบอร์ด: ตอบ 5 คำถามได้ใน 1–2 คลิก ใช้ได้ทั้งคอมและมือถือ", "DASHBOARD"); MAIN.append(sl)
shot = ROOT / "03_Dashboard" / "dashboard_overview_screenshot.jpg"
if shot.exists():
    pic = fit_img(sl, shot, Inches(0.5), Inches(1.35), Inches(6.3), Inches(5.4)); pic.line.color.rgb = RGBColor(0xC8, 0xC8, 0xC8)
bullets(sl, Inches(7.1), Inches(1.4), Inches(5.8), Inches(2.4), [
    ("ลิงก์:", "toyotaasa49-del.github.io/phunuea-coffee-analytics"),
    ("บัญชีทดสอบ:", "judge / PhuNuea2569"),
    ("ใช้งาน:", "ภาพรวม → คลิกคำตอบ → กรอง/ค้นหา/ส่งออก CSV")], 16)
for i, (big, lab) in enumerate([("0.2 วิ", "โหลดครั้งแรก"), ("0.03 วิ", "เปลี่ยนตัวกรอง"), ("18,000", "รายการในเครื่อง")]):
    x = Inches(7.1 + i * 1.95)
    rect(sl, x, Inches(4.1), Inches(1.8), Inches(1.6), SOFT)
    tb(sl, x + Inches(0.1), Inches(4.2), Inches(1.6), Inches(0.7), big, 24, True, GREEN, PP_ALIGN.CENTER)
    tb(sl, x + Inches(0.1), Inches(4.95), Inches(1.6), Inches(0.6), lab, 13, False, MUTED, PP_ALIGN.CENTER)
tb(sl, Inches(7.1), Inches(5.95), Inches(5.8), Inches(0.8), "สำรองออฟไลน์: เปิดไฟล์ PhuNuea_Dashboard.html ได้ทันทีถ้าเน็ตมีปัญหา", 13, False, MUTED)
# 10 ข้อเสนอแนะ + สรุป
sl = base("สรุป: 5 การกระทำที่ทำได้ทันที ตอบครบทั้ง 5 คำถาม", "RECOMMENDATIONS → SUMMARY"); MAIN.append(sl)
rows = [["ข้อ", "ทำอะไร", "ใคร", "วัดผลด้วย", "เมื่อไร"],
        ["3", "วันหยุดแยกตามสาขา", "ผู้จัดการเขต", "กำไรที่เสีย ≤ 2,250 บาท/สัปดาห์", "เดือนที่ 1"],
        ["5", "เพิ่มบาริสต้า + ดันสั่งล่วงหน้า", "ผู้จัดการสาขา", "รอ >10 นาที < 10%", "เดือนที่ 1"],
        ["4", "เปลี่ยนโปรวันพิเศษเป็นซื้อคู่ · โปรฤดูกาลเฉพาะท่องเที่ยว", "ฝ่ายการตลาด", "กำไร/วัน ≥ วันปกติ", "เดือนที่ 1–3"],
        ["1", "คุมส่วนลดสาขาเชียงใหม่", "ผู้จัดการสาขา", "อัตรากำไร ≥ 57%", "ไตรมาส 1"],
        ["2", "เมนูดาวเอสเปรสโซเย็น + ต้นทุนมัทฉะ", "จัดซื้อ / เมนู", "อัตรากำไรมัทฉะ ≥ 50%", "ไตรมาส 1"]]
table(sl, Inches(0.5), Inches(1.5), Inches(12.3), rows, [0.7, 5.0, 2.0, 3.2, 1.4], 16)
tb(sl, Inches(0.5), Inches(5.3), Inches(12.3), Inches(0.6),
   "ข้อมูล 1 ปี (18,000 รายการ) ตอบ 5 คำถามได้ครบ · ทุกตัวเลขตรวจย้อนกลับได้จากสคริปต์และแดชบอร์ดชุดเดียวกัน", 15, False, INK)
tb(sl, Inches(0.5), Inches(6.0), Inches(12.3), Inches(0.7), "ขอบคุณครับ/ค่ะ · พร้อมตอบคำถาม", 22, True, GREEN)

# ---------------------------------------------------------------- สคริปต์พูด: เสริมสิ่งที่ไม่อยู่บนสไลด์ (ไม่อ่านซ้ำ)
NOTES = [
 ("0:20", "แนะนำทีม แล้วปูพื้น: ข้อมูลนี้บันทึกทุกเมนูที่ขาย 1 แถว = 1 เมนู ไม่ใช่ลูกค้า 1 คน ตลอด 1 ปี 6 สาขา ใน 3 ทำเล คือ ย่านชุมชนเมือง แหล่งท่องเที่ยว และใกล้สถานศึกษา — ทำเลคือกุญแจที่จะเห็นซ้ำในทุกคำตอบ"),
 ("1:00", "เล่าว่าทำไมแต่ละเรื่องสำคัญ: เรื่องวันหยุดและโปรโมชั่นกระทบกำไรโดยตรง ส่วนเวลารอกระทบลูกค้ากลับมาซื้อซ้ำ หลักคิด 2 ข้อที่ใช้ทั้งงาน: (1) วัดด้วยกำไรขั้นต้น ไม่ใช่แค่ยอดขาย เพราะขายได้มากไม่ได้แปลว่าได้กำไรมาก (2) เทียบเป็นค่าเฉลี่ยต่อวัน เพราะจันทร์มี 53 วัน วันอื่น 52 วัน และช่วงโปรแต่ละแบบยาวไม่เท่ากัน ถ้าใช้ยอดรวมจะไม่ยุติธรรม"),
 ("1:00", "ยกตัวอย่างปัญหาที่ถ้าไม่แก้จะทำให้ผิด: เวลารอ 999 นาทีเป็นรหัสบันทึกผิด ถ้าปล่อยไว้ค่าเฉลี่ยจะเพี้ยนจาก 7.46 เป็น 7.79 นาที ส่วนลดบางแถวเขียน '10%' บางแถวเขียน 0.10 และบางแถวไม่ตรงกับโปรที่ใช้ เรายึดชื่อโปรเป็นหลักตามคู่มือ คะแนนที่ว่าง 720 แถวคือลูกค้าไม่ได้ประเมิน เราจึงไม่เติมค่าเอง เพราะจะทำให้คะแนนดูดีหรือแย่เกินจริง"),
 ("0:55", "อธิบายเหตุผลเบื้องหลัง: เชียงใหม่อยู่ใกล้สถานศึกษา ลูกค้าเป็นนักเรียนมาก จึงใช้ส่วนลดนักเรียน 10% บ่อย ยอดขายจึงสูงแต่กำไรต่อบาทต่ำ ขณะที่สาขาย่านชุมชนเมืองให้ส่วนลดน้อยกว่า บทเรียนคือ ถ้าดูยอดขายอย่างเดียวจะให้รางวัลผิดสาขา และกำไรนี้ยังไม่หักค่าเช่าค่าแรง เพราะโจทย์ไม่มีข้อมูลนั้น"),
 ("0:55", "อธิบายวิธีวัดการเติบโต: เราไม่เทียบยอดรวมครึ่งปี แต่เทียบยอดขายเฉลี่ยต่อวันครึ่งปีหลังกับครึ่งปีแรก เพื่อไม่ให้จำนวนวันมีผล มัทฉะโตเร็วเพราะเป็นกระแส แต่ต้นทุนผงมัทฉะสูง ทุกแก้วจึงเหลือกำไรน้อย ถ้าโตต่อโดยไม่คุมต้นทุน ร้านจะขายมากขึ้นแต่ได้กำไรเพิ่มไม่มาก"),
 ("0:55", "อธิบายตรรกะ: วันที่ควรหยุดคือวันที่เสียกำไรน้อยที่สุด เราจึงหาวันที่กำไรเฉลี่ยต่อวันต่ำสุด สาเหตุที่แยกสาขาดีกว่า: สาขาท่องเที่ยวขายดีเสาร์–อาทิตย์ แต่สาขาใกล้สถานศึกษาขายดีวันธรรมดาและเงียบวันหยุด ถ้าบังคับวันเดียวกันทุกสาขา บางสาขาต้องปิดในวันที่ขายดี ข้อจำกัดคือยังไม่ได้นับค่าแรงที่ประหยัดได้จากวันหยุด"),
 ("0:55", "อธิบายว่าวัดอย่างไร: เทียบกำไรต่อวันของวันที่มีโปรกับวันปกติในทำเลเดียวกัน โปรวันพิเศษลด 15% แต่ขายเพิ่มแค่ 7% ไม่พอชดเชยส่วนลด สำคัญ: นี่เป็นความสัมพันธ์ ไม่ใช่เหตุและผล เพราะช่วงโปรซ้อนกับฤดูท่องเที่ยวและปิดเทอม จึงแนะนำให้ทดลองสลับสาขาก่อนตัดสินใจถาวร"),
 ("0:55", "อธิบายความแรงของความสัมพันธ์: ใช้เฉพาะรายการที่ลูกค้าประเมิน ความสัมพันธ์ลบระดับปานกลาง ทุก 1 นาทีที่รอนานขึ้น คะแนนลดประมาณ 0.1 คะแนน ช่วงที่รอนานคือเที่ยงถึงบ่ายที่คนแน่น ส่วนลูกค้าที่สั่งล่วงหน้ารอเกิน 10 นาทีน้อยกว่ามาก จึงเป็นทางแก้ที่ไม่ต้องลงทุนมาก"),
 ("1:30", "สาธิตสด (ไม่อ่านสไลด์): ล็อกอิน → ชี้ KPI ภาพรวม → คลิกคำตอบข้อ 3 → เปลี่ยนตัวกรองเป็นสาขาน่าน ให้เห็นว่าข้อความสรุปคำนวณใหม่ทันที → ส่งออก CSV → เปิดบนมือถือ อธิบายว่าทำไมเร็ว: คำนวณข้อมูลล่วงหน้าและไม่พึ่งเซิร์ฟเวอร์ และมีไฟล์สำรองออฟไลน์"),
 ("0:45", "อธิบายลำดับความสำคัญ: เริ่ม 2 ข้อแรกก่อน เพราะไม่ต้องลงทุนเพิ่มและเห็นผลภายในเดือนเดียว ข้อโปรโมชั่นควรทดลองก่อนขยาย ทุกข้อติดตามผลได้จากแดชบอร์ดที่สาธิตไป ปิดด้วยการขอบคุณและเชิญถามคำถาม"),
]
for s, (tm, txt) in zip(MAIN, NOTES): s.notes_slide.notes_text_frame.text = f"[{tm}] {txt}"
tot = sum(int(a) * 60 + int(b) for a, b in (n[0].split(":") for n in NOTES))

# ---------------------------------------------------------------- ภาคผนวก (ไฟล์แยก)
DIV = prs.slides.add_slide(BL); n_slide[0] += 1
rect(DIV, 0, 0, W, H, GREEN)
tb(DIV, Inches(0.8), Inches(0.8), Inches(11.5), Inches(1.0), "ภาคผนวก: หลักฐานสำหรับตอบคำถาม", 34, True, RGBColor(255, 255, 255))
for s in APP: s.notes_slide.notes_text_frame.text = "[Q&A] หลักฐานรายละเอียด ใช้เมื่อกรรมการถามเรื่องนี้"
REST = [s for s in list(prs.slides) if s not in MAIN and s not in APP and s is not DIV]
order = MAIN + [DIV] + APP + REST
lst = prs.slides._sldIdLst; byid = {int(el.get("id")): el for el in list(lst)}
els = [byid[s.slide_id] for s in order]
for el in list(lst): lst.remove(el)
for el in els: lst.append(el)
idx = []
for k, s in enumerate(APP, 2):
    t = next((sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.top == Inches(0.5)), "")
    idx.append(f"{k}  {t[:58] + ('…' if len(t) > 58 else '')}")
tb(DIV, Inches(0.8), Inches(1.75), Inches(11.8), Inches(0.5), "พิมพ์เลขหน้า + Enter ระหว่างสไลด์โชว์เพื่อกระโดดไปหน้านั้น", 14, False, RGBColor(0xE8, 0xF0, 0xEA))
half = (len(idx) + 1) // 2
for c, part in enumerate([idx[:half], idx[half:]]):
    tb(DIV, Inches(0.8 + c * 6.1), Inches(2.4), Inches(5.9), Inches(4.8), part, 13, False, RGBColor(255, 255, 255))
buf = BytesIO(); prs.save(buf)

def page_box(s):
    for sh in s.shapes:
        if sh.has_text_frame and sh.left == Inches(12.2) and sh.top == Inches(7.05): return sh
def keep(rng, path):
    p = Presentation(BytesIO(buf.getvalue())); L = p.slides._sldIdLst; ids = list(L)
    for i, el in enumerate(ids):
        if i not in rng: p.part.drop_rel(el.rId); L.remove(el)
    for i, s in enumerate(p.slides, 1):
        pb = page_box(s)
        if pb is not None: pb.text_frame.paragraphs[0].runs[0].text = str(i)
    p.save(path); return len(p.slides)
n_main = keep(range(0, len(MAIN)), OUT / "PhuNuea_Presentation.pptx")
n_app = keep(range(len(MAIN), len(MAIN) + 1 + len(APP)), OUT / "PhuNuea_Appendix_QA.pptx")

QA = [("ทำไมไม่ลบแถวที่มีปัญหาทิ้งทั้งหมด?", "ลบเฉพาะแถวซ้ำ 36 แถว ที่เหลือติดป้าย (is_valid_fin / is_valid_branch) เพื่อใช้ข้อมูลให้มากที่สุด ตรวจย้อนได้ใน cleaning_log.csv", "ภาคผนวก หน้า 3–4"),
      ("ส่วนลดที่ไม่ตรงกับโปรโมชั่นแก้อย่างไร?", "ยึด Promotion ตามคู่มือ (ปกติ 0, นักเรียน 10%, วันพิเศษ 15%, ฤดูกาล 20%) แก้ 36 แถว ยอดขายสุทธิ 1,856,605 → 1,853,800 บาท ดู reconciliation.csv", "ภาคผนวก หน้า 3"),
      ("ทำไมเทียบเป็นต่อวัน ไม่ใช้ยอดรวม?", "จำนวนวันไม่เท่ากัน (จันทร์ 53 วัน วันอื่น 52) และช่วงโปรยาวไม่เท่ากัน การหารด้วยจำนวนวันจึงยุติธรรมกว่า", "ภาคผนวก หน้า 2"),
      ("ทำไมใช้ Spearman?", "คะแนนเป็นอันดับ 1–5 จึงใช้ Spearman (−0.44) เป็นหลัก Pearson (−0.49) ยืนยันทิศทางเดียวกัน ทั้งคู่ลบระดับปานกลาง", "ภาคผนวก หน้า 6, 13"),
      ("วันหยุดของแต่ละสาขาคือวันไหน?", "กำแพงเพชร อาทิตย์ · น่าน พุธ · ลำปาง เสาร์ · เชียงราย พุธ · เชียงใหม่ อาทิตย์ · แพร่ อังคาร", "ภาคผนวก หน้า 10"),
      ("โปรโมชั่นทำให้กำไรลดจริงหรือ?", "เป็นความสัมพันธ์ ไม่ใช่เหตุและผล เพราะไม่มีกลุ่มควบคุม จึงเสนอทดลอง A/B ก่อนตัดสินใจถาวร", "ภาคผนวก หน้า 11–12"),
      ("ถ้าเว็บออนไลน์ใช้ไม่ได้?", "เปิด 03_Dashboard/PhuNuea_Dashboard.html บนเครื่องได้ทันที หรือรัน run_all.ps1 สร้างใหม่ทั้งหมด", "—"),
      ("พิสูจน์ความเร็วอย่างไร?", "วัดด้วย performance.now() กดปุ่มทดสอบให้ดูสดได้ ผลอยู่ใน performance_test.md ข้อมูลคำนวณล่วงหน้า ไม่ใช้ไลบรารีภายนอก", "ภาคผนวก หน้า 15"),
      ("ใช้ AI ช่วยตรงไหน?", "ใช้ช่วยแนะนำโค้ดตามที่กติกาอนุญาต (ข้อ 3.3.6) ทีมตรวจตัวเลขทุกตัวด้วย reconciliation และ assert ในโค้ด", "—")]
md = [f"# สคริปต์นำเสนอ ({n_main} สไลด์ · ~{tot // 60}:{tot % 60:02d} นาที) + เตรียมตอบคำถาม", "",
      "**หลักการพูด:** สไลด์บอก \"ผลคืออะไร\" — คนพูดเล่า \"ทำไม / วัดอย่างไร / ข้อควรระวัง\" ห้ามอ่านตัวเลขบนสไลด์ซ้ำ ให้ชี้แล้วอธิบายเหตุผลแทน", "",
      "แบ่งคนพูด: คนที่ 1 สไลด์ 1–3 · คนที่ 2 สไลด์ 4–8 · คนที่ 1 สาธิตสไลด์ 9 · คนที่ 2 ปิดสไลด์ 10", "",
      "| สไลด์ | เวลา | พูดเสริม (ไม่ซ้ำสไลด์) |", "|---|---|---|"]
md += [f"| {i} | {tm} | {txt} |" for i, (tm, txt) in enumerate(NOTES, 1)]
md += ["", f"## ภาคผนวก Q&A (ไฟล์ PhuNuea_Appendix_QA.pptx, {n_app} หน้า)", ""] + [f"- หน้า {i}" for i in idx]
md += ["", "## คำถามที่กรรมการน่าจะถาม", ""] + [f"**ถาม:** {q}  \n**ตอบ:** {a}  \n_เปิดหลักฐาน: {w}_\n" for q, a, w in QA]
md += ["", "## เช็กลิสต์ก่อนขึ้นนำเสนอ", "- เปิดแดชบอร์ดออนไลน์และล็อกอินไว้ก่อน (สำรอง: ไฟล์ออฟไลน์)",
       "- เปิด PhuNuea_Appendix_QA.pptx ค้างไว้อีกหน้าต่าง สำหรับช่วงถาม-ตอบ",
       "- ใช้ Presenter View เพื่อเห็นโน้ต + เวลา · จับเวลา: จบสไลด์ 3 ไม่เกิน 2:30 นาที"]
(OUT / "Presentation_Script.md").write_text("\n".join(md), encoding="utf-8")
print("talk seconds", tot, "slides:", n_main, "appendix:", n_app)
