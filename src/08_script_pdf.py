# -*- coding: utf-8 -*-
"""สคริปต์นำเสนอฉบับพกพา -> 06_Speaker_Script/Presentation_Script.pdf (แยกจากไฟล์นำเสนอ)
อ่านโน้ตพูดจาก PhuNuea_Presentation.pptx และภาพสไลด์จาก PhuNuea_Presentation.pdf (คำถาม-คำตอบอยู่ในไฟล์นี้)
แล้วพิมพ์เป็น PDF ด้วย Microsoft Edge / Chrome แบบ headless"""
import base64, html, re, subprocess, sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parents[1]; OUT = ROOT / "05_Presentation"
PPTX, SLIDES_PDF = OUT / "PhuNuea_Presentation.pptx", OUT / "PhuNuea_Presentation.pdf"
esc = html.escape

# ---- โน้ตพูด + ชื่อสไลด์
slides = []
for i, s in enumerate(Presentation(PPTX).slides, 1):
    lines = s.notes_slide.notes_text_frame.text.split("\n")
    m = re.match(r"\[(\d+):(\d+)\]\s*(.*)", lines[0])
    sec = int(m.group(1)) * 60 + int(m.group(2))
    pts = [l.lstrip("• ").strip() for l in lines[1:] if l.strip()]
    title = next((sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.top == Inches(0.5)), None)
    if title is None:  # สไลด์ปก: กล่องข้อความแรก = ชื่อเรื่อง
        title = next(sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip())
    slides.append(dict(n=i, sec=sec, who=m.group(3), pts=pts, title=title.strip()))
t = 0
for s in slides:
    s["start"] = t; t += s["sec"]; s["end"] = t
TOTAL = t
mmss = lambda x: f"{x // 60}:{x % 60:02d}"

# ---- ภาพสไลด์
thumbs = {}
if SLIDES_PDF.exists():
    import pymupdf
    doc = pymupdf.open(SLIDES_PDF)
    for i, page in enumerate(doc, 1):
        png = page.get_pixmap(matrix=pymupdf.Matrix(1.1, 1.1)).tobytes("png")
        thumbs[i] = "data:image/png;base64," + base64.b64encode(png).decode()

# ---- คำถามที่คาดว่าจะถูกถาม
# (คำถาม, คำตอบ, หลักฐาน) — เลขหน้าอ้างอิงไฟล์ PhuNuea_Appendix_QA
QA = [("ทำไมไม่ลบแถวที่มีปัญหาทิ้งทั้งหมด?", "ลบเฉพาะแถวซ้ำ 36 แถว ที่เหลือติดป้าย (is_valid_fin / is_valid_branch) เพื่อใช้ข้อมูลให้มากที่สุด ตรวจย้อนได้ใน cleaning_log.csv", "ภาคผนวก หน้า 3–4"),
      ("ส่วนลดที่ไม่ตรงกับโปรโมชั่นแก้อย่างไร?", "ยึด Promotion ตามคู่มือ (ปกติ 0, นักเรียน 10%, วันพิเศษ 15%, ฤดูกาล 20%) แก้ 36 แถว · ส่วนต่างยอดขายสุทธิก่อน–หลังทำความสะอาดทั้งหมด (1,856,605 → 1,853,800 บาท) อธิบายทีละสาเหตุใน reconciliation.csv", "ภาคผนวก หน้า 3"),
      ("ทำไมเทียบเป็นต่อวัน ไม่ใช้ยอดรวม?", "จำนวนวันไม่เท่ากัน (จันทร์ 53 วัน วันอื่น 52) และช่วงโปรยาวไม่เท่ากัน การหารด้วยจำนวนวันจึงยุติธรรมกว่า", "ภาคผนวก หน้า 2"),
      ("ทำไมใช้ Spearman?", "คะแนนเป็นอันดับ 1–5 จึงใช้ Spearman (−0.44) เป็นหลัก Pearson (−0.49) ยืนยันทิศทางเดียวกัน ทั้งคู่ลบระดับปานกลาง", "ภาคผนวก หน้า 6, 13"),
      ("วันหยุดของแต่ละสาขาคือวันไหน?", "กำแพงเพชร อาทิตย์ · น่าน พุธ · ลำปาง เสาร์ · เชียงราย พุธ · เชียงใหม่ อาทิตย์ · แพร่ อังคาร", "ภาคผนวก หน้า 10"),
      ("โปรโมชั่นทำให้กำไรลดจริงหรือ?", "เป็นความสัมพันธ์ ไม่ใช่เหตุและผล เพราะไม่มีกลุ่มควบคุม จึงเสนอทดลอง A/B ก่อนตัดสินใจถาวร", "ภาคผนวก หน้า 11–12"),
      ("ถ้าเว็บออนไลน์ใช้ไม่ได้?", "เปิด 04_Dashboard/PhuNuea_Dashboard.html บนเครื่องได้ทันที หรือรัน run_all.ps1 สร้างใหม่ทั้งหมด", "ไฟล์ 04_Dashboard/PhuNuea_Dashboard.html"),
      ("พิสูจน์ความเร็วอย่างไร?", "วัดด้วย performance.now() กดปุ่มทดสอบให้ดูสดได้ ผลอยู่ใน performance_test.md ข้อมูลคำนวณล่วงหน้า ไม่ใช้ไลบรารีภายนอก", "ภาคผนวก หน้า 15"),
      ("ใช้ AI ช่วยตรงไหน?", "ใช้ช่วยแนะนำโค้ดตามที่กติกาอนุญาต ทีมเข้าใจและอธิบายได้ทุกขั้น และตรวจตัวเลขทุกตัวด้วย reconciliation, assert ในโค้ด และการคำนวณซ้ำจากข้อมูลดิบ", "02_Method/reconciliation.csv"),
      ("ระบบล็อกอินปลอดภัยแค่ไหน?", "เป็นบัญชีทดสอบแบบอ่านอย่างเดียวสำหรับกรรมการ ตรวจรหัสในเบราว์เซอร์ (เก็บเป็นค่าแฮช ไม่ใช่ข้อความตรง) ข้อมูลเป็นชุดข้อมูลของโจทย์และไม่มีข้อมูลส่วนบุคคล ถ้าใช้จริงจะย้ายไปล็อกอินฝั่งเซิร์ฟเวอร์", "README.md (บัญชีทดสอบ) · แดชบอร์ดหน้าเข้าสู่ระบบ"),
      ("ทำไมข้อ 4 นับเป็นแก้ว?", "นับเฉพาะเครื่องดื่ม (หน่วย แก้ว) ไม่รวมเบเกอรี (หน่วย ชิ้น) เพื่อไม่ให้หน่วยปนกัน วันพิเศษเครื่องดื่ม +6.7% ต่อวัน (ถ้ารวมทุกหน่วย +7.1%) ข้อสรุปไม่เปลี่ยน", "03_Results/Q4_promo_day_lift.csv")]

css = """
@page { size: A4; margin: 12mm 12mm 14mm 12mm; }
* { box-sizing: border-box; }
body { font-family: "Leelawadee UI", Tahoma, sans-serif; color: #1F2A24; font-size: 11.5pt; line-height: 1.5; margin: 0; }
h1 { font-size: 22pt; margin: 0; color: #fff; }
.cover { background: #2F6B4F; color: #E8F0EA; padding: 14px 18px; border-radius: 8px; }
.cover p { margin: 4px 0 0; }
.stats { display: flex; gap: 8px; margin: 12px 0; }
.stat { flex: 1; background: #E8F0EA; border-radius: 8px; padding: 8px 12px; }
.stat b { display: block; font-size: 18pt; color: #2F6B4F; }
.stat span { color: #5F6B64; font-size: 9.5pt; }
h2 { font-size: 14pt; color: #2F6B4F; margin: 14px 0 6px; }
.rules { background: #FFF7EC; border-left: 5px solid #C8873A; padding: 8px 14px; border-radius: 6px; }
.rules ol { margin: 4px 0; padding-left: 20px; }
table { width: 100%; border-collapse: collapse; font-size: 10.5pt; }
th { background: #2F6B4F; color: #fff; text-align: left; padding: 5px 8px; }
td { padding: 5px 8px; border-bottom: 1px solid #DDE6E0; vertical-align: top; }
tr:nth-child(even) td { background: #F5F8F6; }
td.num { text-align: right; white-space: nowrap; }
.p1 { color: #2F6B4F; font-weight: bold; } .p2 { color: #C8873A; font-weight: bold; }
.card { border: 1px solid #C9D6CE; border-radius: 10px; padding: 10px 12px; margin-bottom: 10px; break-inside: avoid; }
.bar { display: flex; align-items: center; gap: 8px; margin-bottom: 8px; flex-wrap: wrap; }
.no { background: #2F6B4F; color: #fff; border-radius: 6px; padding: 1px 9px; font-weight: bold; font-size: 12pt; }
.who { border-radius: 12px; padding: 1px 10px; font-weight: bold; font-size: 10pt; color: #fff; }
.who.p1b { background: #2F6B4F; } .who.p2b { background: #C8873A; }
.time { margin-left: auto; font-size: 10pt; color: #5F6B64; white-space: nowrap; }
.time b { color: #1F2A24; font-size: 11pt; }
.ttl { font-weight: bold; font-size: 11.5pt; }
.body { display: flex; gap: 12px; }
.body img { width: 44%; flex: none; border: 1px solid #DDE6E0; border-radius: 4px; align-self: flex-start; }
.body ul { margin: 0; padding-left: 18px; font-size: 12pt; }
.body li { margin-bottom: 4px; }
.qa { border-left: 5px solid #2F6B4F; background: #F5F8F6; border-radius: 6px; padding: 7px 12px; margin-bottom: 8px; break-inside: avoid; }
.qa .q { font-weight: bold; }
.qa .ev { color: #7A4E2D; font-size: 10pt; }
.pb { break-before: page; }
.check li { margin-bottom: 4px; }
"""

who_cls = lambda w: "p1" if "1" in w else "p2"
h = [f"<!DOCTYPE html><html lang='th'><head><meta charset='utf-8'><style>{css}</style></head><body>"]
h.append(f"""<div class='cover'><h1>สคริปต์นำเสนอ · ร้านกาแฟภูเหนือ</h1>
<p>ใช้ถือระหว่างซ้อมและนำเสนอ · 1 สไลด์ = 1 การ์ด (ภาพสไลด์ + คนพูด + เวลา + ข้อพูด)</p></div>
<div class='stats'><div class='stat'><b>{len(slides)} สไลด์</b><span>ชุดนำเสนอหลัก</span></div>
<div class='stat'><b>{mmss(TOTAL)} นาที</b><span>เวลาพูดรวม (กรอบ 5–10 นาที)</span></div>
<div class='stat'><b>2 คน</b><span>สลับกันพูดตามสีในการ์ด</span></div></div>
<div class='rules'><b>หลักการพูด 3 ข้อ</b><ol>
<li>สไลด์บอก <b>"ผลคืออะไร"</b> — คนพูดเล่า <b>"ทำไม / วัดอย่างไร / ข้อควรระวัง"</b></li>
<li>ไม่อ่านตัวเลขบนสไลด์ซ้ำ ให้ชี้แล้วอธิบายเหตุผล</li>
<li>ดูคอลัมน์ "จบภายใน" เพื่อคุมเวลา ถ้าช้า ให้ตัดข้อสุดท้ายของการ์ดนั้น</li></ol></div>
<h2>ลำดับและเวลา</h2><table><tr><th>สไลด์</th><th>เรื่อง</th><th>คนพูด</th><th>เวลา</th><th>จบภายใน</th></tr>""")
for s in slides:
    h.append(f"<tr><td class='num'>{s['n']}</td><td>{esc(s['title'])}</td><td class='{who_cls(s['who'])}'>{esc(s['who'])}</td>"
             f"<td class='num'>{mmss(s['sec'])}</td><td class='num'><b>{mmss(s['end'])}</b></td></tr>")
h.append("</table>")

h.append("<h2 class='pb'>การ์ดพูดทีละสไลด์</h2>")
for s in slides:
    img = f"<img src='{thumbs[s['n']]}'>" if s["n"] in thumbs else ""
    pts = "".join(f"<li>{esc(p)}</li>" for p in s["pts"])
    h.append(f"""<div class='card'><div class='bar'><span class='no'>{s['n']}</span>
<span class='who {who_cls(s['who'])}b'>{esc(s['who'])}</span><span class='ttl'>{esc(s['title'])}</span>
<span class='time'>พูด <b>{mmss(s['sec'])}</b> · จบภายใน <b>{mmss(s['end'])}</b></span></div>
<div class='body'>{img}<ul>{pts}</ul></div></div>""")

h.append("<h2 class='pb'>คำถามที่กรรมการน่าจะถาม</h2><p style='margin-top:0;color:#5F6B64'>ตอบสั้น 1–2 ประโยค แล้วเปิดหลักฐานในไฟล์ PhuNuea_Appendix_QA (พิมพ์เลขหน้า + Enter ระหว่างสไลด์โชว์)</p>")
for i, (q, a, w) in enumerate(QA, 1):
    h.append(f"<div class='qa'><div class='q'>{i}. {esc(q)}</div><div>{esc(a)}</div><div class='ev'>เปิดหลักฐาน: {esc(w)}</div></div>")
h.append("""<div style='break-inside:avoid'><h2>เช็กลิสต์ก่อนขึ้นนำเสนอ</h2><ul class='check'>
<li>เปิดแดชบอร์ดออนไลน์และล็อกอินไว้ก่อน (judge / PhuNuea2569) · เตรียมไฟล์ออฟไลน์ไว้สำรอง</li>
<li>เปิด PhuNuea_Appendix_QA ค้างไว้อีกหน้าต่าง สำหรับช่วงถาม-ตอบ</li>
<li>เปิดสไลด์แบบ Presenter View เพื่อเห็นโน้ตและเวลา</li>
<li>เตรียมมือถือที่เปิดแดชบอร์ดไว้ สำหรับโชว์ในสไลด์ 9</li></ul></div></body></html>""")

tmp = OUT / "_script_tmp.html"
tmp.write_text("\n".join(h), encoding="utf-8")
browsers = [Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
            Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
            Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")]
exe = next((b for b in browsers if b.exists()), None)
if exe is None: sys.exit("ไม่พบ Edge/Chrome สำหรับพิมพ์ PDF")
SCR = ROOT / "06_Speaker_Script"; SCR.mkdir(exist_ok=True)
pdf = SCR / "Presentation_Script.pdf"
subprocess.run([str(exe), "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                f"--print-to-pdf={pdf}", tmp.resolve().as_uri()], check=True, timeout=120,
               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
tmp.unlink()
print("ok script pdf", pdf.stat().st_size // 1024, "KB ·", len(slides), "slides ·", len(QA), "Q&A ·", "thumbs" if thumbs else "no thumbs")
