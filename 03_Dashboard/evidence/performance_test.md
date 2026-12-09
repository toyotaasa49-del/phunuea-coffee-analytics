# Performance test — PhuNuea_Dashboard.html (เกณฑ์ 3.5.4.2 / 3.5.5)

- วันที่ทดสอบ: 2026-12-09 · เครื่อง: Windows 11 Pro, CPU 12 threads · เบราว์เซอร์: Chromium 156
- ไฟล์ทดสอบ: 03_Dashboard/PhuNuea_Dashboard.html (660 KB, offline ไม่ต้องใช้อินเทอร์เน็ต, ข้อมูล 18,000 แถว)
- วิธีวัด: `performance.now()` ภายใน dashboard + `PerformanceNavigationTiming`; benchmark = สุ่มเปลี่ยนสาขา/ช่วงวันที่ 40 ครั้ง (ปุ่ม "▶ ทดสอบเปลี่ยนตัวกรอง 20 ครั้ง" กด 2 ครั้ง)

| ตัวชี้วัด | ผล | เป้าหมาย | ผ่าน |
|---|---|---|---|
| DOMContentLoaded | 177 ms | < 3,000 ms | ✅ |
| Load event | 196 ms | < 3,000 ms | ✅ |
| ประมวลผล+วาดครั้งแรก (18,000 แถว) | 89 ms | < 1,000 ms | ✅ |
| เปลี่ยนตัวกรอง (n=40) median | 27 ms | < 1,000 ms | ✅ |
| เปลี่ยนตัวกรอง p95 | 52 ms | < 1,000 ms | ✅ |
| เปลี่ยนตัวกรอง max (ทั้งปี 18,000 แถว) | 109 ms | < 1,000 ms | ✅ |

Log ดิบ: ส่งออกได้จากปุ่ม "⬇ CSV" ในแผง performance → dashboard_performance_log.csv
