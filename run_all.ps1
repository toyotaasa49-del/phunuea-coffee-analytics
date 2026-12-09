# รันทั้ง pipeline ใหม่ตั้งแต่ข้อมูลดิบ (Windows PowerShell)  ->  .\run_all.ps1
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$env:PYTHONIOENCODING = "utf-8"
foreach ($s in "01_clean","02_analysis","03_build_dashboard","04_data_dictionary","05_slides","06_user_manual","07_quick_guide") {
  Write-Host "== $s"; python -I "src\$s.py"; if ($LASTEXITCODE -ne 0) { throw "$s failed" }
}
# ส่งออกสไลด์เป็น PDF ด้วย PowerPoint (ถ้ามี) แล้วสร้างสคริปต์นำเสนอ PDF
Write-Host "== export slides PDF"
try {
  $pp = New-Object -ComObject PowerPoint.Application
  foreach ($n in "PhuNuea_Presentation","PhuNuea_Appendix_QA") {
    $f = (Resolve-Path "05_Presentation\$n.pptx").Path
    $d = $pp.Presentations.Open($f, $true, $false, $false); $d.SaveAs(($f -replace '\.pptx$', '.pdf'), 32); $d.Close()
  }
  $pp.Quit()
} catch { Write-Host "ข้าม: ไม่พบ PowerPoint (ใช้ PDF เดิม)" }
Write-Host "== 08_script_pdf"; python -I "src\08_script_pdf.py"; if ($LASTEXITCODE -ne 0) { throw "08_script_pdf failed" }
Write-Host "เสร็จ: เริ่มอ่านที่ 00_QUICK_GUIDE_กรรมการ.png"
