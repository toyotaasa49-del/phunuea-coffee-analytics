# รันทั้ง pipeline ใหม่ตั้งแต่ข้อมูลดิบ (Windows PowerShell)  ->  .\run_all.ps1
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$env:PYTHONIOENCODING = "utf-8"
foreach ($s in "01_clean","02_analysis","03_build_dashboard","04_data_dictionary","05_slides","06_user_manual","07_quick_guide") {
  Write-Host "== $s"; python -I "src\$s.py"; if ($LASTEXITCODE -ne 0) { throw "$s failed" }
}
Write-Host "เสร็จ: เริ่มอ่านที่ 00_QUICK_GUIDE_กรรมการ.png"
