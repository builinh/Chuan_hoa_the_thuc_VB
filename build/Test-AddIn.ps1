<#
.SYNOPSIS
  Chạy kiểm thử tự động của add-in trong Microsoft Word (ẩn).
  Kết quả: <OutDir>\ket_qua.txt và các tệp .docx/.pdf mẫu, trước/sau chuẩn hóa.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File build\Test-AddIn.ps1
#>
param(
    [string]$Dotm = (Join-Path $PSScriptRoot "..\dist\ChuanHoa_ATBXHN.dotm"),
    [string]$OutDir = (Join-Path $PSScriptRoot "..\test-output")
)
$ErrorActionPreference = "Stop"
$Dotm = [System.IO.Path]::GetFullPath($Dotm)
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Get-ChildItem $OutDir -File | Remove-Item -Force

$word = New-Object -ComObject Word.Application
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 1   # cho phép macro của tệp mở bằng tự động hóa
    $addin = $word.AddIns.Add($Dotm, $true)
    $kq = $null
    foreach ($ten in "ChuanHoaATBXHN.modTest.ChayKiemThu", "modTest.ChayKiemThu", "ChayKiemThu") {
        try { $arg = [string]$OutDir; $kq = $word.Run($ten, [ref]$arg); break } catch { $loi = $_ }
    }
    if ($null -eq $kq) { throw "Không chạy được macro kiểm thử: $loi" }
    Write-Host "Kết quả: $kq"
    $addin.Delete()
}
finally {
    foreach ($d in @($word.Documents)) { try { $d.Close([ref]0) } catch {} }
    $word.Quit([ref]0)
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
$file = Join-Path $OutDir "ket_qua.txt"
if (Test-Path $file) { Get-Content -Encoding UTF8 $file }
if ($kq -notmatch " 0 FAIL") { exit 1 }
