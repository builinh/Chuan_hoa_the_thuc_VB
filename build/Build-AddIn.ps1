<#
.SYNOPSIS
  Đóng gói add-in ChuanHoa_ATBXHN.dotm từ mã nguồn (Windows + Microsoft Word).

.DESCRIPTION
  1. Bật tạm thời "Trust access to the VBA project object model" (HKCU, chỉ trong lúc build)
     rồi trả lại giá trị cũ.
  2. Mở Word ẩn, tạo template mới, nhập các module VBA (src/vba_ascii), tạo hộp thoại frmCaiDat.
  3. Lưu thành .dotm, gắn Ribbon (src/ribbon/customUI14.xml).

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File build\Build-AddIn.ps1
#>
param(
    [string]$Output = (Join-Path $PSScriptRoot "..\dist\ChuanHoa_ATBXHN.dotm")
)

$ErrorActionPreference = "Stop"
$root = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$vbaDir = Join-Path $root "src\vba_ascii"
$ribbon = Join-Path $root "src\ribbon\customUI14.xml"
$layout = Join-Path $root "src\vba\frmCaiDat.layout.json"
$Output = [System.IO.Path]::GetFullPath($Output)
New-Item -ItemType Directory -Force -Path (Split-Path $Output) | Out-Null

$modules = "modU", "modChuoi", "modVe", "modChuanHoa", "modKiemTra", "modMau", "modRibbon", "modTest"

# --- Phiên bản Office đã cài (16.0 = Office 2016/2019/2021/365)
$ver = $null
foreach ($v in "16.0", "15.0", "14.0") {
    if (Test-Path "HKCU:\Software\Microsoft\Office\$v\Word") { $ver = $v; break }
}
if (-not $ver) { $ver = "16.0" }
$secKey = "HKCU:\Software\Microsoft\Office\$ver\Word\Security"
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$oldVbom = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord
Write-Host "Office $ver - tạm bật AccessVBOM (giá trị cũ: $oldVbom)"

$word = $null
$tmp = Join-Path $env:TEMP ("atbxhn_build_" + [guid]::NewGuid().ToString("N") + ".dotm")
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Add()
    $proj = $doc.VBProject
    $proj.Name = "ChuanHoaATBXHN"

    foreach ($m in $modules) {
        $f = Join-Path $vbaDir "$m.bas"
        if (-not (Test-Path $f)) { throw "Thiếu module $f" }
        [void]$proj.VBComponents.Import($f)
        Write-Host "  + $m"
    }

    # --- Hộp thoại cài đặt (UserForm) dựng bằng Designer
    $spec = Get-Content -Raw -Encoding UTF8 $layout | ConvertFrom-Json
    $form = $proj.VBComponents.Add(3)   # vbext_ct_MSForm
    $form.Name = $spec.name
    $form.Properties.Item("Width").Value = $spec.width
    $form.Properties.Item("Height").Value = $spec.height
    $designer = $form.Designer
    foreach ($c in $spec.controls) {
        $ctl = $designer.Controls.Add($c.type, $c.name, $true)
        $ctl.Left = $c.left
        $ctl.Top = $c.top
        $ctl.Width = $c.width
        $ctl.Height = $c.height
    }
    $code = Get-Content -Raw -Encoding ASCII (Join-Path $vbaDir "frmCaiDat.code.txt")
    $form.CodeModule.AddFromString($code)
    Write-Host "  + frmCaiDat"

    if (Test-Path $tmp) { Remove-Item $tmp -Force }
    $doc.SaveAs2([ref]$tmp, [ref]15)   # wdFormatXMLTemplateMacroEnabled
    $doc.Close([ref]0)
}
finally {
    if ($word) { $word.Quit([ref]0); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    if ($null -eq $oldVbom) {
        Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue
    } else {
        Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVbom -Type DWord
    }
    Write-Host "Đã trả lại thiết lập AccessVBOM."
}

# --- Gắn Ribbon vào gói .dotm
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($tmp, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $old = $zip.GetEntry("customUI/customUI14.xml")
    if ($old) { $old.Delete() }
    $e = $zip.CreateEntry("customUI/customUI14.xml")
    $w = New-Object System.IO.StreamWriter($e.Open(), (New-Object System.Text.UTF8Encoding($false)))
    $w.Write([System.IO.File]::ReadAllText($ribbon, [System.Text.Encoding]::UTF8))
    $w.Close()

    $relsEntry = $zip.GetEntry("_rels/.rels")
    $r = New-Object System.IO.StreamReader($relsEntry.Open())
    $rels = $r.ReadToEnd()
    $r.Close()
    if ($rels -notmatch "customUI14.xml") {
        $rel = '<Relationship Id="rIdATBUI14" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
        $rels = $rels.Replace("</Relationships>", "$rel</Relationships>")
        $relsEntry.Delete()
        $e = $zip.CreateEntry("_rels/.rels")
        $w = New-Object System.IO.StreamWriter($e.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $w.Write($rels)
        $w.Close()
    }
}
finally {
    $zip.Dispose()
}

Copy-Item $tmp $Output -Force
Remove-Item $tmp -Force
Write-Host "Đã tạo: $Output"

# --- Bộ cài cho đồng nghiệp: .dotm + .bat cài/gỡ + hướng dẫn
$pkgDir = Join-Path $env:TEMP ("atbxhn_pkg_" + [guid]::NewGuid().ToString("N"))
$inner = Join-Path $pkgDir "Bo_Cai_Dat_ATBXHN"
New-Item -ItemType Directory -Force -Path $inner | Out-Null
Copy-Item $Output (Join-Path $inner "ChuanHoa_ATBXHN.dotm")
Copy-Item (Join-Path $root "installer\*") $inner
$zipOut = Join-Path (Split-Path $Output) "Bo_Cai_Dat_ATBXHN.zip"
if (Test-Path $zipOut) { Remove-Item $zipOut -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory($pkgDir, $zipOut)
Remove-Item $pkgDir -Recurse -Force
Write-Host "Đã tạo bộ cài: $zipOut"
