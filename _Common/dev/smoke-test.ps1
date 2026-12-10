#requires -Version 5.1
<#
    Ortak cikti katmanini (M365-ReportOutput.ps1) gercek Windows uzerinde dener:
      - Get-M365InteractiveUser / Resolve-M365OutputDirectory
      - HTML + XLSX uretimi (turkce karakter, tarih, sayi, bool, rozet, ozet, not)
      - Uretilen dosyalari dogrular
    Kullanim:
        powershell -NoProfile -ExecutionPolicy Bypass -File _Common\dev\smoke-test.ps1
    Cikis kodu: basarili ise 0.
#>
[CmdletBinding()]
param([string]$OutputDirectory)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$common = Join-Path $root '_Common\M365-ReportOutput.ps1'
. $common

if (-not $OutputDirectory) {
    $OutputDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('m365-smoke-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
}
$null = New-Item -ItemType Directory -Path $OutputDirectory -Force

Write-Host '--- Get-M365InteractiveUser ---' -ForegroundColor Cyan
$u = Get-M365InteractiveUser
$u | Format-List Name, Sid, ProfilePath, Desktop, Documents, Downloads, Source | Out-String | Write-Host
if (-not $u.Desktop -or -not (Test-Path -LiteralPath $u.Desktop)) {
    Write-Host "UYARI: Masaustu yolu bulunamadi/dogrulanamadi: $($u.Desktop)" -ForegroundColor Yellow
}

Write-Host '--- Export-M365Report (ornek veri) ---' -ForegroundColor Cyan
$rows = @(
    [pscustomobject]@{
        Ad = 'Ayşe Yılmaz'; Durum = 'Aktif'; Aktif = $true; Boyut = 1234567
        Tarih = [datetime]'2026-12-08 14:35'; Not = 'ÇŞİÖÜ ĞÜŞİÖÇ <>&"'' metin'
    },
    [pscustomobject]@{
        Ad = 'Mehmet Demir'; Durum = 'Pasif'; Aktif = $false; Boyut = 98765
        Tarih = [datetime]'2025-01-02 09:05'; Not = ''
    }
)
$summary = @(
    @{ Label = 'Toplam kayıt'; Value = $rows.Count },
    @{ Label = 'Aktif'; Value = 1; Tone = 'ok' },
    @{ Label = 'Pasif'; Value = 1; Tone = 'bad' },
    @{ Label = 'Ortalama boyut'; Value = 666666; Tone = 'info' }
)
$notes = @('Bu bir smoke test raporudur.', 'Türkçe karakterler doğru görünmeli: ÇĞİÖŞÜ çğıöşü.')

$res = Export-M365Report -Data $rows -Title 'Smoke Test Raporu' -Subtitle 'Ortak katman doğrulaması' `
    -BaseName 'M365_Smoke_Test' `
    -Columns @(
        @{ Name = 'Ad'; Label = 'Ad Soyad' },
        @{ Name = 'Durum'; Label = 'Durum' },
        @{ Name = 'Aktif'; Label = 'Aktif' },
        @{ Name = 'Boyut'; Label = 'Boyut (bayt)' },
        @{ Name = 'Tarih'; Label = 'Tarih' },
        @{ Name = 'Not'; Label = 'Not' }
    ) `
    -Summary $summary -Notes $notes `
    -BadgeRules @{ Aktif = @{ 'True' = 'ok'; 'False' = 'bad' } } `
    -OutputDirectory $OutputDirectory -NoPrompt -NoOpen

Write-Host '--- Dogrulama ---' -ForegroundColor Cyan
$fail = 0
foreach ($k in @('Html', 'Xlsx')) {
    $p = $res.$k
    if (-not $p) { Write-Host "EKSIK: $k uretilmedi" -ForegroundColor Red; $fail++; continue }
    if (-not (Test-Path -LiteralPath $p)) { Write-Host "EKSIK DOSYA: $p" -ForegroundColor Red; $fail++; continue }
    $len = (Get-Item -LiteralPath $p).Length
    if ($len -lt 500) { Write-Host "COK KUCUK: $k ($len bayt)" -ForegroundColor Red; $fail++; continue }
    Write-Host ("OK  {0,-5} {1} bayt  -> {2}" -f $k, $len, $p) -ForegroundColor Green
}

# HTML icerik kontrolleri
if ($res.Html -and (Test-Path -LiteralPath $res.Html)) {
    $html = Get-Content -LiteralPath $res.Html -Raw -Encoding UTF8
    foreach ($needle in @('Ayşe Yılmaz', 'Smoke Test Raporu', 'badge ok', 'Şİ', 'metin')) {
        if (-not $html.Contains($needle)) { Write-Host "HTML icerik eksik: '$needle'" -ForegroundColor Red; $fail++ }
    }
    if (-not $html.Contains('(function(){')) { Write-Host 'HTML JS blogu yok' -ForegroundColor Yellow }
}

Write-Host ''
if ($fail -eq 0) { Write-Host "SMOKE TEST BASARILI. Cikti: $OutputDirectory" -ForegroundColor Green; exit 0 }
Write-Host "SMOKE TEST BASARISIZ ($fail sorun)." -ForegroundColor Red
exit 1
