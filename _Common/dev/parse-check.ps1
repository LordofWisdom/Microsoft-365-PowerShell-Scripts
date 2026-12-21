#requires -Version 5.1
<#
    Tum .ps1 dosyalarini sozdizimi (parser) acisindan kontrol eder.
    Kullanim:
        powershell -NoProfile -ExecutionPolicy Bypass -File _Common\dev\parse-check.ps1
        powershell ... -File parse-check.ps1 -Filter '^0[1-9]'      # sadece belli dosyalar
    Cikis kodu: hata varsa 1, yoksa 0.
#>
[CmdletBinding()]
param(
    [string]$Root,
    [string]$Filter
)

$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path }

$targets = New-Object System.Collections.ArrayList
$null = $targets.Add((Join-Path $Root '_Common\M365-ReportOutput.ps1'))
foreach ($f in Get-ChildItem -LiteralPath (Join-Path $Root 'src') -Recurse -File | Where-Object { $_.Extension -in '.ps1', '.psm1', '.psd1' }) { $null = $targets.Add($f.FullName) }
foreach ($f in Get-ChildItem -LiteralPath $Root -Filter '*.ps1' -File) { $null = $targets.Add($f.FullName) }
foreach ($f in Get-ChildItem -LiteralPath (Join-Path $Root '_Common\dev') -Filter '*.ps1' -File) { $null = $targets.Add($f.FullName) }

$total = 0
$bad = 0
foreach ($path in $targets) {
    if ($Filter -and -not ((Split-Path $path -Leaf) -match $Filter)) { continue }
    $errs = $null
    $toks = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$toks, [ref]$errs)
    $total++
    if ($errs.Count -gt 0) {
        $bad++
        Write-Host ("PARSE ERROR  {0}  ({1} hata)" -f (Split-Path $path -Leaf), $errs.Count) -ForegroundColor Red
        foreach ($e in $errs) {
            Write-Host ("   satir {0}: {1}" -f $e.Extent.StartLineNumber, $e.Message) -ForegroundColor Yellow
        }
    }
}
Write-Host ""
if ($bad -eq 0) {
    Write-Host "OK - $total dosya temiz." -ForegroundColor Green
    exit 0
}
Write-Host "HATA - $bad / $total dosyada sozdizimi hatasi." -ForegroundColor Red
exit 1
