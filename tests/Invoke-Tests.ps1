#requires -Version 5.1
<#
.SYNOPSIS
    Pester test calistiricisi (yerel ve CI).

.DESCRIPTION
    Gercek tenant'a baglanmaz. Contract testleri her scripti ayri bir surecte,
    _Common\dev\mocks.ps1 ile calistirir.

    Etiketler:
      Unit      Ortak katman birim testleri (hizli, surec icinde)
      Contract  Scriptlerin mock'larla davranisi (ayri surecler)
      Sweep     Tum scriptlerin taramasi (Contract'in alt kumesi; en yavas)

.EXAMPLE
    .\tests\Invoke-Tests.ps1                      # hepsi
.EXAMPLE
    .\tests\Invoke-Tests.ps1 -Tag Unit
.EXAMPLE
    .\tests\Invoke-Tests.ps1 -ExcludeTag Sweep -ResultPath .\testResults.xml
.EXAMPLE
    .\tests\Invoke-Tests.ps1 -Tag Contract -Part 2/3  # test dosyalarinin ikinci ucte biri (CI)
#>
[CmdletBinding()]
param(
    [string[]]$Tag,
    [string[]]$ExcludeTag,
    [string]$ResultPath,
    [string]$Part,
    [ValidateSet('None', 'Normal', 'Detailed', 'Diagnostic')][string]$Output = 'Normal'
)
$ErrorActionPreference = 'Stop'

$pester = Get-Module -ListAvailable -Name Pester | Where-Object { $_.Version -ge [version]'5.5.0' } |
    Sort-Object Version -Descending | Select-Object -First 1
if (-not $pester) {
    throw 'Pester 5.5 veya ustu gerekli. Kurulum: Install-Module Pester -MinimumVersion 5.5.0 -Scope CurrentUser -Force -SkipPublisherCheck'
}
Import-Module $pester.Path -Force

$testsDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$cfg = New-PesterConfiguration
$cfg.Run.Path = $testsDir
if ($Part) {
    Import-Module (Join-Path $testsDir 'TestHelpers.psm1') -Force
    $cfg.Run.Path = @((Get-M365TestFile -Part $Part).FullName)
}
$cfg.Run.PassThru = $true
$cfg.Output.Verbosity = $Output
if ($Tag) { $cfg.Filter.Tag = $Tag }
if ($ExcludeTag) { $cfg.Filter.ExcludeTag = $ExcludeTag }
if ($ResultPath) {
    $cfg.TestResult.Enabled = $true
    $cfg.TestResult.OutputFormat = 'NUnitXml'
    $cfg.TestResult.OutputPath = $ResultPath
}

Write-Host "Pester $($pester.Version) | PowerShell $($PSVersionTable.PSVersion) | Contract motoru: $(if ($env:M365_TEST_ENGINE) { $env:M365_TEST_ENGINE } else { 'powershell.exe' })" -ForegroundColor Cyan
$r = Invoke-Pester -Configuration $cfg
if ($r.PassedCount + $r.FailedCount -eq 0) { Write-Host 'Hic test calismadi.' -ForegroundColor Red; exit 1 }
if ($r.FailedCount -gt 0 -or $r.Result -ne 'Passed') { exit 1 }
exit 0
