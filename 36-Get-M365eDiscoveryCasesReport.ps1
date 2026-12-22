<#
====================================================================================
Script Name: 36-Get-M365eDiscoveryCasesReport.ps1
Description: eDiscovery cases, members, searches, and holds report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Active","Closed","All")]
    [string]$CaseStatus = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeHolds,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "M365 eDiscovery Cases Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365EDiscoveryCase -CaseStatus $CaseStatus -IncludeHolds:$IncludeHolds
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$caseTotal = $report.Summary.CaseTotal
$activeCount = $report.Summary.ActiveCount
$closedCount = $report.Summary.ClosedCount

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "eDiscovery Summary:" -ForegroundColor Green
    Write-Host "  Total Cases: $caseTotal" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor Green
    Write-Host "  Closed: $closedCount" -ForegroundColor Yellow
    Write-Host "  Total Searches: $(($script:Results | Measure-Object -Property SearchCount -Sum).Sum)" -ForegroundColor White

    if ($IncludeHolds) {
        Write-Host "  Total Holds: $(($script:Results | Measure-Object -Property HoldCount -Sum).Sum)" -ForegroundColor Cyan
    }

    $edCols = @(
        @{ Name='CaseName'; Label='Dava adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='CaseType'; Label='Dava türü' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ClosedDateTime'; Label='Kapanma' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='SearchCount'; Label='Arama sayısı' },
        @{ Name='HoldCount'; Label='Bekletme sayısı' },
        @{ Name='Holds'; Label='Bekletmeler' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='CaseId'; Label='Dava kimliği' }
    )
    $edSummary = @(
        @{ Label='Dava'; Value=$script:Results.Count },
        @{ Label='Aktif'; Value=$activeCount; Tone=$(if ($activeCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Kapalı'; Value=$closedCount; Tone='info' },
        @{ Label='Arama'; Value=($script:Results | Measure-Object -Property SearchCount -Sum).Sum; Tone='info' }
    )
    $edNotes = @(
        'eDiscovery davaları, bekletmeleri ve aramaları yasal/uyumluluk süreçleri için kritiktir; erişimi sınırlı tutun.',
        'Aktif bekletmeler saklama süresini uzatabilir; kapatılan davalarda gereksiz bekletmeleri kaldırın.',
        'Rapor eDiscovery Standard ve Premium davalarını kapsar. Arama sayısı yalnızca Standard davalarda okunabilir; Premium davalarda boş kalır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 eDiscovery Davaları Raporu' `
        -Subtitle 'Davalar, üyeler, aramalar ve isteğe bağlı bekletmeler' `
        -BaseName 'M365_eDiscovery_Davalari' `
        -Columns $edCols -Summary $edSummary -Notes $edNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'warn'; 'Closed' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No cases found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
