<#
====================================================================================
Script Name: 71-Get-CloudAppSecurityReport.ps1
Description: Microsoft Defender for Cloud Apps uyarıları (Graph security/alerts_v2)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: SecurityAlert.Read.All (v1.0 security/alerts_v2, en az yetki)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Uyarı durumu filtresi")]
    [ValidateSet("All","new","inProgress","resolved","dismissed")]
    [string]$AlertStatus = "All",

    [Parameter(Mandatory=$false, HelpMessage="Bu günden eski uyarıları getir")]
    [ValidateRange(1, 365)]
    [int]$Days = 30,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
    [switch]$Disconnect
)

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
Write-Host "Microsoft Defender for Cloud Apps Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('SecurityAlert.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365CloudAppAlert -AlertStatus $AlertStatus -Days $Days
}
catch {
    Write-Host "Error retrieving alerts: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving alerts: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $high = @($script:Results | Where-Object { $_.Severity -in @('high','critical') }).Count
    $new = @($script:Results | Where-Object { $_.Status -eq 'new' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Cloud App Security Summary:" -ForegroundColor Green
    Write-Host "  Total alerts: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  High/Critical: $high" -ForegroundColor Red
    Write-Host "  New: $new" -ForegroundColor Yellow

    $casCols = @(
        @{ Name='Title'; Label='Uyarı başlığı' },
        @{ Name='Severity'; Label='Önem' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='Category'; Label='Kategori' },
        @{ Name='DetectionSource'; Label='Tespit kaynağı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastUpdatedDateTime'; Label='Son güncelleme' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='AlertId'; Label='Uyarı kimliği' }
    )
    $casSummary = @(
        @{ Label='Uyarı'; Value=$script:Results.Count },
        @{ Label='Yüksek/Kritik'; Value=$high; Tone=$(if ($high -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yeni'; Value=$new; Tone=$(if ($new -gt 0) { 'warn' } else { 'ok' }) }
    )
    $casNotes = @(
        'Cloud App Security uyarıları Graph v1.0 security/alerts_v2 üzerinden (serviceSource = microsoftDefenderForCloudApps) okunur; bulut uygulama envanteri MDA portalındadır.',
        'Gölge BT (shadow IT) ve riskli OAuth uygulamaları için uygulama denetimi ilkelerini gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Defender for Cloud Apps Uyarı Raporu' `
        -Subtitle "Son $Days gün içindeki bulut uygulama güvenliği uyarıları" `
        -BaseName 'Cloud_Apps_Uyarilari' `
        -Columns $casCols -Summary $casSummary -Notes $casNotes `
        -BadgeRules @{
            Severity = @{ 'high' = 'bad'; 'critical' = 'bad'; 'medium' = 'warn'; 'low' = 'info' }
            Status = @{ 'new' = 'warn'; 'inProgress' = 'info'; 'resolved' = 'ok'; 'dismissed' = '' }
        } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Cloud App Security alerts found in the selected period." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
