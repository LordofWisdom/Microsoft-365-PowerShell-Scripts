<#
====================================================================================
Script Name: 63-Get-AzureADAccessReviewsReport.ps1
Description: Entra ID access review definitions report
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
    [ValidateSet("NotStarted","InProgress","Completed","Applied","All")]
    [string]$Status = "All",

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
Write-Host "Entra ID Access Reviews Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('AccessReview.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365AccessReview -Status $Status
}
catch {
    Write-Host "Error retrieving access reviews: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving access reviews: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$inProgress = $report.Summary.InProgress
$completed = $report.Summary.Completed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Access Reviews Summary:" -ForegroundColor Green
    Write-Host "  Total Reviews: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  In Progress: $inProgress" -ForegroundColor Yellow
    Write-Host "  Completed: $completed" -ForegroundColor Green

    $arCols = @(
        @{ Name='ReviewName'; Label='İnceleme adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='ScopeQuery'; Label='Kapsam sorgusu' },
        @{ Name='ReviewerCount'; Label='İnceleyici sayısı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='ReviewId'; Label='İnceleme kimliği' }
    )
    $arSummary = @(
        @{ Label='İnceleme'; Value=$report.Rows.Count },
        @{ Label='Devam eden'; Value=$inProgress; Tone=$(if ($inProgress -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Tamamlanan'; Value=$completed; Tone='ok' }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID Erişim Gözden Geçirmeleri Raporu' `
        -Subtitle 'Erişim incelemesi tanımları, durumları ve kapsamları' `
        -BaseName 'Entra_Erisim_Gozden_Gecirmeleri' `
        -Columns $arCols -Summary $arSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ Status = @{ 'NotStarted' = 'info'; 'InProgress' = 'warn'; 'Completed' = 'ok'; 'Applied' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No access reviews found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
