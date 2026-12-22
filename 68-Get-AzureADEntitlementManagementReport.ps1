<#
====================================================================================
Script Name: 68-Get-AzureADEntitlementManagementReport.ps1
Description: Entra ID Yetkilendirme Yönetimi (Entitlement Management) erişim paketleri
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: EntitlementManagement.Read.All

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Gizli (hidden) paketleri dahil et")]
    [switch]$IncludeHidden,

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
Write-Host "Entra ID Entitlement Management Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('EntitlementManagement.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving access packages..." -ForegroundColor Cyan

try {
    $report = Get-M365AccessPackage -IncludeHidden:$IncludeHidden
}
catch {
    Write-Host "Error retrieving access packages: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving access packages: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$hiddenCount = $report.Summary.HiddenCount
$visibleCount = $report.Summary.VisibleCount
$catalogCount = $report.Summary.CatalogCount

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Entitlement Management Summary:" -ForegroundColor Green
    Write-Host "  Total access packages: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Visible: $visibleCount" -ForegroundColor White
    Write-Host "  Hidden: $hiddenCount" -ForegroundColor Yellow
    Write-Host "  Catalogs used: $catalogCount" -ForegroundColor White

    $emCols = @(
        @{ Name='DisplayName'; Label='Paket adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='IsHidden'; Label='Gizli' },
        @{ Name='CatalogName'; Label='Katalog' },
        @{ Name='CatalogId'; Label='Katalog kimliği' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='PackageId'; Label='Paket kimliği' }
    )
    $emSummary = @(
        @{ Label='Paket'; Value=$report.Rows.Count },
        @{ Label='Görünür'; Value=$visibleCount; Tone='ok' },
        @{ Label='Gizli'; Value=$hiddenCount; Tone='warn' },
        @{ Label='Katalog'; Value=$catalogCount; Tone='info' }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID Erişim Paketleri Raporu' `
        -Subtitle 'Yetkilendirme yönetimi paketleri, kataloglar ve görünürlük' `
        -BaseName 'Entra_Erisim_Paketleri' `
        -Columns $emCols -Summary $emSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsHidden = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No access packages found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
