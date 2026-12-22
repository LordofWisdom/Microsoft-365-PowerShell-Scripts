<#
====================================================================================
Script Name: 60-Get-ServicePrincipalPermissionsReport.ps1
Description: Service principal inventory and delegated/application permissions report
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
    [switch]$IncludeAppRoles,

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
Write-Host "Service Principal Permissions Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Application.Read.All','Directory.Read.All','DelegatedPermissionGrant.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365ServicePrincipalPermission -IncludeAppRoles:$IncludeAppRoles
}
catch {
    Write-Host "Error retrieving service principals: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving service principals: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$microsoftOwned = $report.Summary.MicrosoftOwned
$customOwned = $report.Summary.CustomOwned
$thirdPartyOwned = $report.Summary.ThirdPartyOwned
$unknownOwned = $report.Summary.UnknownOwned
$disabledCount = $report.Summary.DisabledCount
$withGrants = $report.Summary.WithGrants

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Service Principal Summary:" -ForegroundColor Green
    Write-Host "  Total Service Principals: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Microsoft-owned: $microsoftOwned" -ForegroundColor White
    Write-Host "  Own tenant apps: $customOwned" -ForegroundColor White
    Write-Host "  Third-party apps: $thirdPartyOwned" -ForegroundColor Yellow
    Write-Host "  Owner not reported: $unknownOwned" -ForegroundColor White
    Write-Host "  With delegated grants: $withGrants" -ForegroundColor Yellow
    Write-Host "  Disabled: $disabledCount" -ForegroundColor Red

    $spCols = @(
        @{ Name='DisplayName'; Label='Ad' },
        @{ Name='AppId'; Label='Uygulama kimliği' },
        @{ Name='ServicePrincipalType'; Label='Tür' },
        @{ Name='AccountEnabled'; Label='Etkin' },
        @{ Name='OwnerType'; Label='Sahip' },
        @{ Name='DelegatedGrantCount'; Label='Temsili izin sayısı' },
        @{ Name='DelegatedScopes'; Label='Temsili kapsamlar' },
        @{ Name='AppRoleCount'; Label='Uygulama rolü sayısı' },
        @{ Name='AppOwnerTenantId'; Label='Sahip kiracı kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' }
    )
    $spSummary = @(
        @{ Label='Servis sorumlusu'; Value=$report.Rows.Count },
        @{ Label='Kurum uygulaması'; Value=$customOwned; Tone='info' },
        @{ Label='Üçüncü taraf uygulama'; Value=$thirdPartyOwned; Tone=$(if ($thirdPartyOwned -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Sahibi bilinmiyor'; Value=$unknownOwned; Tone='info' },
        @{ Label='İzinli'; Value=$withGrants; Tone=$(if ($withGrants -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Servis Sorumlusu İzinleri Raporu' `
        -Subtitle 'Uygulama kimlikleri, temsili izinler ve uygulama rolleri' `
        -BaseName 'Servis_Sorumlusu_Izinleri' `
        -Columns $spCols -Summary $spSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' }; OwnerType = @{ 'Microsoft' = 'info'; 'Kurum' = 'ok'; 'Üçüncü taraf' = 'warn'; 'Bilinmiyor' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No service principals found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
