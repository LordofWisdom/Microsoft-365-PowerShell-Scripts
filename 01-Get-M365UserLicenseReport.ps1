<#
====================================================================================
Script Name: 1-Get-M365UserLicenseReport.ps1
Description: Comprehensive Microsoft 365 user license assignment and usage report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Retrieves all licensed users across the Microsoft 365 tenant
• Displays detailed license SKU assignments per user
• Shows enabled/disabled service plans within each license
• Exports friendly license names (E3, E5, F3, etc.)
• Supports filtering by license type or user
• Includes license cost estimation capabilities
• Generates timestamped CSV reports
• MFA-compatible authentication
• NO API calls inside loops (uses hashtable lookups)
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• Microsoft.Graph.Users module
• Microsoft.Graph.Identity.DirectoryManagement module
• User.Read.All permission
• LicenseAssignment.Read.All permission

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Specific user to query")]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false, HelpMessage="Filter by license: SKU GUID (SkuId) or SkuPartNumber (e.g. SPE_E5)")]
    [string]$LicenseSkuId,

    [Parameter(Mandatory=$false, HelpMessage="Include disabled user accounts")]
    [switch]$IncludeDisabledUsers,

    [Parameter(Mandatory=$false, HelpMessage="Show service plans for each license")]
    [switch]$ShowServicePlans,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
$ErrorActionPreference = "Stop"

# Initialize script variables

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 User License Report Generator" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
Write-Host "Validating required modules..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Users", "Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host ""

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("User.Read.All", "LicenseAssignment.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365UserLicense -UserPrincipalName $UserPrincipalName -LicenseSkuId $LicenseSkuId -IncludeDisabledUsers:$IncludeDisabledUsers -ShowServicePlans:$ShowServicePlans
}
catch {
    Write-Host "Error retrieving or processing users: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Processing Users" -Completed
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error retrieving or processing users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$disabledWithLicense = $report.Summary.DisabledWithLicense

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Assignment Summary:" -ForegroundColor Green
    Write-Host "  Total License Assignments: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($report.Rows | Select-Object -Unique UserPrincipalName).Count)" -ForegroundColor White
    Write-Host "  Unique License Types: $(@($report.Rows | Select-Object -Unique LicenseSKU).Count)" -ForegroundColor White

    # License breakdown
    Write-Host "`n  Assignments by License Type:" -ForegroundColor Cyan
    $report.Rows | Group-Object LicenseName | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }


    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $report.Rows | Select-Object -First 10 |
        Format-Table DisplayName, UserPrincipalName, LicenseName, AccountEnabled -AutoSize

    $licenseCols = @(
        @{ Name = 'DisplayName';       Label = 'Ad Soyad' },
        @{ Name = 'UserPrincipalName'; Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'AccountEnabled';    Label = 'Hesap aktif' },
        @{ Name = 'LicenseName';       Label = 'Lisans' },
        @{ Name = 'LicenseSKU';        Label = 'Lisans kodu (SKU)' },
        @{ Name = 'ConsumedUnits';     Label = 'Kullanılan adet' },
        @{ Name = 'TotalUnits';        Label = 'Toplam adet' },
        @{ Name = 'AvailableUnits';    Label = 'Boş adet' }
    )
    if ($ShowServicePlans) { $licenseCols += @{ Name = 'ServicePlans'; Label = 'Hizmet planları' } }

    $licenseSummary = @(
        @{ Label = 'Toplam lisans ataması'; Value = $report.Rows.Count },
        @{ Label = 'Lisanslı kullanıcı';    Value = @($report.Rows | Select-Object -ExpandProperty UserPrincipalName -Unique).Count },
        @{ Label = 'Farklı lisans türü';    Value = @($report.Rows | Select-Object -ExpandProperty LicenseSKU -Unique).Count },
        @{ Label = 'Devre dışı hesapta lisans'; Value = $disabledWithLicense; Tone = $(if ($disabledWithLicense -gt 0) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Kullanıcı Lisans Raporu' `
        -Subtitle 'Kullanıcılara atanmış lisanslar ve kullanım durumu' `
        -BaseName 'M365_Lisans_Raporu' `
        -Columns $licenseCols -Summary $licenseSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo licensed users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
