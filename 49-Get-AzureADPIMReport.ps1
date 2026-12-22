<#
====================================================================================
Script Name: 49-Get-AzureADPIMReport.ps1
Description: Entra ID Privileged Identity Management (PIM) rol atamaları
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izinleri: RoleManagement.Read.Directory, Directory.Read.All

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Atama türü filtresi")]
    [ValidateSet("All","Active","Eligible")]
    [string]$AssignmentType = "All",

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
Write-Host "Entra ID PIM Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('RoleManagement.Read.Directory','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving role definitions and PIM assignments..." -ForegroundColor Cyan

try {
    $report = Get-M365PimAssignment -AssignmentType $AssignmentType
}
catch {
    Write-Host "Error retrieving PIM data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving PIM data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$activeCount = $report.Summary.ActiveCount
$eligibleCount = $report.Summary.EligibleCount
$permanent = $report.Summary.Permanent

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "PIM Summary:" -ForegroundColor Green
    Write-Host "  Total assignments: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor White
    Write-Host "  Eligible: $eligibleCount" -ForegroundColor White
    Write-Host "  Kalıcı (bitiş yok): $permanent" -ForegroundColor Yellow

    $pimCols = @(
        @{ Name='PrincipalName'; Label='Asıl (principal)' },
        @{ Name='PrincipalUPN'; Label='UPN' },
        @{ Name='PrincipalType'; Label='Asıl türü' },
        @{ Name='RoleName'; Label='Rol' },
        @{ Name='AssignmentType'; Label='Atama türü' },
        @{ Name='MemberType'; Label='Üye türü' },
        @{ Name='ActivationType'; Label='Aktif atama türü' },
        @{ Name='StartDateTime'; Label='Başlangıç' },
        @{ Name='EndDateTime'; Label='Bitiş' },
        @{ Name='DirectoryScopeId'; Label='Dizin kapsamı' },
        @{ Name='AssignmentId'; Label='Atama kimliği' }
    )
    $pimSummary = @(
        @{ Label='Atama'; Value=$report.Rows.Count },
        @{ Label='Aktif'; Value=$activeCount; Tone='info' },
        @{ Label='Uygun (eligible)'; Value=$eligibleCount; Tone='ok' },
        @{ Label='Kalıcı'; Value=$permanent; Tone=$(if ($permanent -gt 0) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID PIM Rol Atamaları Raporu' `
        -Subtitle 'Aktif ve uygun (eligible) ayrıcalıklı rol atamaları' `
        -BaseName 'Entra_PIM_Atamalari' `
        -Columns $pimCols -Summary $pimSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{
            AssignmentType = @{ 'Active' = 'info'; 'Eligible' = 'ok' }
            ActivationType = @{ 'Assigned' = 'info'; 'Activated' = 'warn' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No PIM assignments found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
