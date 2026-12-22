<#
====================================================================================
Script Name: 54-Get-HybridIdentityADConnectReport.ps1
Description: Entra ID Connect sync status and hybrid identity configuration report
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
    [switch]$ErrorsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeSyncDetails,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 7,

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
Write-Host "Hybrid Identity & Entra ID Connect Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.DirectoryManagement","Microsoft.Graph.Users","Microsoft.Graph.Groups")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Directory.Read.All','Organization.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365HybridIdentity -ErrorsOnly:$ErrorsOnly -IncludeSyncDetails:$IncludeSyncDetails -DaysBack $DaysBack
}
catch {
    Write-Host "Error retrieving AD Connect data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving AD Connect data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$syncErrorCount = $report.Summary.SyncErrorCount
$syncSuccessCount = $report.Summary.SyncSuccessCount
$usersFailed = $report.Summary.UsersFailed
$groupsFailed = $report.Summary.GroupsFailed
$directorySyncEnabled = $report.Summary.DirectorySyncEnabled
$lastDirSyncTime = $report.Summary.LastDirSyncTime

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Hybrid Identity Summary:" -ForegroundColor Green
    Write-Host "  Directory Sync Enabled: $directorySyncEnabled" -ForegroundColor White
    Write-Host "  Last Sync Time: $lastDirSyncTime" -ForegroundColor White
    Write-Host "  Total Synced Objects: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Objects with Sync Errors: $syncErrorCount" -ForegroundColor Red
    Write-Host "  Successfully Synced: $syncSuccessCount" -ForegroundColor Green

    if ($syncErrorCount -gt 0) {
        Write-Host "`nWARNING: Sync errors detected. Review immediately.`n" -ForegroundColor Red
    }

    $hybridCols = @(
        @{ Name='ObjectType'; Label='Nesne türü' },
        @{ Name='DisplayName'; Label='Ad' },
        @{ Name='UserPrincipalName'; Label='UPN' },
        @{ Name='OnPremisesSyncEnabled'; Label='Eşitleme etkin' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='HasSyncError'; Label='Eşitleme hatası' },
        @{ Name='SyncErrors'; Label='Hatalar' },
        @{ Name='OnPremisesDomainName'; Label='Alan adı' },
        @{ Name='OnPremisesSamAccountName'; Label='SAM hesabı' },
        @{ Name='OnPremisesDistinguishedName'; Label='DN' },
        @{ Name='ImmutableId'; Label='Immutable ID' }
    )
    $hybridSummary = @(
        @{ Label='Eşitleme etkin'; Value=$directorySyncEnabled; Tone=$(if ($directorySyncEnabled) { 'ok' } else { 'warn' }) },
        @{ Label='Son eşitleme'; Value=$(if ($lastDirSyncTime) { ([datetime](ConvertFrom-M365ServiceTime $lastDirSyncTime)).ToString('dd.MM.yyyy HH:mm') } else { 'N/A' }); Tone='info' },
        @{ Label='Nesne'; Value=$report.Rows.Count },
        @{ Label='Hatalı'; Value=$(if ($syncErrorCount -eq 0 -and ($usersFailed -or $groupsFailed)) { 'Okunamadı' } else { $syncErrorCount }); Tone=$(if ($syncErrorCount -gt 0) { 'bad' } elseif ($usersFailed -or $groupsFailed) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Hibrit Kimlik ve Entra ID Connect Raporu' `
        -Subtitle 'Dizin eşitleme durumu ve eşitlenen nesneler' `
        -BaseName 'Hibrit_Kimlik_EntraConnect' `
        -Columns $hybridCols -Summary $hybridSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ HasSyncError = @{ 'True' = 'bad'; 'False' = 'ok' }; ObjectType = @{ 'User' = 'info'; 'Group' = 'info'; 'DirectorySync' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No objects match the selected criteria (use -DaysBack to widen the window)." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
