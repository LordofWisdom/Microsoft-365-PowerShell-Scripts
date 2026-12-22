<#
====================================================================================
Script Name: 13-Get-M365GuestUsersAuditReport.ps1
Description: Guest user access and activity audit report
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
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeGroupMemberships,

    [Parameter(Mandatory=$false)]
    [switch]$InactiveOnly,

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
Write-Host "Guest User Access and Activity Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation
$requiredModules = @("Microsoft.Graph.Users")
if ($IncludeGroupMemberships) {
    $requiredModules += "Microsoft.Graph.Groups"
}

try {
    Assert-M365Modules -Modules $requiredModules
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('User.Read.All','AuditLog.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving guest users..." -ForegroundColor Cyan

try {
    $report = Get-M365GuestUser -InactiveDays $InactiveDays -IncludeGroupMemberships:$IncludeGroupMemberships -InactiveOnly:$InactiveOnly
}
catch {
    Write-Host "Error retrieving guest users: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving guest users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
$guestTotal = $report.Summary.GuestTotal
$inactiveCount = $report.Summary.InactiveCount
$disabledCount = $report.Summary.DisabledCount
if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Guest User Summary:" -ForegroundColor Green
    Write-Host "  Total Guests: $guestTotal" -ForegroundColor White
    Write-Host "  Guests in Report: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Inactive Guests (>$InactiveDays days): $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Disabled Guests: $disabledCount" -ForegroundColor Red

    $guestCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='Mail'; Label='E-posta' },
        @{ Name='CompanyName'; Label='Şirket' },
        @{ Name='AccountEnabled'; Label='Hesap etkin' },
        @{ Name='ExternalUserState'; Label='Davet durumu' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastSignInDateTime'; Label='Son oturum açma' },
        @{ Name='DaysSinceSignIn'; Label='Oturumdan gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='GroupCount'; Label='Grup sayısı' },
        @{ Name='Groups'; Label='Gruplar' },
        @{ Name='UserId'; Label='Kullanıcı kimliği' }
    )
    $guestSummary = @(
        @{ Label='Konuk'; Value=$guestTotal },
        @{ Label='Rapordaki'; Value=$report.Rows.Count; Tone='info' },
        @{ Label='Hareketsiz'; Value=$inactiveCount; Tone=$(if ($inactiveCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Konuk Kullanıcı Denetim Raporu' `
        -Subtitle "Konuk hesaplar, son oturum açma ve üyelikler (>$InactiveDays gün eşiği)" `
        -BaseName 'M365_Konuk_Kullanicilar' `
        -Columns $guestCols -Summary $guestSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' }; ExternalUserState = @{ 'Accepted' = 'ok'; 'PendingAcceptance' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No guest users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
