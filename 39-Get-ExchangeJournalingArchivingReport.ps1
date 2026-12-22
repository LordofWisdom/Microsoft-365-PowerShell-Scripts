<#
====================================================================================
Script Name: 39-Get-ExchangeJournalingArchivingReport.ps1
Description: Exchange Online journaling rules and in-place archiving configuration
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
    [switch]$IncludeArchiveMailboxes,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowJournalingRules,
    
    [Parameter(Mandatory=$false)]
    [switch]$ArchiveEnabledOnly,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("All","Internal","External","Global")]
    [string]$JournalScope = "All",
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Exchange Online Journaling and Archiving Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365JournalArchive -IncludeArchiveMailboxes:$IncludeArchiveMailboxes `
        -ShowJournalingRules:$ShowJournalingRules -ArchiveEnabledOnly:$ArchiveEnabledOnly -JournalScope $JournalScope
}
catch {
    Stop-M365Script -Message "Error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows
$journalingRuleCount = $report.Summary.JournalingRuleCount
$archiveEnabledCount = $report.Summary.ArchiveEnabledCount
$autoExpandingCount = $report.Summary.AutoExpandingCount

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Journaling and Archiving Summary:" -ForegroundColor Green
    
    if ($ShowJournalingRules) {
        Write-Host "  Total Journaling Rules: $journalingRuleCount" -ForegroundColor White
        Write-Host "  Enabled Rules: $(@($script:Results | Where-Object { $_.Type -eq 'JournalingRule' -and $_.Enabled -eq $true }).Count)" -ForegroundColor Green
        Write-Host "  Disabled Rules: $(@($script:Results | Where-Object { $_.Type -eq 'JournalingRule' -and $_.Enabled -eq $false }).Count)" -ForegroundColor Yellow
    }
    
    if ($IncludeArchiveMailboxes) {
        Write-Host "  Total Mailboxes Analyzed: $(@($script:Results | Where-Object { $_.Type -eq 'ArchiveMailbox' }).Count)" -ForegroundColor White
        Write-Host "  Archive Enabled Mailboxes: $archiveEnabledCount" -ForegroundColor Green
        Write-Host "  Auto-Expanding Archives: $autoExpandingCount" -ForegroundColor Cyan
    }
    
    $jCols = @(
        @{ Name='Type'; Label='Tür' },
        @{ Name='Name'; Label='Ad' },
        @{ Name='UserPrincipalName'; Label='UPN' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Scope'; Label='Kapsam' },
        @{ Name='Recipient'; Label='Alıcı' },
        @{ Name='JournalEmailAddress'; Label='Günlük e-posta adresi' },
        @{ Name='FullReport'; Label='Tam rapor' },
        @{ Name='LawfulInterception'; Label='Yasal dinleme' },
        @{ Name='ExpiryDate'; Label='Sona erme' },
        @{ Name='ArchiveEnabled'; Label='Arşiv etkin' },
        @{ Name='ArchiveStatus'; Label='Arşiv durumu' },
        @{ Name='ArchiveSize'; Label='Arşiv boyutu' },
        @{ Name='ArchiveQuota'; Label='Arşiv kotası' },
        @{ Name='ArchiveWarningQuota'; Label='Uyarı kotası' },
        @{ Name='AutoExpandingArchive'; Label='Otomatik genişleyen arşiv' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' }
    )
    $jSummary = @(
        @{ Label='Rapordaki kayıt'; Value=$script:Results.Count },
        @{ Label='Günlükleme kuralı'; Value=$journalingRuleCount; Tone='info' },
        @{ Label='Arşiv etkin kutu'; Value=$archiveEnabledCount; Tone='ok' },
        @{ Label='Otomatik genişleyen'; Value=$autoExpandingCount; Tone='info' }
    )
    $jNotes = @('Günlükleme ve arşivleme düzenleyici uyumluluk için kritiktir; ayarları düzenli doğrulayın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Günlükleme ve Arşivleme Raporu' `
        -Subtitle 'Günlükleme kuralları ve yerinde arşiv yapılandırması' `
        -BaseName 'Exchange_Gunlukleme_Arsivleme' `
        -Columns $jCols -Summary $jSummary -Notes $jNotes `
        -BadgeRules @{ Type = @{ 'JournalingRule' = 'info'; 'ArchiveMailbox' = 'info' }; ArchiveEnabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No journaling rules or archive mailboxes found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
