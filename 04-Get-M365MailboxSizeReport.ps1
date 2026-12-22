<#
====================================================================================
Script Name: 4-Get-M365MailboxSizeReport.ps1
Description: Comprehensive mailbox size, quota, and item count report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Retrieves mailbox size statistics for all mailbox types
• Shows current quota usage and limits
• Identifies mailboxes approaching quota limits
• Displays item counts and folder statistics
• Supports filtering by mailbox size threshold
• Generates capacity planning recommendations
• Exports detailed CSV reports with size trends
• MFA-compatible Exchange Online authentication with -UseRPSSession
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• ExchangeOnlineManagement module
• Exchange Administrator role

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")]
    [string]$MailboxType = "All",
    
    [Parameter(Mandatory=$false)]
    [int]$MinimumSizeGB,
    
    [Parameter(Mandatory=$false)]
    [switch]$QuotaWarningOnly,
    
    [Parameter(Mandatory=$false)]
    [int]$WarningPercentage = 90,
    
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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }
$ErrorActionPreference = "Stop"

# Initialize script variables

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Mailbox Size and Usage Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: ExchangeOnlineManagement modulunu guncelleyin." -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


try {
    $report = Get-M365MailboxSize -UserPrincipalName $UserPrincipalName -MailboxType $MailboxType `
        -MinimumSizeGB $MinimumSizeGB -QuotaWarningOnly:$QuotaWarningOnly -WarningPercentage $WarningPercentage
}
catch {
    Write-Host "Error retrieving mailboxes: $_" -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false | Out-Null
    Stop-M365Script -Message "Error retrieving mailboxes: $_" -Quiet -ErrorRecord $_
}
$results = $report.Rows
$totalSizeGB = $report.Summary.TotalSizeGB
$quotaWarnings = $report.Summary.QuotaWarnings

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mailbox Size Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Mailboxes Analyzed: $($results.Count)" -ForegroundColor White
    Write-Host "  Combined Mailbox Size: $([math]::Round($totalSizeGB, 2)) GB" -ForegroundColor White
    Write-Host "  Mailboxes with Quota Warnings: $quotaWarnings" -ForegroundColor Yellow
    Write-Host "  Average Mailbox Size: $([math]::Round(($totalSizeGB / $results.Count), 2)) GB" -ForegroundColor White
    Write-Host "  Largest Mailbox: $(($results | Sort-Object TotalItemSizeGB -Descending | Select-Object -First 1).TotalItemSizeGB) GB" -ForegroundColor White
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    # Display sample results
    Write-Host "Top 10 Largest Mailboxes:" -ForegroundColor Yellow
    $results | Sort-Object TotalItemSizeGB -Descending | Select-Object -First 10 | Format-Table DisplayName, PrimarySmtpAddress, TotalItemSizeGB, PercentUsed, QuotaStatus -AutoSize
    
    $mailboxCols = @(
        @{ Name = 'DisplayName';        Label = 'Ad' },
        @{ Name = 'PrimarySmtpAddress'; Label = 'E-posta adresi' },
        @{ Name = 'MailboxType';        Label = 'Posta kutusu türü' },
        @{ Name = 'TotalItemSizeGB';    Label = 'Boyut (GB)' },
        @{ Name = 'ItemCount';          Label = 'Öğe sayısı' },
        @{ Name = 'DeletedItemSizeGB';  Label = 'Silinmiş öğe (GB)' },
        @{ Name = 'DeletedItemCount';   Label = 'Silinmiş öğe sayısı' },
        @{ Name = 'MailboxQuotaGB';     Label = 'Kota (GB)' },
        @{ Name = 'PercentUsed';        Label = 'Kota kullanımı (%)' },
        @{ Name = 'QuotaStatus';        Label = 'Kota durumu' },
        @{ Name = 'LastLogonTime';      Label = 'Son oturum' },
        @{ Name = 'LastUserActionTime'; Label = 'Son kullanıcı işlemi' },
        @{ Name = 'Database';           Label = 'Veritabanı' }
    )
    $mailboxSummary = @(
        @{ Label = 'Analiz edilen posta kutusu'; Value = $results.Count },
        @{ Label = 'Toplam boyut (GB)';          Value = [math]::Round($totalSizeGB, 2) },
        @{ Label = 'Ortalama boyut (GB)';        Value = [math]::Round(($totalSizeGB / $results.Count), 2) },
        @{ Label = 'Kota uyarısı olan';          Value = $quotaWarnings; Tone = $(if ($quotaWarnings -gt 0) { 'warn' } else { 'ok' }) }
    )
    $null = Export-M365Report -Data @($results | Sort-Object TotalItemSizeGB -Descending) `
        -Title 'Exchange Online Posta Kutusu Boyut Raporu' `
        -Subtitle 'Posta kutuları büyükten küçüğe sıralıdır' `
        -BaseName 'M365_Posta_Kutusu_Boyutlari' `
        -Columns $mailboxCols -Summary $mailboxSummary `
        -BadgeRules @{ QuotaStatus = @{ 'OK' = 'ok'; 'Warning' = 'warn'; 'Critical' = 'bad' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No mailboxes found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "Script completed successfully.`n" -ForegroundColor Green
