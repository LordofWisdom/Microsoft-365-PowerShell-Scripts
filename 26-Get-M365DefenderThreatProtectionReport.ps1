<#
====================================================================================
Script Name: 26-Get-M365DefenderThreatProtectionReport.ps1
Description: Microsoft Defender for Office 365 threat protection analytics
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
    [datetime]$StartDate = (Get-Date).AddDays(-30),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("SafeLinks","SafeAttachments","AntiPhish","All")]
    [string]$ProtectionType = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$RecipientAddress,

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
Write-Host "Microsoft Defender for Office 365 Threat Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate date range
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}

$dateRange = (New-TimeSpan -Start $StartDate -End $EndDate).Days
if ($dateRange -gt 90) {
    Write-Host "WARNING: Date range exceeds 90 days. Adjusting start date." -ForegroundColor Yellow
    $StartDate = (Get-Date).AddDays(-90)
}

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
Write-Host "  Protection Type: $ProtectionType`n" -ForegroundColor White

# Connect to Exchange Online
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365ThreatProtection -StartDate $StartDate -EndDate $EndDate -ProtectionType $ProtectionType `
        -RecipientAddress $RecipientAddress
}
catch {
    Stop-M365Script -Message "Error retrieving threat protection data: $_" -ErrorRecord $_
}
$script:Results = $report.Rows
$safeLinksCount = $report.Summary.SafeLinksCount
$safeAttachmentsCount = $report.Summary.SafeAttachmentsCount
$antiPhishCount = $report.Summary.AntiPhishCount

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Defender for Office 365 Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($script:Results.Count)" -ForegroundColor White
    
    if ($safeLinksCount -gt 0 -or $safeAttachmentsCount -gt 0 -or $antiPhishCount -gt 0) {
        Write-Host "  Safe Links Detections: $safeLinksCount" -ForegroundColor Yellow
        Write-Host "  Safe Attachments Detections: $safeAttachmentsCount" -ForegroundColor Yellow
        Write-Host "  Anti-Phish Detections: $antiPhishCount" -ForegroundColor Yellow
    }
    
    $defCols = @(
        @{ Name='DetectionTime'; Label='Algılama zamanı' },
        @{ Name='ProtectionType'; Label='Koruma türü' },
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='RecipientAddress'; Label='Alıcı' },
        @{ Name='SenderAddress'; Label='Gönderen' },
        @{ Name='Subject'; Label='Konu' },
        @{ Name='ThreatType'; Label='Tehdit türü' },
        @{ Name='Action'; Label='Eylem' },
        @{ Name='FileName'; Label='Dosya' },
        @{ Name='URL'; Label='URL' },
        @{ Name='DetectionMethod'; Label='Algılama yöntemi' },
        @{ Name='Verdict'; Label='Karar' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='AppliedTo'; Label='Uygulanan' },
        @{ Name='TrackClicks'; Label='Tıklamaları izle' },
        @{ Name='AllowClickThrough'; Label='Tıklamaya izin' },
        @{ Name='ScanUrls'; Label='URL tara' },
        @{ Name='EnableForInternalSenders'; Label='İç gönderenler için' },
        @{ Name='Redirect'; Label='Yönlendir' },
        @{ Name='RedirectAddress'; Label='Yönlendirme adresi' },
        @{ Name='EnableMailboxIntelligence'; Label='Posta kutusu zekası' },
        @{ Name='EnableSpoofIntelligence'; Label='Spoof zekası' },
        @{ Name='PhishThresholdLevel'; Label='Kimlik avı eşiği' },
        @{ Name='TargetedUserProtectionAction'; Label='Hedefli koruma eylemi' },
        @{ Name='RuleState'; Label='Kural durumu' }
    )
    $defSummary = @(
        @{ Label='Toplam kayıt'; Value=$script:Results.Count },
        @{ Label='Safe Links'; Value=$safeLinksCount; Tone='info' },
        @{ Label='Safe Attachments'; Value=$safeAttachmentsCount; Tone='warn' },
        @{ Label='Anti-Phish'; Value=$antiPhishCount; Tone='warn' }
    )
    $defNotes = @('Defender algılamalarını düzenli inceleyin ve ilkeleri ihtiyaca göre ayarlayın.',
        'İlke satırlarında öncelik ve kapsam, ilkeye bağlı kuraldan okunur. Hazır (preset) güvenlik ilkelerinin kuralları bu raporda okunmaz.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Defender for Office 365 Tehdit Koruması Raporu' `
        -Subtitle 'Safe Links / Safe Attachments / Anti-Phish algılamaları ve ilkeleri' `
        -BaseName 'M365_Defender_Tehdit_Korumasi' `
        -Columns $defCols -Summary $defSummary -Notes $defNotes `
        -BadgeRules @{ ProtectionType = @{ 'SafeLinks' = 'info'; 'SafeAttachments' = 'warn'; 'AntiPhish' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
elseif (@(Get-M365ReadError).Count -gt 0) {
    # Hicbir veri okunamadi: bos bir "temiz" rapor yerine hata ile dur.
    Stop-M365Script -Message "No threat protection data could be read: $((@(Get-M365ReadError) | ForEach-Object { $_.Source }) -join ', ')"
}
else {
    Write-Host "No threat protection data found for the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: Requires Microsoft Defender for Office 365 Plan 1 or 2." -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
