<#
====================================================================================
Script Name: 07-Get-M365SharePointExternalSharingReport.ps1
Description: SharePoint Online external sharing and external user report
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
    [string]$SiteUrl,

    [Parameter(Mandatory=$false)]
    [ValidateSet("AnonymousAccess","Direct","All")]
    [string]$SharingLinkType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeOneDrive,

    [Parameter(Mandatory=$false, HelpMessage="SharePoint yönetici URL'si (or. https://contoso-admin.sharepoint.com). Boşsa otomatik bulunur.")]
    [string]$AdminUrl,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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
Write-Host "Microsoft 365 SharePoint External Sharing Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell", "Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to SharePoint Online
Write-Host "Connecting to SharePoint Online..." -ForegroundColor Cyan
try {
    Connect-M365SharePoint -AdminUrl $AdminUrl
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to SharePoint Online: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365SharePointExternalSharing -SiteUrl $SiteUrl -SharingLinkType $SharingLinkType `
        -IncludeOneDrive:$IncludeOneDrive
}
catch {
    Write-Host "Error retrieving sites or sharing information: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving sites or sharing information: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$results = $report.Rows
$anonymousLinksCount = $report.Summary.AnonymousLinksCount

# Export and display results
if ($results.Count -gt 0) {
    $highRisk = @($results | Where-Object { $_.RiskLevel -eq 'High' }).Count
    $directUsers = @($results | Where-Object { $_.ShareType -eq 'Doğrudan harici kullanıcı' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "External Sharing Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Sharing Entries Found: $($results.Count)" -ForegroundColor White
    Write-Host "  Sites with Anonymous Sharing Enabled: $anonymousLinksCount" -ForegroundColor Yellow
    Write-Host "  High Risk Configurations: $highRisk" -ForegroundColor Red
    Write-Host "  Direct External Users: $directUsers" -ForegroundColor White

    $shareCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SiteTitle'; Label='Site adı' },
        @{ Name='ShareType'; Label='Paylaşım türü' },
        @{ Name='ExternalUser'; Label='Harici kullanıcı' },
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='InvitedBy'; Label='Davet eden' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='AllowsAnonymous'; Label='Anonim izinli' },
        @{ Name='RiskLevel'; Label='Risk düzeyi' }
    )
    $shareSummary = @(
        @{ Label='Kayıt'; Value=$results.Count },
        @{ Label='Harici kullanıcı'; Value=$directUsers; Tone='info' },
        @{ Label='Anonim paylaşım açık site'; Value=$anonymousLinksCount; Tone=$(if ($anonymousLinksCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yüksek risk'; Value=$highRisk; Tone=$(if ($highRisk -gt 0) { 'bad' } else { 'ok' }) }
    )
    $shareNotes = @(
        'Anonim paylaşım bağlantılarını ve harici kullanıcı erişimlerini düzenli gözden geçirin.',
        'Not: Bağlantı bazında son kullanma tarihi SharePoint yönetim cmdlet''leriyle listelenemez; gerekiyorsa PnP PowerShell ile ayrıca denetleyin.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'SharePoint Harici Paylaşım Raporu' `
        -Subtitle 'Harici kullanıcılar ve anonim paylaşım yapılandırması' `
        -BaseName 'SharePoint_Harici_Paylasim' `
        -Columns $shareCols -Summary $shareSummary -Notes $shareNotes `
        -BadgeRules @{ ShareType = @{ 'Doğrudan harici kullanıcı' = 'warn'; 'Anonim paylaşım açık' = 'bad'; 'Okunamadı' = 'warn' }; RiskLevel = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Unknown' = 'warn' }; AllowsAnonymous = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No external sharing configurations found." -ForegroundColor Green
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
