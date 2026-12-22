<#
.SYNOPSIS
    SharePoint sitelerinin harici paylaşımını listeler.

.DESCRIPTION
    Sitelere eklenmiş harici kullanıcıları ve anonim bağlantıya izin veren siteleri listeler. Tek
    tek paylaşım bağlantılarını okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER SiteUrl
    Yalnızca bu siteyi inceler (sitenin tam adresi).

.PARAMETER SharingLinkType
    Direct yalnızca harici kullanıcıları, AnonymousAccess yalnızca anonim paylaşım ayarını listeler.
    Varsayılan: All.

.PARAMETER IncludeOneDrive
    OneDrive alanlarını da inceler. -SiteUrl verilirse kullanılmaz.

.PARAMETER AdminUrl
    SharePoint yönetim merkezi adresi (ör. https://contoso-admin.sharepoint.com). Verilmezse açık
    oturum kullanılır; oturum yoksa adres Microsoft Graph'ten bulunur, bulunamazsa sorulur.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.EXAMPLE
    .\07-Get-M365SharePointExternalSharingReport.ps1

    OneDrive dışındaki bütün siteleri inceler.

.EXAMPLE
    .\07-Get-M365SharePointExternalSharingReport.ps1 -SharingLinkType AnonymousAccess -IncludeOneDrive

    OneDrive dahil, anonim paylaşıma açık siteleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1
    Modüller: Microsoft.Graph.Authentication, Microsoft.Online.SharePoint.PowerShell
    Graph izinleri: kullanılmaz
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
