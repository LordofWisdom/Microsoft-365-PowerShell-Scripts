<#
.SYNOPSIS
    SharePoint site koleksiyonlarını listeler.

.DESCRIPTION
    Siteleri alan kullanımı ve paylaşım ayarıyla yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER IncludeOneDrive
    OneDrive alanlarını da listeler.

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
    .\65-Get-SharePointSiteCollectionsReport.ps1

    OneDrive dışındaki siteleri listeler.

.EXAMPLE
    .\65-Get-SharePointSiteCollectionsReport.ps1 -AdminUrl https://contoso-admin.sharepoint.com -IncludeOneDrive

    OneDrive dahil bütün siteleri listeler.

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

Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
Write-Host "SharePoint Site Collections Report" -ForegroundColor Green
Write-Host "==================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell", "Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to SharePoint Online..." -ForegroundColor Cyan
try {
    Connect-M365SharePoint -AdminUrl $AdminUrl
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Connection failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365SharePointSite -IncludeOneDrive:$IncludeOneDrive
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $totalStorage = [math]::Round((($script:Results | Measure-Object -Property StorageUsedGB -Sum).Sum), 2)
    $oneDriveCount = @($script:Results | Where-Object { $_.IsOneDrive -eq $true }).Count
    $externalSharingCount = @($script:Results | Where-Object { $_.SharingCapability -and $_.SharingCapability -ne 'Disabled' }).Count

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "Summary:" -ForegroundColor Green
    Write-Host "  Total Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  OneDrive Sites: $oneDriveCount" -ForegroundColor White
    Write-Host "  External Sharing Enabled: $externalSharingCount" -ForegroundColor Yellow
    Write-Host "  Total Storage Used: $totalStorage GB" -ForegroundColor White

    $siteCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='Template'; Label='Şablon' },
        @{ Name='StorageUsedGB'; Label='Kullanılan (GB)' },
        @{ Name='StorageQuotaGB'; Label='Kota (GB)' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='LockState'; Label='Kilit durumu' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='LastModified'; Label='Son değişiklik' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='IsOneDrive'; Label='OneDrive' }
    )
    $siteSummary = @(
        @{ Label='Site'; Value=$script:Results.Count },
        @{ Label='OneDrive'; Value=$oneDriveCount; Tone='info' },
        @{ Label='Harici paylaşım'; Value=$externalSharingCount; Tone=$(if ($externalSharingCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Toplam alan (GB)'; Value=$totalStorage; Tone='info' }
    )
    $siteNotes = @(
        'Kullanılmayan veya kota sınırına yaklaşan site koleksiyonlarını gözden geçirin.',
        'OneDrive alanlarını da listelemek için -IncludeOneDrive parametresini kullanın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Site Koleksiyonları Raporu' `
        -Subtitle 'Site envanteri, alan kullanımı ve paylaşım yapılandırması' `
        -BaseName 'SharePoint_Site_Koleksiyonlari' `
        -Columns $siteCols -Summary $siteSummary -Notes $siteNotes `
        -BadgeRules @{ SharingCapability = @{ 'Disabled' = 'ok'; 'ExistingExternalUserSharingOnly' = 'info'; 'ExternalUserSharingOnly' = 'warn'; 'ExternalUserAndGuestSharing' = 'bad' }; LockState = @{ 'Unlock' = 'ok'; 'ReadOnly' = 'warn'; 'NoAccess' = 'bad' }; IsOneDrive = @{ 'True' = 'info'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No site collections found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
