<#
.SYNOPSIS
    OneDrive alanlarının kota kullanımını ve hareketsizliğini listeler.

.DESCRIPTION
    Her OneDrive alanının boyutunu, kotasını ve son değişiklik tarihini yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcıyı raporlar (ör. ad.soyad@contoso.com). Biçimi bağlanmadan önce denetlenir.

.PARAMETER MinimumStorageGB
    Kullanımı bu değerin (GB) altındaki alanları listelemez.

.PARAMETER InactiveDays
    Bu kadar gündür değişmeyen alan hareketsiz sayılır (1-3650). Varsayılan: 90.

.PARAMETER InactiveSitesOnly
    Yalnızca hareketsiz alanları listeler.

.PARAMETER OverQuotaOnly
    Yalnızca kotasını aşan alanları listeler.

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
    .\06-Get-M365OneDriveUsageReport.ps1 -InactiveSitesOnly -InactiveDays 180

    180 gündür değişmeyen OneDrive alanlarını listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1
    Modüller: Microsoft.Graph.Authentication, Microsoft.Graph.Users,
        Microsoft.Online.SharePoint.PowerShell
    Graph izinleri: User.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false)]
    [int]$MinimumStorageGB,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$InactiveSitesOnly,

    [Parameter(Mandatory=$false)]
    [switch]$OverQuotaOnly,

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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 OneDrive Usage Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell","Microsoft.Graph.Users","Microsoft.Graph.Authentication")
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

# Also connect to Microsoft Graph for user details
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('User.Read.All')
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


try {
    $report = Get-M365OneDriveUsage -UserPrincipalName $UserPrincipalName -MinimumStorageGB $MinimumStorageGB `
        -InactiveDays $InactiveDays -InactiveSitesOnly:$InactiveSitesOnly -OverQuotaOnly:$OverQuotaOnly
}
catch {
    Write-Host "Error retrieving OneDrive sites: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving OneDrive sites: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$results = $report.Rows
$totalStorageGB = $report.Summary.TotalStorageGB
$totalUsedGB = $report.Summary.TotalUsedGB
$inactiveCount = $report.Summary.InactiveCount
$overQuotaCount = $report.Summary.OverQuotaCount

# Export and display results
if ($results.Count -gt 0) {
    $avgStorage = if ($results.Count -gt 0) { [math]::Round(($totalUsedGB / $results.Count), 2) } else { 0 }

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "OneDrive Usage Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total OneDrive Sites: $($results.Count)" -ForegroundColor White
    Write-Host "  Total Storage Allocated: $([math]::Round($totalStorageGB, 2)) GB" -ForegroundColor White
    Write-Host "  Total Storage Used: $([math]::Round($totalUsedGB, 2)) GB" -ForegroundColor White
    Write-Host "  Average Storage Per Site: $avgStorage GB" -ForegroundColor White
    Write-Host "  Inactive Sites (>$InactiveDays days): $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Sites Over Quota: $overQuotaCount" -ForegroundColor Red

    $odCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='Owner'; Label='Sahip (UPN)' },
        @{ Name='AccountEnabled'; Label='Hesap etkin' },
        @{ Name='SiteUrl'; Label='OneDrive URL' },
        @{ Name='StorageUsedGB'; Label='Kullanılan (GB)' },
        @{ Name='StorageQuotaGB'; Label='Kota (GB)' },
        @{ Name='PercentUsed'; Label='Kullanım %' },
        @{ Name='LastModifiedDate'; Label='Son değişiklik' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='IsOverQuota'; Label='Kota aşımı' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='Status'; Label='Durum' }
    )
    $odSummary = @(
        @{ Label='OneDrive'; Value=$results.Count },
        @{ Label='Kullanılan (GB)'; Value=[math]::Round($totalUsedGB, 2); Tone='info' },
        @{ Label='Hareketsiz'; Value=$inactiveCount; Tone=$(if ($inactiveCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Kota aşımı'; Value=$overQuotaCount; Tone=$(if ($overQuotaCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $odNotes = @(
        "Son $InactiveDays günden uzun süredir değişmeyen OneDrive alanları hareketsiz sayılır.",
        'Kullanıcı ayrıldıysa OneDrive içeriğini yöneticiye devredin; kota aşımı olan alanları büyütün veya temizleyin.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'OneDrive Kullanım ve Depolama Raporu' `
        -Subtitle "OneDrive alanları, kota kullanımı ve hareketsizlik (>$InactiveDays gün)" `
        -BaseName 'OneDrive_Kullanim' `
        -Columns $odCols -Summary $odSummary -Notes $odNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'ok'; 'Inactive' = 'warn'; 'Over Quota' = 'bad' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' }; IsOverQuota = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No OneDrive sites found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
