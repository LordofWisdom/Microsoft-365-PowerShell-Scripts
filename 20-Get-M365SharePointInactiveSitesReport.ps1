<#
.SYNOPSIS
    Hareketsiz ve sahipsiz SharePoint sitelerini listeler.

.DESCRIPTION
    Eşik günden uzun süredir değişmeyen veya sahibi olmayan siteleri listeler. Diğer siteler raporda
    yer almaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER InactiveDays
    Bu kadar gündür değişmeyen site hareketsiz sayılır (1-3650). Varsayılan: 180.

.PARAMETER OrphanedOnly
    Yalnızca sahibi olmayan siteleri listeler.

.PARAMETER MinimumStorageGB
    Kullanımı bu değerin (GB) altındaki siteleri listelemez.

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
    .\20-Get-M365SharePointInactiveSitesReport.ps1 -InactiveDays 365 -MinimumStorageGB 10

    Bir yıldır değişmeyen, 10 GB ve üzeri siteleri listeler.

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
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 180,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

    [Parameter(Mandatory=$false)]
    [int]$MinimumStorageGB,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 SharePoint Inactive Sites Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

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
    $report = Get-M365SharePointInactiveSite -InactiveDays $InactiveDays -OrphanedOnly:$OrphanedOnly `
        -MinimumStorageGB $MinimumStorageGB
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$orphanedCount = $report.Summary.OrphanedCount

if ($script:Results.Count -gt 0) {
    $totalStorage = ($script:Results | Measure-Object -Property StorageUsedGB -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Inactive Sites Summary:" -ForegroundColor Green
    Write-Host "  Total Inactive/Orphaned Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Orphaned Sites: $orphanedCount" -ForegroundColor Red
    Write-Host "  Total Storage Used: $totalStorage GB" -ForegroundColor White

    $inactiveCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='LastModified'; Label='Son içerik değişikliği' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='StorageUsedGB'; Label='Kullanılan alan (GB)' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='Template'; Label='Şablon' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='LockState'; Label='Kilit durumu' },
        @{ Name='Status'; Label='Durum' }
    )
    $inactiveSummary = @(
        @{ Label='Site'; Value=$script:Results.Count },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Toplam alan (GB)'; Value=$totalStorage; Tone='info' }
    )
    $inactiveNotes = @(
        "Son $InactiveDays günden uzun süredir içeriği değişmeyen veya sahibi olmayan siteler listelenmiştir.",
        'Sahipsiz sitelere yeni sahip atayın; kullanılmayan siteleri arşivleyin veya kapatın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Hareketsiz Siteler Raporu' `
        -Subtitle "Hareketsiz (>$InactiveDays gün) ve sahipsiz site koleksiyonları" `
        -BaseName 'SharePoint_Hareketsiz_Siteler' `
        -Columns $inactiveCols -Summary $inactiveSummary -Notes $inactiveNotes `
        -BadgeRules @{ Status = @{ 'Orphaned' = 'bad'; 'Inactive' = 'warn'; 'Active' = 'ok' }; IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No inactive sites found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
