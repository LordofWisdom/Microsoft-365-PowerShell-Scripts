<#
.SYNOPSIS
    Duyarlılık etiketlerini ve yayın durumunu listeler.

.DESCRIPTION
    Etiketleri ve hangi ilkeyle yayımlandıklarını yazar. Etiketlerin ne kadar kullanıldığını okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER PublishedOnly
    Yalnızca yayımlanmış etiketleri listeler.

.PARAMETER IncludeUsageStats
    Kullanım verisi eklemez; rapora yalnızca bu verinin Purview'dan alınması gerektiğini anlatan bir
    not yazar.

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
    .\37-Get-M365SensitivityLabelsReport.ps1 -PublishedOnly

    Yayımlanmış etiketleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$PublishedOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeUsageStats,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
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
Write-Host "M365 Sensitivity Labels Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365SensitivityLabel -PublishedOnly:$PublishedOnly
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$labelTotal = $report.Summary.LabelTotal
$policiesFailed = $report.Summary.PoliciesFailed

if ($script:Results.Count -gt 0) {
    $publishedCount = @($script:Results | Where-Object { $_.IsPublished -is [bool] -and $_.IsPublished }).Count
    $encryptionUnknown = @($script:Results | Where-Object { $_.EncryptionEnabled -is [string] }).Count
    $encryptionCount = if ($encryptionUnknown -gt 0) { 'Bilinmiyor' } else { @($script:Results | Where-Object { $_.EncryptionEnabled -is [bool] -and $_.EncryptionEnabled }).Count }

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Sensitivity Labels Summary:" -ForegroundColor Green
    Write-Host "  Total Labels: $labelTotal" -ForegroundColor White
    Write-Host "  Published Labels: $(if ($policiesFailed) { 'okunamadı' } else { $publishedCount })" -ForegroundColor Green
    Write-Host "  Encryption Enabled: $encryptionCount" -ForegroundColor Cyan

    $labelCols = @(
        @{ Name='LabelName'; Label='Etiket adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='IsPublished'; Label='Yayınlandı' },
        @{ Name='PublishedBy'; Label='Yayınlandığı ilke' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='EncryptionEnabled'; Label='Şifreleme etkin' },
        @{ Name='ContentMarkingEnabled'; Label='İçerik işaretleme' },
        @{ Name='SiteAndGroupProtectionEnabled'; Label='Site/grup koruması' },
        @{ Name='ParentLabel'; Label='Üst etiket' },
        @{ Name='Tooltip'; Label='İpucu' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='ModifiedBy'; Label='Değiştiren' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='LabelId'; Label='Etiket kimliği' }
    )
    $labelSummary = @(
        @{ Label='Etiket'; Value=$script:Results.Count },
        @{ Label='Yayınlanan'; Value=$(if ($policiesFailed) { 'Okunamadı' } else { $publishedCount }); Tone=$(if ($policiesFailed) { 'warn' } else { 'ok' }) },
        @{ Label='Şifreleme'; Value=$encryptionCount; Tone='info' },
        @{ Label='Yayınlanmayan'; Value=$(if ($policiesFailed) { 'Okunamadı' } else { $script:Results.Count - $publishedCount }); Tone=$(if ($policiesFailed -or ($script:Results.Count - $publishedCount) -gt 0) { 'warn' } else { 'ok' }) }
    )
    $labelNotes = @(
        'Hassasiyet etiketlerini kurumsal bilgi koruma politikasına göre yapılandırın ve yayınlayın.',
        'Yayınlanmayan etiketler kullanıcılar tarafından uygulanamaz; yayın ilkelerini kontrol edin.'
    )
    if ($IncludeUsageStats) {
        $labelNotes += 'Not: Etiket bazında kullanım istatistikleri bu cmdlet setiyle doğrudan alınamaz; Microsoft Purview raporlarını kullanın.'
    }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Hassasiyet Etiketleri Raporu' `
        -Subtitle 'Hassasiyet etiketleri ve yayın durumu' `
        -BaseName 'M365_Hassasiyet_Etiketleri' `
        -Columns $labelCols -Summary $labelSummary -Notes $labelNotes `
        -BadgeRules @{ IsPublished = @{ 'True' = 'ok'; 'False' = 'warn' }; EncryptionEnabled = @{ 'True' = 'info'; 'False' = '' }; ContentMarkingEnabled = @{ 'True' = 'info'; 'False' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No labels found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
