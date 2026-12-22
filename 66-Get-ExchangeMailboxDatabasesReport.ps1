<#
.SYNOPSIS
    Posta kutularının veritabanlarına dağılımını listeler.

.DESCRIPTION
    Her veritabanındaki posta kutusu sayısını yazar. Exchange Online'da veritabanlarını Microsoft
    yönetir; rapor bilgi amaçlıdır.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER ArchiveOnly
    Yalnızca arşivi açık posta kutularını sayar.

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
    .\66-Get-ExchangeMailboxDatabasesReport.ps1 -ArchiveOnly

    Arşivi açık posta kutularının dağılımını raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca arşivi etkin posta kutuları sayılsın")]
    [switch]$ArchiveOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Exchange oturumunu kapat")]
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
Write-Host "Exchange Online Mailbox Distribution Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    $null = Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365MailboxDatabase -ArchiveOnly:$ArchiveOnly
}
catch {
    Write-Host "Error retrieving mailboxes: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving mailboxes: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $totalMailboxes = ($script:Results | Measure-Object -Property MailboxCount -Sum).Sum
    $totalArchive = ($script:Results | Measure-Object -Property ArchiveEnabledCount -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mailbox Distribution Summary:" -ForegroundColor Green
    Write-Host "  Databases: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Total mailboxes: $totalMailboxes" -ForegroundColor White
    Write-Host "  Archive enabled: $totalArchive" -ForegroundColor White

    $mbxCols = @(
        @{ Name='Database'; Label='Veritabanı' },
        @{ Name='MailboxCount'; Label='Posta kutusu' },
        @{ Name='UserMailboxCount'; Label='Kullanıcı' },
        @{ Name='SharedMailboxCount'; Label='Paylaşılan' },
        @{ Name='OtherMailboxCount'; Label='Diğer' },
        @{ Name='ArchiveEnabledCount'; Label='Arşiv etkin' },
        @{ Name='AutoExpandingArchiveCount'; Label='Otomatik genişleyen arşiv' }
    )
    $mbxSummary = @(
        @{ Label='Veritabanı'; Value=$script:Results.Count },
        @{ Label='Posta kutusu'; Value=$totalMailboxes; Tone='info' },
        @{ Label='Arşiv'; Value=$totalArchive; Tone='ok' }
    )
    $mbxNotes = @(
        'Exchange Online bulut mimarisinde fiziksel veritabanı yönetimi Microsoft tarafından yapılır; bu rapor posta kutusu yerleşimini özetler.',
        'Arşiv etkin kullanıcı oranını ve otomatik genişleyen arşiv kullanımını düzenli izleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Posta Kutusu Dağılımı Raporu' `
        -Subtitle 'Posta kutularının veritabanı yerleşimi ve arşiv durumu' `
        -BaseName 'Exchange_PostaKutusu_Dagilimi' `
        -Columns $mbxCols -Summary $mbxSummary -Notes $mbxNotes `
        -BadgeRules @{ ArchiveEnabledCount = @{ '0' = '' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mailboxes found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
