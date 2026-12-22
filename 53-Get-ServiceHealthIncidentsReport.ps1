<#
.SYNOPSIS
    Microsoft 365 hizmet durumu olaylarını listeler.

.DESCRIPTION
    Hizmet kesintilerini (incident) ve bildirimleri (advisory) yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER IssueType
    Yalnızca kesinti (Incident) veya bildirim (Advisory). Varsayılan: All.

.PARAMETER Status
    Yalnızca süren (Active) veya çözülen (Resolved) olaylar. Varsayılan: All.

.PARAMETER DaysBack
    Son kaç günün olayları okunsun (1-3650). Varsayılan: 30.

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
    .\53-Get-ServiceHealthIncidentsReport.ps1 -IssueType Incident -Status Active

    Süren kesintileri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: ServiceHealth.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Incident","Advisory","All")]
    [string]$IssueType = "All",

    [Parameter(Mandatory=$false)]
    [ValidateSet("Active","Resolved","All")]
    [string]$Status = "All",

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 30,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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
Write-Host "Microsoft 365 Service Health Incidents Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('ServiceHealth.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365ServiceHealthIssue -IssueType $IssueType -Status $Status -DaysBack $DaysBack
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$incidentCount = $report.Summary.IncidentCount
$advisoryCount = $report.Summary.AdvisoryCount

if ($script:Results.Count -gt 0) {
    $activeCount = @($script:Results | Where-Object { -not $_.IsResolved }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Service Health Summary:" -ForegroundColor Green
    Write-Host "  Total Issues: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Incidents: $incidentCount" -ForegroundColor Red
    Write-Host "  Advisories: $advisoryCount" -ForegroundColor Yellow
    Write-Host "  Active Issues: $activeCount" -ForegroundColor Yellow

    $healthCols = @(
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Classification'; Label='Sınıflandırma' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='Service'; Label='Hizmet' },
        @{ Name='Feature'; Label='Özellik' },
        @{ Name='StartDateTime'; Label='Başlangıç' },
        @{ Name='EndDateTime'; Label='Bitiş' },
        @{ Name='LastModifiedDateTime'; Label='Son güncelleme' },
        @{ Name='ImpactDescription'; Label='Etki açıklaması' },
        @{ Name='Origin'; Label='Kaynak' },
        @{ Name='IsResolved'; Label='Çözüldü' },
        @{ Name='IssueId'; Label='Sorun kimliği' }
    )
    $healthSummary = @(
        @{ Label='Sorun'; Value=$script:Results.Count },
        @{ Label='Olay (Incident)'; Value=$incidentCount; Tone=$(if ($incidentCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Bildirim (Advisory)'; Value=$advisoryCount; Tone='info' },
        @{ Label='Aktif'; Value=$activeCount; Tone=$(if ($activeCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $healthNotes = @(
        "Son $DaysBack gün içindeki hizmet durumu olayları ve bildirimleri listelenmiştir.",
        'Aktif olayları Microsoft 365 admin center > Hizmet durumu üzerinden takip edin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Hizmet Durumu Raporu' `
        -Subtitle "Olaylar ve bildirimler — son $DaysBack gün" `
        -BaseName 'M365_Hizmet_Durumu' `
        -Columns $healthCols -Summary $healthSummary -Notes $healthNotes `
        -BadgeRules @{ Classification = @{ 'Incident' = 'bad'; 'Advisory' = 'info' }; IsResolved = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No service health issues found." -ForegroundColor Green
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
