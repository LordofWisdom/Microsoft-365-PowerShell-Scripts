<#
.SYNOPSIS
    Defender saldırı simülasyonlarını listeler.

.DESCRIPTION
    Saldırı simülasyonu eğitimlerini durum ve tarihleriyle yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Status
    Yalnızca bu durumdaki simülasyonlar. canceled ve cancelled aynıdır. Varsayılan: All.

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
    .\67-Get-DefenderAttackSimulationReport.ps1 -Status succeeded

    Tamamlanan simülasyonları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: AttackSimulation.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Simülasyon durumu filtresi")]
    # v1.0 simulationStatus 'canceled' yazar; 'cancelled' geriye uyumluluk icin kabul edilir ve esitlenir.
    [ValidateSet("All","draft","running","scheduled","succeeded","failed","canceled","cancelled","excluded")]
    [string]$Status = "All",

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
Write-Host "Microsoft Defender Attack Simulation Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('AttackSimulation.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365AttackSimulation -Status $Status
}
catch {
    Write-Host "Error retrieving simulations: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving simulations: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $running = @($script:Results | Where-Object { $_.Status -eq 'running' }).Count
    $succeeded = @($script:Results | Where-Object { $_.Status -eq 'succeeded' }).Count
    $notStarted = @($script:Results | Where-Object { $_.Status -in @('draft','scheduled') }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Attack Simulation Summary:" -ForegroundColor Green
    Write-Host "  Total simulations: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Succeeded: $succeeded" -ForegroundColor Green
    Write-Host "  Running: $running" -ForegroundColor Yellow
    Write-Host "  Draft/Scheduled: $notStarted" -ForegroundColor White

    $simCols = @(
        @{ Name='DisplayName'; Label='Simülasyon adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='AttackType'; Label='Saldırı türü' },
        @{ Name='AttackTechnique'; Label='Teknik' },
        @{ Name='LaunchDateTime'; Label='Başlatılma' },
        @{ Name='CompletionDateTime'; Label='Tamamlanma' },
        @{ Name='IsAutomated'; Label='Otomatik' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='SimulationId'; Label='Simülasyon kimliği' }
    )
    $simSummary = @(
        @{ Label='Simülasyon'; Value=$script:Results.Count },
        @{ Label='Başarılı'; Value=$succeeded; Tone='ok' },
        @{ Label='Sürüyor'; Value=$running; Tone='info' },
        @{ Label='Taslak/Planlı'; Value=$notStarted; Tone='warn' }
    )
    $simNotes = @(
        'Saldırı simülasyonları kullanıcı farkındalığını ölçer; sonuçları eğitim ve phishing raporlama süreçleriyle birlikte değerlendirin.',
        'Kısa süre içinde tamamlanmayan (draft/scheduled) kampanyaları gözden geçirin.',
        'Veri Graph v1.0 security/attackSimulation/simulations kaynağındandır. Saldırı türü: social / cloud / endpoint; teknik: credentialHarvesting, linkToMalwareFile vb.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Defender Saldırı Simülasyonu Raporu' `
        -Subtitle 'Phishing/kimlik avı kampanyaları, durumları ve türleri' `
        -BaseName 'Defender_Saldiri_Simulasyonu' `
        -Columns $simCols -Summary $simSummary -Notes $simNotes `
        -BadgeRules @{
            Status = @{ 'succeeded' = 'ok'; 'running' = 'info'; 'scheduled' = 'warn'; 'draft' = 'warn'; 'failed' = 'bad'; 'canceled' = '' }
            AttackTechnique = @{ 'credentialHarvesting' = 'bad'; 'attachmentMalware' = 'bad'; 'linkToMalwareFile' = 'bad'; 'linkInAttachment' = 'warn'; 'driveByUrl' = 'warn'; 'oAuthConsentGrant' = 'bad' }
        } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No attack simulations found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
