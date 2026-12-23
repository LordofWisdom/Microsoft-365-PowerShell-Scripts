<#
.SYNOPSIS
    İletişim uyumluluğu ilkelerini listeler.

.DESCRIPTION
    Purview iletişim uyumluluğu ilkelerini yazar. İncelemeye düşen iletileri okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER EnabledOnly
    Yalnızca etkin ilkeleri listeler.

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
    .\46-Get-CommunicationComplianceReport.ps1 -EnabledOnly

    Etkin ilkeleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca etkin ilkeler")]
    [switch]$EnabledOnly,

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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Communication Compliance Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    $null = Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365CommunicationCompliancePolicy -EnabledOnly:$EnabledOnly
}
catch {
    Write-Host "Error retrieving policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $enabledCount = @($script:Results | Where-Object { $_.Enabled }).Count
    $disabledCount = $script:Results.Count - $enabledCount

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Communication Compliance Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enabled: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled: $disabledCount" -ForegroundColor Yellow

    $ccCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Reviewers'; Label='İnceleyiciler' },
        @{ Name='Comment'; Label='Açıklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='LastModifiedBy'; Label='Son değiştiren' },
        @{ Name='WhenChanged'; Label='Son değişiklik' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $ccSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $ccNotes = @(
        'İletişim uyumluluğu ilkeleri hassas veri ve uygunsuz içerik için gözetim incelemesi sağlar.',
        'Devre dışı ilkelerin neden kapalı olduğunu belgeleyin; inceleyici atamalarını güncel tutun.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'İletişim Uyumluluğu (Communication Compliance) Raporu' `
        -Subtitle 'Gözetim incelemesi ilkeleri, durumları ve inceleyiciler' `
        -BaseName 'Iletisim_Uyumlulugu' `
        -Columns $ccCols -Summary $ccSummary -Notes $ccNotes `
        -BadgeRules @{ Enabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No communication compliance policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
