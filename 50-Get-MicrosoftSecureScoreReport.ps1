<#
.SYNOPSIS
    Microsoft Secure Score puanını listeler.

.DESCRIPTION
    Güncel puanı ve her güvenlik denetiminin puanını yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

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
    .\50-Get-MicrosoftSecureScoreReport.ps1

    Secure Score puanını raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: SecurityEvents.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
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
Write-Host "Microsoft Secure Score Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('SecurityEvents.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365SecureScore
}
catch {
    Write-Host "Error retrieving Secure Score: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: SecurityEvents.Read.All izni ve uygun lisans gerekir.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Secure Score: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$currentScore = $report.Summary.CurrentScore
$maxScore = $report.Summary.MaxScore
$percentage = $report.Summary.Percentage

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Secure Score Summary:" -ForegroundColor Green
    Write-Host "  Current Score: $currentScore" -ForegroundColor White
    Write-Host "  Maximum Score: $maxScore" -ForegroundColor White
    if ($null -ne $percentage) {
        Write-Host "  Percentage: $percentage%" -ForegroundColor $(if ($percentage -ge 70) { "Green" } elseif ($percentage -ge 40) { "Yellow" } else { "Red" })
    }
    Write-Host "  Controls: $($script:Results.Count)" -ForegroundColor White

    $ssCols = @(
        @{ Name='ControlName'; Label='Kontrol' },
        @{ Name='ControlCategory'; Label='Kategori' },
        @{ Name='Score'; Label='Puan' },
        @{ Name='MaxScore'; Label='Maksimum' },
        @{ Name='Percentage'; Label='Yüzde' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='ScoreDate'; Label='Puan tarihi' },
        @{ Name='ActiveUserCount'; Label='Etkin kullanıcı' },
        @{ Name='LicensedUserCount'; Label='Lisanslı kullanıcı' }
    )
    $ssSummary = @(
        @{ Label='Güncel puan'; Value=$currentScore; Tone=$(if ($null -ne $percentage -and $percentage -ge 70) { 'ok' } elseif ($null -ne $percentage -and $percentage -ge 40) { 'warn' } else { 'bad' }) },
        @{ Label='Maksimum'; Value=$maxScore; Tone='info' },
        @{ Label='Yüzde'; Value=$(if ($null -ne $percentage) { "$percentage%" } else { 'N/A' }); Tone='info' },
        @{ Label='Kontrol'; Value=$script:Results.Count; Tone='info' }
    )
    $ssNotes = @(
        'Secure Score, güvenlik duruşunuzu ölçer; düşük puanlı kontrolleri önceliklendirerek iyileştirin.',
        'Kontrol puanları Microsoft tarafından günlük olarak yeniden hesaplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Secure Score Raporu' `
        -Subtitle 'Güvenlik puanı ve kontrol bazında puan dağılımı' `
        -BaseName 'Microsoft_Secure_Score' `
        -Columns $ssCols -Summary $ssSummary -Notes $ssNotes `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Secure Score data found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
