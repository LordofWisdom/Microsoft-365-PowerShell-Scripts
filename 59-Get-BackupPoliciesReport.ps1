<#
.SYNOPSIS
    Microsoft 365 Backup koruma ilkelerini listeler.

.DESCRIPTION
    Exchange, SharePoint ve OneDrive yedekleme ilkelerini durumlarıyla yazar. Başka yedekleme
    ürünlerini göstermez.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER EnabledOnly
    Yalnızca etkin ilkeleri listeler (hata bildirenler dahil).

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
    .\59-Get-BackupPoliciesReport.ps1 -EnabledOnly

    Etkin ilkeleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: BackupRestore-Configuration.Read.All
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
Write-Host "Microsoft 365 Backup Policies Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('BackupRestore-Configuration.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365BackupPolicy -EnabledOnly:$EnabledOnly
}
catch {
    Write-Host "Error retrieving backup policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving backup policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    # activeWithErrors: bazi birimler korunuyor, bazilari korunmuyor (Learn: protectionPolicyStatus)
    $activeCount = @($script:Results | Where-Object { $_.Status -in @('active','activeWithErrors') }).Count
    $withErrors = @($script:Results | Where-Object { $_.Status -eq 'activeWithErrors' }).Count
    $inactiveCount = $script:Results.Count - $activeCount
    $workloadCount = @($script:Results | Select-Object -ExpandProperty Workload -Unique).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Backup Policies Summary:" -ForegroundColor Green
    Write-Host "  Total policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor Green
    Write-Host "  Inactive: $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Workloads covered: $workloadCount" -ForegroundColor White

    $bpCols = @(
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='RetentionDescription'; Label='Saklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedBy'; Label='Son değiştiren' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $bpSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeCount; Tone='ok' },
        @{ Label='Hatalı etkin'; Value=$withErrors; Tone=$(if ($withErrors -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='İş yükü'; Value=$workloadCount; Tone='info' }
    )
    $bpNotes = @(
        'Microsoft 365 Backup ilkeleri Exchange/SharePoint/OneDrive verilerini korur; etkin olmayan ilkeleri kontrol edin.',
        '"activeWithErrors": ilkedeki birimlerin bir kısmı korunmuyor. "Saklama" sütunu yedekleme sıklığı -> saklama süresi (ISO 8601) biçimindedir.',
        'Kritik iş yüklerinin ilke kapsamına alındığını ve saklama sürelerinin uyumluluk gereksinimlerine uyduğunu doğrulayın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Yedekleme İlkeleri Raporu' `
        -Subtitle 'Exchange, SharePoint ve OneDrive koruma ilkeleri' `
        -BaseName 'M365_Yedekleme_Ilkeleri' `
        -Columns $bpCols -Summary $bpSummary -Notes $bpNotes `
        -BadgeRules @{ Status = @{ 'active' = 'ok'; 'activeWithErrors' = 'warn'; 'updating' = 'info'; 'inactive' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No backup policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
