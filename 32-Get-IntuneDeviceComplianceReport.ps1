<#
.SYNOPSIS
    Intune cihazlarının uyumluluk durumunu listeler.

.DESCRIPTION
    Cihazların uyumluluğunu, işletim sistemini ve son eşitleme tarihini yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER ComplianceState
    Yalnızca bu uyumluluk durumu. Varsayılan: All.

.PARAMETER DeviceOS
    Yalnızca bu işletim sistemi. Varsayılan: All.

.PARAMETER NonCompliantOnly
    Uyumlu cihazları listelemez. Ek süredeki ve durumu bilinmeyen cihazlar listede kalır.

.PARAMETER InactiveDays
    Bu kadar gündür eşitlenmeyen cihaz hareketsiz olarak işaretlenir (1-3650). Cihazları süzmez.
    Varsayılan: 30.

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
    .\32-Get-IntuneDeviceComplianceReport.ps1 -NonCompliantOnly -DeviceOS Windows

    Uyumlu olmayan Windows cihazlarını listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.DeviceManagement
    Graph izinleri: DeviceManagementManagedDevices.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Compliant","NonCompliant","InGracePeriod","All")]
    [string]$ComplianceState = "All",

    [Parameter(Mandatory=$false)]
    [ValidateSet("Windows","iOS","Android","macOS","All")]
    [string]$DeviceOS = "All",

    [Parameter(Mandatory=$false)]
    [switch]$NonCompliantOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 30,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Intune Device Compliance Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph (Intune)..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementManagedDevices.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365DeviceCompliance -ComplianceState $ComplianceState -DeviceOS $DeviceOS `
        -NonCompliantOnly:$NonCompliantOnly -InactiveDays $InactiveDays
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$compliantCount = $report.Summary.CompliantCount
$nonCompliantCount = $report.Summary.NonCompliantCount
$gracePeriodCount = $report.Summary.GracePeriodCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Device Compliance Summary:" -ForegroundColor Green
    Write-Host "  Total Devices: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Compliant: $compliantCount" -ForegroundColor Green
    Write-Host "  Non-Compliant: $nonCompliantCount" -ForegroundColor Red
    Write-Host "  In Grace Period: $gracePeriodCount" -ForegroundColor Yellow
    Write-Host "  Inactive Devices (>$InactiveDays days): $(@($script:Results | Where-Object { $_.IsInactive -eq $true }).Count)" -ForegroundColor Yellow

    # OS breakdown
    Write-Host "`n  Devices by OS:" -ForegroundColor Cyan
    $script:Results | Group-Object OperatingSystem | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    if ($nonCompliantCount -gt 0) {
        Write-Host "`nACTION REQUIRED: $nonCompliantCount non-compliant device(s)!" -ForegroundColor Red
    }

    $devCols = @(
        @{ Name='DeviceName'; Label='Cihaz adı' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı' },
        @{ Name='ComplianceState'; Label='Uyumluluk' },
        @{ Name='OperatingSystem'; Label='İşletim sistemi' },
        @{ Name='OSVersion'; Label='Sürüm' },
        @{ Name='Model'; Label='Model' },
        @{ Name='Manufacturer'; Label='Üretici' },
        @{ Name='SerialNumber'; Label='Seri no' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='DaysSinceSync'; Label='Eşitlemeden gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='EnrollmentDate'; Label='Kayıt tarihi' },
        @{ Name='ManagementAgent'; Label='Yönetim aracısı' },
        @{ Name='IsEncrypted'; Label='Şifreli' },
        @{ Name='IsSupervised'; Label='Denetimli' },
        @{ Name='JailBroken'; Label='Jailbreak' },
        @{ Name='DeviceId'; Label='Cihaz kimliği' }
    )
    $devSummary = @(
        @{ Label='Cihaz'; Value=$script:Results.Count },
        @{ Label='Uyumlu'; Value=$compliantCount; Tone='ok' },
        @{ Label='Uyumsuz'; Value=$nonCompliantCount; Tone=$(if ($nonCompliantCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Ek süre'; Value=$gracePeriodCount; Tone='warn' },
        @{ Label='Hareketsiz'; Value=@($script:Results | Where-Object { $_.IsInactive -eq $true }).Count; Tone='warn' }
    )
    $devNotes = @('Uyumsuz ve hareketsiz cihazları düzenli inceleyin; koşullu erişim ilkeleriyle uyumu zorunlu kılın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Cihaz Uyumluluk Raporu' `
        -Subtitle "Uyumluluk durumu, işletim sistemi dağılımı ve eşitleme ($InactiveDays gün eşiği)" `
        -BaseName 'Intune_Cihaz_Uyumluluk' `
        -Columns $devCols -Summary $devSummary -Notes $devNotes `
        -BadgeRules @{ ComplianceState = @{ 'compliant' = 'ok'; 'noncompliant' = 'bad'; 'inGracePeriod' = 'warn'; 'unknown' = 'info'; 'error' = 'bad' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No devices found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
