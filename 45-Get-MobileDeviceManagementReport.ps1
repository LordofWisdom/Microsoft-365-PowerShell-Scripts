<#
.SYNOPSIS
    Yönetilen cihazların sahiplik ve kayıt bilgilerini listeler.

.DESCRIPTION
    Cihazların sahipliğini, yönetim türünü ve son eşitleme tarihini yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER OwnerType
    Kurum (company) veya kişisel (personal) cihazlar. Varsayılan: All.

.PARAMETER ManagementAgent
    Yalnızca bu yönetim türü. Varsayılan: All.

.PARAMETER StaleDays
    Bu kadar gündür eşitlenmeyen cihaz hareketsiz olarak işaretlenir (1-365). Cihazları süzmez.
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
    .\45-Get-MobileDeviceManagementReport.ps1 -OwnerType personal

    Kişisel cihazları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.DeviceManagement
    Graph izinleri: DeviceManagementManagedDevices.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Cihaz sahipliği filtresi")]
    [ValidateSet("All","company","personal")]
    [string]$OwnerType = "All",

    [Parameter(Mandatory=$false, HelpMessage="Yönetim aracısı filtresi")]
    [ValidateSet("All","mdm","eas")]
    [string]$ManagementAgent = "All",

    [Parameter(Mandatory=$false, HelpMessage="Bu günden uzun süredir eşitlenmeyenleri hareketsiz say")]
    [ValidateRange(1, 365)]
    [int]$StaleDays = 30,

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
Write-Host "Mobile Device Management (MDM) Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph (Intune)..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementManagedDevices.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365ManagedDevice -OwnerType $OwnerType -ManagementAgent $ManagementAgent -StaleDays $StaleDays
}
catch {
    Write-Host "Error retrieving devices: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving devices: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $companyCount = @($script:Results | Where-Object { $_.OwnerType -eq 'company' }).Count
    $personalCount = @($script:Results | Where-Object { $_.OwnerType -eq 'personal' }).Count
    $staleCount = @($script:Results | Where-Object { $_.IsStale -eq $true }).Count
    $unencrypted = @($script:Results | Where-Object { $_.IsEncrypted -eq $false }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "MDM Summary:" -ForegroundColor Green
    Write-Host "  Total Devices: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Company-owned: $companyCount" -ForegroundColor White
    Write-Host "  Personal: $personalCount" -ForegroundColor Yellow
    Write-Host "  Stale (>$StaleDays days): $staleCount" -ForegroundColor Yellow
    Write-Host "  Unencrypted: $unencrypted" -ForegroundColor Red

    $mdmCols = @(
        @{ Name='DeviceName'; Label='Cihaz adı' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı' },
        @{ Name='OperatingSystem'; Label='İşletim sistemi' },
        @{ Name='OSVersion'; Label='Sürüm' },
        @{ Name='OwnerType'; Label='Sahiplik' },
        @{ Name='EnrollmentType'; Label='Kayıt türü' },
        @{ Name='ManagementAgent'; Label='Yönetim aracısı' },
        @{ Name='ComplianceState'; Label='Uyumluluk' },
        @{ Name='IsEncrypted'; Label='Şifreli' },
        @{ Name='IsSupervised'; Label='Denetimli' },
        @{ Name='JailBroken'; Label='Jailbreak' },
        @{ Name='EnrolledDateTime'; Label='Kayıt tarihi' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='DaysSinceSync'; Label='Eşitlemeden gün' },
        @{ Name='IsStale'; Label='Hareketsiz' },
        @{ Name='Model'; Label='Model' },
        @{ Name='Manufacturer'; Label='Üretici' },
        @{ Name='SerialNumber'; Label='Seri no' },
        @{ Name='DeviceId'; Label='Cihaz kimliği' }
    )
    $mdmSummary = @(
        @{ Label='Cihaz'; Value=$script:Results.Count },
        @{ Label='Kurumsal'; Value=$companyCount; Tone='ok' },
        @{ Label='Kişisel'; Value=$personalCount; Tone='warn' },
        @{ Label='Hareketsiz'; Value=$staleCount; Tone='warn' },
        @{ Label='Şifresiz'; Value=$unencrypted; Tone=$(if ($unencrypted -gt 0) { 'bad' } else { 'ok' }) }
    )
    $mdmNotes = @(
        'Kişisel (BYOD) cihazlarda şirket verisi için uygulama koruma ilkeleri uygulayın.',
        "Hareketsiz cihazlar ($StaleDays günden uzun eşitlenmeyen) kayıttan düşürülmeyi veya kullanıcıyla iletişimi gerektirebilir.",
        'Şifrelenmemiş cihazlar uyumluluk ihlali sayılır; BitLocker/FileVault ilkeleriyle zorunlu kılın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Mobil Cihaz Yönetimi (MDM) Raporu' `
        -Subtitle 'Sahiplik, kayıt türü, uyumluluk ve eşitleme durumu' `
        -BaseName 'MDM_Cihaz_Raporu' `
        -Columns $mdmCols -Summary $mdmSummary -Notes $mdmNotes `
        -BadgeRules @{
            OwnerType = @{ 'company' = 'ok'; 'personal' = 'warn' }
            ComplianceState = @{ 'compliant' = 'ok'; 'noncompliant' = 'bad'; 'inGracePeriod' = 'warn' }
            IsEncrypted = @{ 'True' = 'ok'; 'False' = 'bad' }
            IsStale = @{ 'True' = 'warn'; 'False' = 'ok' }
        } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No managed devices found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
