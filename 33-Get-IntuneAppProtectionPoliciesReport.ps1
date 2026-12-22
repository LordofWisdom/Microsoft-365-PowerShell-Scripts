<#
.SYNOPSIS
    Intune uygulama koruma ilkelerini listeler.

.DESCRIPTION
    iOS ve Android ilkelerini yazar. Windows ilkeleri yalnızca Graph beta'da bulunduğu için okunmaz;
    raporda "Okunamadı" görünür.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Platform
    Yalnızca bu platformun ilkeleri. Varsayılan: All.

.PARAMETER IncludeAssignments
    İlkelerin atandığı grupları da okur.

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
    .\33-Get-IntuneAppProtectionPoliciesReport.ps1 -Platform iOS -IncludeAssignments

    iOS ilkelerini atamalarıyla listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: DeviceManagementApps.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("iOS","Android","Windows","All")]
    [string]$Platform = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeAssignments,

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
Write-Host "Intune App Protection Policies Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementApps.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365AppProtectionPolicy -Platform $Platform -IncludeAssignments:$IncludeAssignments
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$iosCount = $report.Summary.IosCount
$androidCount = $report.Summary.AndroidCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "App Protection Policy Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($iosCount + $androidCount)" -ForegroundColor White
    Write-Host "  iOS Policies: $iosCount" -ForegroundColor Cyan
    Write-Host "  Android Policies: $androidCount" -ForegroundColor Cyan
    Write-Host "  Windows Policies: okunamadi (yalnizca Graph beta)" -ForegroundColor Cyan

    $mamCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Platform'; Label='Platform' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='DataBackup'; Label='Yedekleme engelli' },
        @{ Name='DeviceCompliance'; Label='Cihaz uyumluluğu gerekli' },
        @{ Name='PINRequired'; Label='PIN gerekli' },
        @{ Name='ManagedBrowser'; Label='Yönetilen tarayıcı' },
        @{ Name='SaveAsBlocked'; Label='Farklı kaydet engelli' },
        @{ Name='Assignments'; Label='Atamalar' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $mamSummary = @(
        @{ Label='Toplam ilke'; Value=($iosCount + $androidCount) },
        @{ Label='iOS'; Value=$iosCount; Tone='info' },
        @{ Label='Android'; Value=$androidCount; Tone='info' },
        @{ Label='Windows'; Value='Okunamadı'; Tone='warn' }
    )
    $mamNotes = @(
        'Uygulama koruma ilkelerinin atamalarını düzenli kontrol edin; atanmamış ilkeler koruma sağlamaz.',
        'Windows uygulama koruma ilkeleri yalnızca Graph beta''da bulunduğu için okunmaz; Intune yönetim merkezi > Uygulamalar > Uygulama koruma ilkeleri bölümünden denetleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Uygulama Koruma İlkeleri Raporu' `
        -Subtitle 'iOS / Android / Windows MAM ilkeleri ve atamaları' `
        -BaseName 'Intune_Uygulama_Koruma' `
        -Columns $mamCols -Summary $mamSummary -Notes $mamNotes `
        -BadgeRules @{ Platform = @{ 'iOS' = 'info'; 'Android' = 'info'; 'Windows' = 'info' }; PINRequired = @{ 'True' = 'ok'; 'False' = 'warn' }; DeviceCompliance = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No app protection policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
