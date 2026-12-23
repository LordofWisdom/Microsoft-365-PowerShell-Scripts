<#
.SYNOPSIS
    Intune yapılandırma profillerini listeler.

.DESCRIPTION
    Profilleri türleri ve sürümleriyle yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER IncludeAssignments
    Profillerin atandığı grupları da okur.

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
    .\44-Get-IntuneConfigurationProfilesReport.ps1 -IncludeAssignments

    Profilleri atamalarıyla listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.DeviceManagement
    Graph izinleri: DeviceManagementConfiguration.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Intune Configuration Profiles Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementConfiguration.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365DeviceConfigurationProfile -IncludeAssignments:$IncludeAssignments
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$windowsCount = $report.Summary.WindowsCount
$otherCount = $report.Summary.OtherCount

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Configuration Profiles Summary:" -ForegroundColor Green
    Write-Host "  Total Profiles: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Windows Profiles: $windowsCount" -ForegroundColor White
    Write-Host "  Other Profiles: $otherCount" -ForegroundColor White

    $profCols = @(
        @{ Name='ProfileName'; Label='Profil adı' },
        @{ Name='ProfileType'; Label='Tür' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='Version'; Label='Sürüm' },
        @{ Name='AssignmentCount'; Label='Atama sayısı' },
        @{ Name='Assignments'; Label='Atamalar' },
        @{ Name='ProfileId'; Label='Profil kimliği' }
    )
    $profSummary = @(
        @{ Label='Profil'; Value=$script:Results.Count },
        @{ Label='Windows'; Value=$windowsCount; Tone='info' },
        @{ Label='Diğer'; Value=$otherCount; Tone='info' }
    )
    $profNotes = @(
        'Yapılandırma profilleri cihaz ayarlarını merkezi olarak yönetir; atanmamış profiller etkisizdir.',
        'Atama sayıları yalnızca -IncludeAssignments ile toplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Yapılandırma Profilleri Raporu' `
        -Subtitle 'Cihaz yapılandırma profilleri, türleri ve atamaları' `
        -BaseName 'Intune_Yapilandirma_Profilleri' `
        -Columns $profCols -Summary $profSummary -Notes $profNotes `
        -BadgeRules @{ AssignmentCount = @{ '0' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No configuration profiles found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
