<#
.SYNOPSIS
    Teams uygulama kataloğunu listeler.

.DESCRIPTION
    Uygulamaları dağıtım yöntemiyle yazar. Adındaki "Permissions" ifadesine rağmen uygulama
    izinlerini okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER DistributionMethod
    Yalnızca bu dağıtım yöntemi: mağaza (store), kurum (organization) veya elle yüklenen
    (sideloaded). Varsayılan: All.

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
    .\64-Get-TeamsAppPermissionsReport.ps1 -DistributionMethod organization

    Kurumun kendi yüklediği uygulamaları listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.2+
    Modüller: MicrosoftTeams
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Dağıtım yöntemi filtresi")]
    [ValidateSet("All","store","organization","sideloaded")]
    [string]$DistributionMethod = "All",

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Microsoft Teams oturumunu kapat")]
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
Write-Host "Microsoft Teams App Catalog Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365TeamsAppCatalog -DistributionMethod $DistributionMethod
}
catch {
    Write-Host "Error retrieving Teams apps: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    if (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue) { Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null }
    Stop-M365Script -Message "Error retrieving Teams apps: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows

if ($script:Results.Count -gt 0) {
    $orgCount = @($script:Results | Where-Object { $_.DistributionMethod -eq 'organization' }).Count
    $storeCount = @($script:Results | Where-Object { $_.DistributionMethod -eq 'store' }).Count
    $sideCount = @($script:Results | Where-Object { $_.DistributionMethod -eq 'sideloaded' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams App Summary:" -ForegroundColor Green
    Write-Host "  Total apps: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Organization: $orgCount" -ForegroundColor White
    Write-Host "  Store: $storeCount" -ForegroundColor White
    Write-Host "  Sideloaded: $sideCount" -ForegroundColor Yellow

    $appCols = @(
        @{ Name='DisplayName'; Label='Uygulama adı' },
        @{ Name='DistributionMethod'; Label='Dağıtım' },
        @{ Name='AppId'; Label='Uygulama kimliği' }
    )
    $appSummary = @(
        @{ Label='Uygulama'; Value=$script:Results.Count },
        @{ Label='Kurum içi'; Value=$orgCount; Tone='info' },
        @{ Label='Mağaza'; Value=$storeCount; Tone='ok' },
        @{ Label='Sideloaded'; Value=$sideCount; Tone=$(if ($sideCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $appNotes = @(
        'Sideloaded uygulamalar güvenlik incelemesinden geçmemiş olabilir; kurum içi uygulamaları gözden geçirin.',
        'Uygulama izinlerini ve üçüncü taraf erişimini düzenli olarak denetleyin.',
        'Get-TeamsApp yalnızca ad, dağıtım yöntemi ve kimlik döndürür; sürüm, ekleyen ve açıklama bu kaynakta yoktur.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Uygulama Kataloğu Raporu' `
        -Subtitle 'Kurum içi, mağaza ve sideloaded uygulamalar' `
        -BaseName 'Teams_Uygulama_Katalogu' `
        -Columns $appCols -Summary $appSummary -Notes $appNotes `
        -BadgeRules @{ DistributionMethod = @{ 'organization' = 'info'; 'store' = 'ok'; 'sideloaded' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Teams apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
if ($Disconnect -and (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue)) {
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
Write-Host "Completed.`n" -ForegroundColor Green
