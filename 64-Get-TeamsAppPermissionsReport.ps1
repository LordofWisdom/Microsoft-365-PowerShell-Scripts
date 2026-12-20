<#
====================================================================================
Script Name: 64-Get-TeamsAppPermissionsReport.ps1
Description: Microsoft Teams uygulama kataloğu ve dağıtım kaynakları raporu
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• MicrosoftTeams modülü
• Uygun Teams yönetici izinleri (Get-TeamsApp)

====================================================================================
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

Write-Host "Retrieving Teams apps..." -ForegroundColor Cyan
$script:Results = @()

try {
    $apps = @(Get-TeamsApp)
    Write-Host "Found $($apps.Count) app(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($app in $apps) {
        $progressCounter++
        if ($apps.Count -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $($apps.Count)" -PercentComplete (($progressCounter / $apps.Count) * 100)
        }

        $dist = [string](Get-M365PropValue $app 'DistributionMethod')
        if ($DistributionMethod -ne "All" -and $dist -ne $DistributionMethod) { continue }

        $script:Results += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $app 'DisplayName'
            DistributionMethod = $dist
            Version = Get-M365PropValue $app 'Version'
            ExternalId = Get-M365PropValue $app 'ExternalId'
            AppId = Get-M365PropValue $app 'Id'
            CreatedBy = Get-M365PropValue $app 'CreatedBy'
            Description = Get-M365PropPath $app 'AppDefinitions.0.Description'
        }
    }

    Write-Progress -Activity "Processing Apps" -Completed
}
catch {
    Write-Host "Error retrieving Teams apps: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    if (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue) { Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null }
    Stop-M365Script -Message "Error retrieving Teams apps: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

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
        @{ Name='Version'; Label='Sürüm' },
        @{ Name='CreatedBy'; Label='Ekleyen' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='ExternalId'; Label='Harici kimlik' },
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
        'Uygulama izinlerini ve üçüncü taraf erişimini düzenli olarak denetleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Uygulama Kataloğu Raporu' `
        -Subtitle 'Kurum içi, mağaza ve sideloaded uygulamalar' `
        -BaseName 'Teams_Uygulama_Katalogu' `
        -Columns $appCols -Summary $appSummary -Notes $appNotes `
        -BadgeRules @{ DistributionMethod = @{ 'organization' = 'info'; 'store' = 'ok'; 'sideloaded' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Teams apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
if ($Disconnect -and (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue)) {
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
Write-Host "Completed.`n" -ForegroundColor Green
