<#
====================================================================================
Script Name: 67-Get-DefenderAttackSimulationReport.ps1
Description: Microsoft Defender saldırı simülasyonu (attack simulation) kampanyaları
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: AttackSimulation.Read.All (beta)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Simülasyon durumu filtresi")]
    [ValidateSet("All","draft","running","scheduled","succeeded","failed","cancelled","excluded")]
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

Write-Host "Retrieving attack simulation campaigns..." -ForegroundColor Cyan
$script:Results = @()

try {
    $sims = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/beta/security/attackSimulation/simulations')
    Write-Host "Found $($sims.Count) simulation(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($s in $sims) {
        $progressCounter++
        if ($sims.Count -gt 0) {
            Write-Progress -Activity "Processing Simulations" -Status "Simulation $progressCounter of $($sims.Count)" -PercentComplete (($progressCounter / $sims.Count) * 100)
        }

        $simStatus = [string](Get-M365PropValue $s 'status')
        if ($Status -ne "All" -and $simStatus -ne $Status) { continue }

        $script:Results += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $s 'displayName'
            Status = $simStatus
            AttackType = Get-M365PropValue $s 'attackType'
            AttackTechnique = Get-M365PropValue $s 'attackTechnique'
            LaunchDateTime = Get-M365PropValue $s 'launchDateTime'
            CompletionDateTime = Get-M365PropValue $s 'completionDateTime'
            CreatedDateTime = Get-M365PropValue $s 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $s 'lastModifiedDateTime'
            CreatedBy = Get-M365PropPath $s 'createdBy.user.displayName'
            IsAutomated = Get-M365PropValue $s 'isAutomated'
            SimulationId = Get-M365PropValue $s 'id'
        }
    }

    Write-Progress -Activity "Processing Simulations" -Completed
}
catch {
    Write-Host "Error retrieving simulations: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving simulations: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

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
        'Kısa süre içinde tamamlanmayan (draft/scheduled) kampanyaları gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Defender Saldırı Simülasyonu Raporu' `
        -Subtitle 'Phishing/kimlik avı kampanyaları, durumları ve türleri' `
        -BaseName 'Defender_Saldiri_Simulasyonu' `
        -Columns $simCols -Summary $simSummary -Notes $simNotes `
        -BadgeRules @{
            Status = @{ 'succeeded' = 'ok'; 'running' = 'info'; 'scheduled' = 'warn'; 'draft' = 'warn'; 'failed' = 'bad'; 'cancelled' = '' }
            AttackType = @{ 'phishing' = 'warn'; 'credentialHarvesting' = 'bad'; 'attachmentMalware' = 'bad'; 'linkToMalware' = 'bad' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No attack simulations found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
