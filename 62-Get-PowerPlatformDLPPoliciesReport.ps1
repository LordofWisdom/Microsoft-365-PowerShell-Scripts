<#
====================================================================================
Script Name: 62-Get-PowerPlatformDLPPoliciesReport.ps1
Description: Power Platform data loss prevention (DLP) policy report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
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
Write-Host "Power Platform DLP Policies Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.PowerApps.Administration.PowerShell")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Power Platform..." -ForegroundColor Cyan
try {
    Connect-M365PowerPlatform
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()

Write-Host "Retrieving Power Platform DLP policies..." -ForegroundColor Cyan

try {
    $policies = @(Get-AdminDlpPolicy -ErrorAction Stop)
    Write-Host "Found $($policies.Count) DLP policy/policies.`n" -ForegroundColor Green

    foreach ($policy in $policies) {
        $rules = @(Get-M365PropValue $policy 'Rules' | Where-Object { $null -ne $_ })

        $script:Results += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $policy 'DisplayName'
            PolicyId = Get-M365PropValue $policy 'PolicyName'
            EnvironmentType = Get-M365PropValue $policy 'EnvironmentType'
            RuleCount = $rules.Count
            CreatedTime = Get-M365PropValue $policy 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $policy 'LastModifiedTime'
            Description = Get-M365PropValue $policy 'Description'
        }
    }
}
catch {
    Write-Host "Error retrieving DLP policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving DLP policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $tenantLevel = @($script:Results | Where-Object { -not $_.EnvironmentType -or $_.EnvironmentType -eq 'AllEnvironments' }).Count
    $envLevel = $script:Results.Count - $tenantLevel
    $totalRules = ($script:Results | Measure-Object -Property RuleCount -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power Platform DLP Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Tenant-level: $tenantLevel" -ForegroundColor White
    Write-Host "  Environment-level: $envLevel" -ForegroundColor White
    Write-Host "  Total Rules: $totalRules" -ForegroundColor White

    $dlpCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='PolicyId'; Label='İlke kimliği' },
        @{ Name='EnvironmentType'; Label='Ortam türü' },
        @{ Name='RuleCount'; Label='Kural sayısı' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedTime'; Label='Son değişiklik' },
        @{ Name='Description'; Label='Açıklama' }
    )
    $dlpSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Kiracı düzeyi'; Value=$tenantLevel; Tone='info' },
        @{ Label='Ortam düzeyi'; Value=$envLevel; Tone='info' },
        @{ Label='Kural'; Value=$totalRules; Tone='info' }
    )
    $dlpNotes = @(
        'DLP ilkeleri iş ve iş dışı bağlayıcıları sınıflandırır; kurumsal veri koruma politikasına göre düzenli gözden geçirin.',
        'Ortam düzeyi ilkeler yalnızca ilgili ortamı kapsar; kiracı düzeyi ilkeler tüm ortamlara uygulanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Platform DLP İlkeleri Raporu' `
        -Subtitle 'Veri kaybı önleme ilkeleri ve kural sayıları' `
        -BaseName 'PowerPlatform_DLP' `
        -Columns $dlpCols -Summary $dlpSummary -Notes $dlpNotes `
        -BadgeRules @{ RuleCount = @{ '0' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Power Platform DLP policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
