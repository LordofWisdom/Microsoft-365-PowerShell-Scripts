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
        $scope = Get-M365DlpPolicyScope $policy

        $script:Results += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $policy 'DisplayName'
            PolicyId = Get-M365PropValue $policy 'PolicyName'
            Scope = $scope.Label
            Environments = $scope.Environments -join '; '
            BusinessCount = @(Get-M365PropValue $policy 'BusinessDataGroup' | Where-Object { $null -ne $_ }).Count
            NonBusinessCount = @(Get-M365PropValue $policy 'NonBusinessDataGroup' | Where-Object { $null -ne $_ }).Count
            BlockedCount = @(Get-M365PropValue $policy 'BlockedGroup' | Where-Object { $null -ne $_ }).Count
            CreatedTime = Get-M365PropValue $policy 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $policy 'LastModifiedTime'
            LastModifiedBy = Get-M365PropPath $policy 'LastModifiedBy.displayName'
        }
    }
}
catch {
    Write-Host "Error retrieving DLP policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving DLP policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $tenantLevel = @($script:Results | Where-Object { $_.Scope -eq 'Tüm ortamlar' }).Count
    $envLevel = $script:Results.Count - $tenantLevel
    $blockingPolicies = @($script:Results | Where-Object { $_.BlockedCount -gt 0 }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power Platform DLP Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Tenant-level: $tenantLevel" -ForegroundColor White
    Write-Host "  Limited to / excluding environments: $envLevel" -ForegroundColor White
    Write-Host "  Policies blocking connectors: $blockingPolicies" -ForegroundColor White

    $dlpCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='PolicyId'; Label='İlke kimliği' },
        @{ Name='Scope'; Label='Kapsam' },
        @{ Name='Environments'; Label='Ortam kimlikleri' },
        @{ Name='BusinessCount'; Label='İş bağlayıcısı' },
        @{ Name='NonBusinessCount'; Label='İş dışı bağlayıcı' },
        @{ Name='BlockedCount'; Label='Engellenen bağlayıcı' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedTime'; Label='Son değişiklik' },
        @{ Name='LastModifiedBy'; Label='Değiştiren' }
    )
    $dlpSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Tüm ortamlar'; Value=$tenantLevel; Tone='info' },
        @{ Label='Ortam filtreli'; Value=$envLevel; Tone='info' },
        @{ Label='Bağlayıcı engelleyen'; Value=$blockingPolicies; Tone='info' }
    )
    $dlpNotes = @(
        'DLP ilkeleri iş ve iş dışı bağlayıcıları sınıflandırır; kurumsal veri koruma politikasına göre düzenli gözden geçirin.',
        'Kapsam ilkenin ortam filtresinden okunur: filtre yoksa tüm ortamlar; "hariç tümü" ilkelerinde listelenen ortamlar korunmaz.',
        'Bağlayıcı sayıları ilkede açıkça listelenenlerdir; varsayılan grupta kalan ve hiç taşınmamış yeni bağlayıcılar Microsoft yanıtında yer almaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Platform DLP İlkeleri Raporu' `
        -Subtitle 'Veri kaybı önleme ilkeleri, kapsamları ve bağlayıcı grupları' `
        -BaseName 'PowerPlatform_DLP' `
        -Columns $dlpCols -Summary $dlpSummary -Notes $dlpNotes `
        -BadgeRules @{ Scope = @{ 'Bilinmiyor' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Power Platform DLP policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
