<#
====================================================================================
Script Name: 51-Get-DefenderEndpointDeviceReport.ps1
Description: Microsoft Defender for Endpoint device security report (via Intune managed devices)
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
    [Parameter(Mandatory=$false)]
    [ValidateSet("High","Medium","Low","None","All")]
    [string]$RiskLevel = "All",

    [Parameter(Mandatory=$false)]
    [ValidateSet("Windows","Linux","macOS","All")]
    [string]$Platform = "All",

    [Parameter(Mandatory=$false)]
    [switch]$ActiveThreatsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeVulnerabilities,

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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Defender for Endpoint Device Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph
Write-Host "Connecting to Microsoft Graph (Defender for Endpoint)..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementManagedDevices.Read.All','DeviceManagementConfiguration.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365DefenderDevice -RiskLevel $RiskLevel -Platform $Platform -ActiveThreatsOnly:$ActiveThreatsOnly `
        -IncludeVulnerabilities:$IncludeVulnerabilities -InactiveDays $InactiveDays
}
catch {
    Write-Host "Error retrieving devices: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Ensure you have appropriate permissions and licensing.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving devices: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$highRiskCount = $report.Summary.HighRiskCount
$mediumRiskCount = $report.Summary.MediumRiskCount
$lowRiskCount = $report.Summary.LowRiskCount
$noRiskDataCount = $report.Summary.NoRiskDataCount
$activeThreatsCount = $report.Summary.ActiveThreatsCount

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Defender for Endpoint Summary:" -ForegroundColor Green
    Write-Host "  Total Devices Retrieved: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  High Risk Devices: $highRiskCount" -ForegroundColor Red
    Write-Host "  Medium Risk Devices: $mediumRiskCount" -ForegroundColor Yellow
    Write-Host "  Low Risk Devices: $lowRiskCount" -ForegroundColor Green
    Write-Host "  No threat data (no MTD partner report): $noRiskDataCount" -ForegroundColor White
    Write-Host "  Devices with Active Threats: $(if ($IncludeVulnerabilities) { $activeThreatsCount } else { 'sorgulanmadı (-IncludeVulnerabilities)' })" -ForegroundColor Red
    Write-Host "  Inactive Devices (>$InactiveDays days): $(@($script:Results | Where-Object { $_.IsInactive -eq $true }).Count)" -ForegroundColor Yellow

    $defCols = @(
        @{ Name='DeviceName'; Label='Cihaz adı' },
        @{ Name='DeviceId'; Label='Cihaz kimliği' },
        @{ Name='RiskScore'; Label='Risk düzeyi' },
        @{ Name='PartnerThreatState'; Label='MTD tehdit durumu' },
        @{ Name='ComplianceState'; Label='Uyumluluk' },
        @{ Name='OSPlatform'; Label='Platform' },
        @{ Name='OSVersion'; Label='Sürüm' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='DaysSinceLastSeen'; Label='Görülmeyen gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='ManagementState'; Label='Yönetim durumu' },
        @{ Name='HasActiveThreats'; Label='Aktif tehdit' },
        @{ Name='ThreatCount'; Label='Tehdit sayısı' },
        @{ Name='CriticalThreats'; Label='Kritik tehdit' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı' },
        @{ Name='Manufacturer'; Label='Üretici' },
        @{ Name='Model'; Label='Model' },
        @{ Name='SerialNumber'; Label='Seri no' }
    )
    $defSummary = @(
        @{ Label='Cihaz'; Value=$script:Results.Count },
        @{ Label='Yüksek risk'; Value=$highRiskCount; Tone=$(if ($highRiskCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Orta risk'; Value=$mediumRiskCount; Tone=$(if ($mediumRiskCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Risk verisi yok'; Value=$noRiskDataCount; Tone=$(if ($noRiskDataCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Aktif tehdit'; Value=$(if ($IncludeVulnerabilities) { $activeThreatsCount } else { 'Sorgulanmadı' }); Tone=$(if (-not $IncludeVulnerabilities) { 'info' } elseif ($activeThreatsCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $defNotes = @(
        'Risk düzeyi Intune managedDevice.partnerReportedThreatState alanından okunur; bu alan yalnızca bir Mobile Threat Defense ortağı (ör. Intune bağlayıcısı üzerinden Defender for Endpoint) cihaz için bilgi bildirdiğinde dolar. Risk uyumluluk durumundan türetilmez.',
        '"None" = cihaz için tehdit verisi yok; bu "risk yok" anlamına gelmez. Uyumluluk durumu ayrı sütundadır.',
        'Tehdit verileri yalnızca -IncludeVulnerabilities ile Windows cihazlar için alınır; Defender lisansı gerekir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Defender for Endpoint Cihaz Raporu' `
        -Subtitle 'Yönetilen cihazlar, risk düzeyleri ve algılanan tehditler' `
        -BaseName 'Defender_Endpoint_Cihazlar' `
        -Columns $defCols -Summary $defSummary -Notes $defNotes `
        -BadgeRules @{ RiskScore = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Low' = 'ok'; 'None' = 'info' }; HasActiveThreats = @{ 'True' = 'bad'; 'False' = 'ok' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No devices found matching the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: This feature requires appropriate licensing and device enrollment.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
