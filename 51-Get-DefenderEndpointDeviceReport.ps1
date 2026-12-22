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

# Initialize results
$script:Results = @()
$highRiskCount = 0
$mediumRiskCount = 0
$lowRiskCount = 0
$noRiskDataCount = 0
$activeThreatsCount = 0

# Retrieve devices
Write-Host "Retrieving Defender for Endpoint devices..." -ForegroundColor Cyan
Write-Host "Note: Risk data requires Microsoft Defender for Endpoint integration.`n" -ForegroundColor Yellow

try {
    $devices = @(Get-MgDeviceManagementManagedDevice -All -ErrorAction Stop)
    $deviceTotal = $devices.Count

    if ($deviceTotal -eq 0) {
        Write-Host "No managed devices found.`n" -ForegroundColor Yellow
    }
    else {
        Write-Host "Found $deviceTotal managed device(s). Processing...`n" -ForegroundColor Green

        $progressCounter = 0

        foreach ($device in $devices) {
            $progressCounter++
            if ($deviceTotal -gt 0) {
                Write-Progress -Activity "Processing Devices" -Status "Device $progressCounter of $deviceTotal" -PercentComplete (($progressCounter / $deviceTotal) * 100)
            }

            $complianceState = [string](Get-M365PropValue $device 'ComplianceState')
            $operatingSystem = [string](Get-M365PropValue $device 'OperatingSystem')

            # managedDevice (v1.0) has no riskLevel property. The documented threat signal is
            # partnerReportedThreatState, set only when a Mobile Threat Defense partner (e.g. Defender
            # for Endpoint via the Intune connector) reports for the device. Risk is NOT derived from
            # compliance: a compliant device without threat data is reported as 'None' (no data).
            $threatState = [string](Get-M365PropValue $device 'PartnerReportedThreatState')
            $deviceRisk = switch ($threatState) {
                'highSeverity'   { 'High' }
                'compromised'    { 'High' }
                'mediumSeverity' { 'Medium' }
                'lowSeverity'    { 'Low' }
                'secured'        { 'Low' }
                default          { 'None' }
            }

            switch ($deviceRisk) {
                "High" { $highRiskCount++ }
                "Medium" { $mediumRiskCount++ }
                "Low" { $lowRiskCount++ }
                default { $noRiskDataCount++ }
            }

            # Filter by risk level
            if ($RiskLevel -ne "All" -and $deviceRisk -ne $RiskLevel) { continue }

            # Filter by platform
            if ($Platform -ne "All") {
                if (-not ($operatingSystem -like "$Platform*")) { continue }
            }

            # Real detected malware state when requested (Windows only)
            # Sorgulanmayan (-IncludeVulnerabilities yok veya Windows degil) cihazda bos; "tehdit yok" degil.
            $threatCount = $null
            $criticalThreats = $null
            $threatFailed = $false
            if ($IncludeVulnerabilities -and $operatingSystem -eq 'Windows') {
                try {
                    $deviceId = [string](Get-M365PropValue $device 'Id')
                    $threats = @(Invoke-M365Read -Source 'Cihaz bazlı algılanan kötü amaçlı yazılımlar' -Failed ([ref]$threatFailed) -ScriptBlock { Get-MgDeviceManagementManagedDeviceWindowsProtectionStateDetectedMalwareState -ManagedDeviceId $deviceId })
                    if (-not $threatFailed) {
                        $threatCount = $threats.Count
                        $criticalThreats = 0
                        foreach ($threat in $threats) {
                            $severity = [string](Get-M365PropValue $threat 'Severity')
                            if ($severity -in @('high','severe','critical')) { $criticalThreats++ }
                        }
                    }
                }
                catch {
                    $threatFailed = $true
                    $threatCount = $null
                    $criticalThreats = $null
                    Add-M365ReadError -Source 'Cihaz bazlı algılanan kötü amaçlı yazılımlar' -Message $_.Exception.Message
                }
            }

            $hasActiveThreats = if ($threatFailed) { 'Okunamadı' } elseif ($null -eq $threatCount) { $null } else { $threatCount -gt 0 }
            if ($hasActiveThreats -eq $true) { $activeThreatsCount++ }

            if ($ActiveThreatsOnly -and -not $hasActiveThreats) { continue }

            # Calculate days since last sync
            $lastSyncRaw = ConvertFrom-M365ServiceTime (Get-M365PropValue $device 'LastSyncDateTime')
            $daysSinceLastSeen = if ($lastSyncRaw) {
                (New-TimeSpan -Start $lastSyncRaw -End (Get-Date)).Days
            } else {
                $null
            }

            $isInactive = ($null -eq $daysSinceLastSeen -or $daysSinceLastSeen -gt $InactiveDays)

            $script:Results += [PSCustomObject]@{
                DeviceName = Get-M365PropValue $device 'DeviceName'
                DeviceId = Get-M365PropValue $device 'Id'
                RiskScore = $deviceRisk
                PartnerThreatState = if ($threatState) { $threatState } else { 'unknown' }
                ComplianceState = $complianceState
                OSPlatform = $operatingSystem
                OSVersion = Get-M365PropValue $device 'OsVersion'
                LastSyncDateTime = $lastSyncRaw
                DaysSinceLastSeen = $daysSinceLastSeen
                IsInactive = $isInactive
                ManagementState = Get-M365PropValue $device 'ManagementState'
                HasActiveThreats = $hasActiveThreats
                ThreatCount = $threatCount
                CriticalThreats = $criticalThreats
                UserPrincipalName = Get-M365PropValue $device 'UserPrincipalName'
                Manufacturer = Get-M365PropValue $device 'Manufacturer'
                Model = Get-M365PropValue $device 'Model'
                SerialNumber = Get-M365PropValue $device 'SerialNumber'
            }
        }

        Write-Progress -Activity "Processing Devices" -Completed
    }
}
catch {
    Write-Host "Error retrieving devices: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Ensure you have appropriate permissions and licensing.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving devices: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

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
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No devices found matching the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: This feature requires appropriate licensing and device enrollment.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
