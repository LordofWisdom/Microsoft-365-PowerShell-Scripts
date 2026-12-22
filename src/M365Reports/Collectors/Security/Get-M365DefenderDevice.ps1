function Get-M365DefenderDevice {
    <#
    .SYNOPSIS
        Yonetilen cihazlarin tehdit durumunu toplar (Mobile Threat Defense bildirimi).
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementManagedDevices.Read.All', 'DeviceManagementConfiguration.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: HighRiskCount, MediumRiskCount, LowRiskCount, NoRiskDataCount, ActiveThreatsCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("High","Medium","Low","None","All")][string]$RiskLevel = "All",
        [ValidateSet("Windows","Linux","macOS","All")][string]$Platform = "All",
        [switch]$ActiveThreatsOnly,
        [switch]$IncludeVulnerabilities,
        [ValidateRange(1, 3650)][int]$InactiveDays = 30
    )
    Clear-M365ReadError
    # Initialize results
    $rows = @()
    $highRiskCount = 0
    $mediumRiskCount = 0
    $lowRiskCount = 0
    $noRiskDataCount = 0
    $activeThreatsCount = 0

    # Retrieve devices
    Write-Host "Retrieving Defender for Endpoint devices..." -ForegroundColor Cyan
    Write-Host "Note: Risk data requires Microsoft Defender for Endpoint integration.`n" -ForegroundColor Yellow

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

            $rows += [PSCustomObject]@{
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

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ HighRiskCount = $highRiskCount; MediumRiskCount = $mediumRiskCount; LowRiskCount = $lowRiskCount; NoRiskDataCount = $noRiskDataCount; ActiveThreatsCount = $activeThreatsCount })
}
