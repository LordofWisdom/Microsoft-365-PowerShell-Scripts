function Get-M365IdentityRisk {
    <#
    .SYNOPSIS
        Identity Protection risk ilkelerini, riskli kullanicilari ve algilamalari toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "IdentityRiskEvent.Read.All", "IdentityRiskyUser.Read.All", "Policy.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: RiskyUserCount, RiskDetectionCount, RiskyUsersFailed, DetectionsFailed.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Low","Medium","High","All")]
        [string]$RiskLevel = "All",
        [switch]$IncludeRiskyUsers,
        [switch]$IncludeRiskDetections,
        [switch]$ShowPolicies
    )
    Clear-M365ReadError
    # Initialize results
    $rows = New-Object System.Collections.Generic.List[object]
    # $null = sorgulanmadi; okuma basarisizsa $riskyUsersFailed / $detectionsFailed
    $riskyUserCount = $null
    $riskDetectionCount = $null
    $riskyUsersFailed = $false
    $detectionsFailed = $false

    # Retrieve Identity Protection policies
    if ($ShowPolicies) {
        Write-Host "Retrieving Identity Protection policies..." -ForegroundColor Cyan

        try {
            # Get user risk policy
            $userRiskPolicy = Invoke-M365Read -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -ScriptBlock { Get-MgIdentityConditionalAccessPolicy -Filter "displayName eq 'Identity Protection - User risk policy'" }

            if ($userRiskPolicy) {
                $obj = [PSCustomObject]@{
                    Type = "User Risk Policy"
                    Name = $userRiskPolicy.DisplayName
                    State = $userRiskPolicy.State
                    RiskLevel = "N/A"
                    UserPrincipalName = "N/A"
                    DetectionType = "N/A"
                    RiskState = "N/A"
                    Details = "Policy controls user risk-based access"
                    CreatedDateTime = $userRiskPolicy.CreatedDateTime
                    ModifiedDateTime = $userRiskPolicy.ModifiedDateTime
                }
                $rows.Add($obj)
            }

            # Get sign-in risk policy
            $signInRiskPolicy = Invoke-M365Read -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -ScriptBlock { Get-MgIdentityConditionalAccessPolicy -Filter "displayName eq 'Identity Protection - Sign-in risk policy'" }

            if ($signInRiskPolicy) {
                $obj = [PSCustomObject]@{
                    Type = "Sign-in Risk Policy"
                    Name = $signInRiskPolicy.DisplayName
                    State = $signInRiskPolicy.State
                    RiskLevel = "N/A"
                    UserPrincipalName = "N/A"
                    DetectionType = "N/A"
                    RiskState = "N/A"
                    Details = "Policy controls sign-in risk-based access"
                    CreatedDateTime = $signInRiskPolicy.CreatedDateTime
                    ModifiedDateTime = $signInRiskPolicy.ModifiedDateTime
                }
                $rows.Add($obj)
            }

            Write-Host "Retrieved Identity Protection policies.`n" -ForegroundColor Green
        }
        catch {
            Add-M365ReadError -Source 'Identity Protection risk ilkeleri (Koşullu Erişim)' -Message $_.Exception.Message
        }
    }

    # Retrieve risky users
    if ($IncludeRiskyUsers) {
        Write-Host "Retrieving risky users..." -ForegroundColor Cyan

        try {
            $riskyUsers = Get-MgRiskyUser -All -ErrorAction Stop
            $riskyUserCount = @($riskyUsers).Count

            Write-Host "Found $riskyUserCount risky user(s).`n" -ForegroundColor Yellow

            foreach ($user in $riskyUsers) {
                # Filter by risk level
                if ($RiskLevel -ne "All" -and $user.RiskLevel -ne $RiskLevel.ToLower()) {
                    continue
                }

                $obj = [PSCustomObject]@{
                    Type = "Risky User"
                    Name = $user.UserDisplayName
                    State = $user.RiskState
                    RiskLevel = $user.RiskLevel
                    UserPrincipalName = $user.UserPrincipalName
                    DetectionType = "N/A"
                    RiskState = $user.RiskState
                    Details = "User flagged with risk: $($user.RiskDetail)"
                    RiskLastUpdatedDateTime = $user.RiskLastUpdatedDateTime
                    RiskDetail = $user.RiskDetail
                }
                $rows.Add($obj)
            }
        }
        catch {
            $riskyUsersFailed = $true
            Add-M365ReadError -Source 'Riskli kullanıcılar (Get-MgRiskyUser; Entra ID P2)' -Message $_.Exception.Message
            Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Yellow
        }
    }

    # Retrieve risk detections
    if ($IncludeRiskDetections) {
        Write-Host "Retrieving risk detections..." -ForegroundColor Cyan

        try {
            $riskDetections = Get-MgRiskDetection -All -ErrorAction Stop
            $riskDetectionCount = @($riskDetections).Count

            Write-Host "Found $riskDetectionCount risk detection(s).`n" -ForegroundColor Yellow

            $progressCounter = 0

            foreach ($detection in $riskDetections) {
                $progressCounter++
                Write-Progress -Activity "Processing Risk Detections" -Status "Detection $progressCounter of $riskDetectionCount" -PercentComplete (($progressCounter / $riskDetectionCount) * 100)

                # Filter by risk level
                if ($RiskLevel -ne "All" -and $detection.RiskLevel -ne $RiskLevel.ToLower()) {
                    continue
                }

                $obj = [PSCustomObject]@{
                    Type = "Risk Detection"
                    Name = $detection.RiskEventType
                    State = $detection.RiskState
                    RiskLevel = $detection.RiskLevel
                    UserPrincipalName = $detection.UserPrincipalName
                    DetectionType = $detection.DetectionTimingType
                    RiskState = $detection.RiskState
                    Details = $detection.AdditionalInfo
                    DetectedDateTime = $detection.DetectedDateTime
                    Location = if ($detection.Location) { [string]$detection.Location.City } else { '' }
                    IPAddress = $detection.IpAddress
                    Source = $detection.Source
                }
                $rows.Add($obj)
            }

            Write-Progress -Activity "Processing Risk Detections" -Completed
        }
        catch {
            $detectionsFailed = $true
            Add-M365ReadError -Source 'Risk algılamaları (Get-MgRiskDetection; Entra ID P2)' -Message $_.Exception.Message
            Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Yellow
        }
    }

    # If no specific options selected, get summary
    if (-not $ShowPolicies -and -not $IncludeRiskyUsers -and -not $IncludeRiskDetections) {
        Write-Host "Retrieving Identity Protection summary..." -ForegroundColor Cyan

        try {
            # Try to get risky users count
            $riskyUsers = Invoke-M365Read -Source 'Riskli kullanıcılar (Get-MgRiskyUser; Entra ID P2)' -Failed ([ref]$riskyUsersFailed) -ScriptBlock { Get-MgRiskyUser -All }
            if (-not $riskyUsersFailed) {
                $riskyUserCount = @($riskyUsers | Where-Object { $_ }).Count
            }

            # Try to get risk detections count
            $riskDetections = Invoke-M365Read -Source 'Risk algılamaları (Get-MgRiskDetection; Entra ID P2)' -Failed ([ref]$detectionsFailed) -ScriptBlock { Get-MgRiskDetection -All }
            if (-not $detectionsFailed) {
                $riskDetectionCount = @($riskDetections | Where-Object { $_ }).Count
            }

            $obj = [PSCustomObject]@{
                Type = "Summary"
                Name = "Identity Protection Overview"
                State = "N/A"
                RiskLevel = "N/A"
                UserPrincipalName = "N/A"
                DetectionType = "N/A"
                RiskState = "N/A"
                Details = "Risky Users: $(if ($riskyUsersFailed) { 'Okunamadı' } else { $riskyUserCount }) | Risk Detections: $(if ($detectionsFailed) { 'Okunamadı' } else { $riskDetectionCount })"
                TotalRiskyUsers = $riskyUserCount
                TotalRiskDetections = $riskDetectionCount
            }
            $rows.Add($obj)
        }
        catch {
            Add-M365ReadError -Source 'Identity Protection özeti' -Message $_.Exception.Message
        }
    }

    $notes = @('Riskli kullanıcıları ve algılamaları hemen inceleyin; şüpheli etkinliği araştırın.')
    if ($riskyUserCount -gt 0) { $notes += "$riskyUserCount riskli kullanıcı var (Entra ID P2 gerekir)." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ RiskyUserCount = $riskyUserCount; RiskDetectionCount = $riskDetectionCount; RiskyUsersFailed = $riskyUsersFailed; DetectionsFailed = $detectionsFailed }) `
        -Notes $notes
}
