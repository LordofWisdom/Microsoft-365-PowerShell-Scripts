function Get-M365ConditionalAccessPolicy {
    <#
    .SYNOPSIS
        Kosullu erisim ilkelerini kapsam ve denetimleriyle toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "Policy.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: EnabledCount, DisabledCount, ReportOnlyCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("enabled","disabled","enabledForReportingButNotEnforced","All")]
        [string]$State = "All",
        [string]$PolicyName,
        [switch]$EnabledOnly
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $enabledCount = 0
    $disabledCount = 0
    $reportOnlyCount = 0

    # Graph SDK ic ice nesneleri hic $null dondurmez; ayarlanmamis bir denetim de "var" gorunur.
    # Bu yuzden nesnenin varligina degil IsEnabled degerine bakilir (D-033).
    function Test-M365ControlEnabled {
        param($Control)
        return ($null -ne $Control -and (Get-M365PropValue $Control 'IsEnabled') -eq $true)
    }

    $policies = Get-MgIdentityConditionalAccessPolicy -All

    if ($PolicyName) {
        $policies = @($policies | Where-Object { $_.DisplayName -like "*$PolicyName*" })
    }

    Write-Host "Found $(@($policies).Count) Conditional Access policy/policies. Analyzing configurations...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($policy in $policies) {
        $progressCounter++
        Write-Progress -Activity "Processing Conditional Access Policies" -Status "Policy $progressCounter of $(@($policies).Count): $($policy.DisplayName)" -PercentComplete (($progressCounter / @($policies).Count) * 100)

        # Filter by state if specified
        if ($EnabledOnly -and $policy.State -ne "enabled") {
            continue
        }

        if ($State -ne "All" -and $policy.State -ne $State) {
            continue
        }

        # Count by state
        switch ($policy.State) {
            "enabled" { $enabledCount++ }
            "disabled" { $disabledCount++ }
            "enabledForReportingButNotEnforced" { $reportOnlyCount++ }
        }

        # Parse conditions
        # Konuk/dis kullanici turleri ayri bir alandadir; gosterilmezse ilke kimseye uygulanmiyor gibi gorunur.
        $includedUserList = @($policy.Conditions.Users.IncludeUsers | Where-Object { $_ })
        $guestTypes = Get-M365PropPath $policy 'Conditions.Users.IncludeGuestsOrExternalUsers.GuestOrExternalUserTypes'
        if ($guestTypes) { $includedUserList += "Guests/external: $guestTypes" }
        $excludedUserList = @($policy.Conditions.Users.ExcludeUsers | Where-Object { $_ })
        $guestTypes = Get-M365PropPath $policy 'Conditions.Users.ExcludeGuestsOrExternalUsers.GuestOrExternalUserTypes'
        if ($guestTypes) { $excludedUserList += "Guests/external: $guestTypes" }
        $includedUsers = if ($includedUserList.Count -gt 0) { $includedUserList -join "; " } else { "None" }
        $excludedUsers = if ($excludedUserList.Count -gt 0) { $excludedUserList -join "; " } else { "None" }
        $includedGroups = if ($policy.Conditions.Users.IncludeGroups) { $policy.Conditions.Users.IncludeGroups -join "; " } else { "None" }
        $excludedGroups = if ($policy.Conditions.Users.ExcludeGroups) { $policy.Conditions.Users.ExcludeGroups -join "; " } else { "None" }
        $includedRoles = if ($policy.Conditions.Users.IncludeRoles) { $policy.Conditions.Users.IncludeRoles -join "; " } else { "None" }
        $excludedRoles = if ($policy.Conditions.Users.ExcludeRoles) { $policy.Conditions.Users.ExcludeRoles -join "; " } else { "None" }

        # Applications
        $includedAppList = @($policy.Conditions.Applications.IncludeApplications | Where-Object { $_ })
        $includedAppList += @(Get-M365PropPath $policy 'Conditions.Applications.IncludeUserActions' | Where-Object { $_ } | ForEach-Object { "User action: $_" })
        $includedAppList += @(Get-M365PropPath $policy 'Conditions.Applications.IncludeAuthenticationContextClassReferences' | Where-Object { $_ } | ForEach-Object { "Authentication context: $_" })
        $includedApps = if ($includedAppList.Count -gt 0) { $includedAppList -join "; " } else { "None" }
        $excludedApps = if ($policy.Conditions.Applications.ExcludeApplications) { $policy.Conditions.Applications.ExcludeApplications -join "; " } else { "None" }

        # Platforms
        $includedPlatforms = if ($policy.Conditions.Platforms.IncludePlatforms) { $policy.Conditions.Platforms.IncludePlatforms -join "; " } else { "All" }
        $excludedPlatforms = if ($policy.Conditions.Platforms.ExcludePlatforms) { $policy.Conditions.Platforms.ExcludePlatforms -join "; " } else { "None" }

        # Locations
        $includedLocations = if ($policy.Conditions.Locations.IncludeLocations) { $policy.Conditions.Locations.IncludeLocations -join "; " } else { "All" }
        $excludedLocations = if ($policy.Conditions.Locations.ExcludeLocations) { $policy.Conditions.Locations.ExcludeLocations -join "; " } else { "None" }

        # Client app types
        $clientAppTypes = if ($policy.Conditions.ClientAppTypes) { $policy.Conditions.ClientAppTypes -join "; " } else { "All" }

        # Sign-in risk levels
        $signInRiskLevels = if ($policy.Conditions.SignInRiskLevels) { $policy.Conditions.SignInRiskLevels -join "; " } else { "Not Configured" }
        $userRiskLevels = if ($policy.Conditions.UserRiskLevels) { $policy.Conditions.UserRiskLevels -join "; " } else { "Not Configured" }

        # Grant controls
        $grantControls = "None"
        if ($policy.GrantControls) {
            $controls = @()
            if ($policy.GrantControls.BuiltInControls) {
                $controls += $policy.GrantControls.BuiltInControls
            }
            if ($policy.GrantControls.CustomAuthenticationFactors) {
                $controls += $policy.GrantControls.CustomAuthenticationFactors
            }
            $strength = Get-M365PropPath $policy 'GrantControls.AuthenticationStrength.DisplayName'
            if ($strength) { $controls += "Authentication strength: $strength" }
            $controls += @(Get-M365PropPath $policy 'GrantControls.TermsOfUse' | Where-Object { $_ } | ForEach-Object { "Terms of use: $_" })
            if ($controls.Count -gt 0) { $grantControls = $controls -join "; " }
        }

        # Session controls
        $sessionControls = @()
        if ($policy.SessionControls) {
            $session = $policy.SessionControls
            if (Test-M365ControlEnabled $session.ApplicationEnforcedRestrictions) {
                $sessionControls += "App Enforced Restrictions"
            }
            if (Test-M365ControlEnabled $session.CloudAppSecurity) {
                $mode = Get-M365PropValue $session.CloudAppSecurity 'CloudAppSecurityType'
                $sessionControls += if ($mode) { "Cloud App Security ($mode)" } else { "Cloud App Security" }
            }
            if (Test-M365ControlEnabled $session.PersistentBrowser) {
                $mode = Get-M365PropValue $session.PersistentBrowser 'Mode'
                $sessionControls += if ($mode) { "Persistent Browser ($mode)" } else { "Persistent Browser" }
            }
            if (Test-M365ControlEnabled $session.SignInFrequency) {
                $value = Get-M365PropValue $session.SignInFrequency 'Value'
                if ((Get-M365PropValue $session.SignInFrequency 'FrequencyInterval') -eq 'everyTime') { $sessionControls += "Sign-in Frequency (every time)" }
                elseif ($value) { $sessionControls += "Sign-in Frequency ($value $(Get-M365PropValue $session.SignInFrequency 'Type'))" }
                else { $sessionControls += "Sign-in Frequency" }
            }
            if ((Get-M365PropValue $session 'DisableResilienceDefaults') -eq $true) {
                $sessionControls += "Resilience Defaults Disabled"
            }
        }
        $sessionControlsStr = if ($sessionControls.Count -gt 0) { $sessionControls -join "; " } else { "None" }

        $obj = [PSCustomObject]@{
            PolicyName = $policy.DisplayName
            State = $policy.State
            CreatedDateTime = $policy.CreatedDateTime
            ModifiedDateTime = $policy.ModifiedDateTime
            IncludedUsers = $includedUsers
            ExcludedUsers = $excludedUsers
            IncludedGroups = $includedGroups
            ExcludedGroups = $excludedGroups
            IncludedRoles = $includedRoles
            ExcludedRoles = $excludedRoles
            IncludedApplications = $includedApps
            ExcludedApplications = $excludedApps
            IncludedPlatforms = $includedPlatforms
            ExcludedPlatforms = $excludedPlatforms
            IncludedLocations = $includedLocations
            ExcludedLocations = $excludedLocations
            ClientAppTypes = $clientAppTypes
            SignInRiskLevels = $signInRiskLevels
            UserRiskLevels = $userRiskLevels
            GrantControls = $grantControls
            GrantOperator = if ($grantControls -ne 'None' -and $policy.GrantControls.Operator) { $policy.GrantControls.Operator } else { "N/A" }
            SessionControls = $sessionControlsStr
            PolicyId = $policy.Id
        }

        $rows.Add($obj)
    }

    Write-Progress -Activity "Processing Conditional Access Policies" -Completed

    $notes = @('İlke atamalarını gözden geçirerek kapsamı ve çakışmaları kontrol edin.')
    if ($disabledCount -gt 0) { $notes += "$disabledCount devre dışı ilke var; gerekiyorsa etkinleştirin ya da silin." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ EnabledCount = $enabledCount; DisabledCount = $disabledCount; ReportOnlyCount = $reportOnlyCount }) `
        -Notes $notes
}
