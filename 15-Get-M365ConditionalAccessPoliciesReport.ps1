<#
====================================================================================
Script Name: 15-Get-M365ConditionalAccessPoliciesReport.ps1
Description: M365 reporting script (pre-release)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (will be validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("enabled","disabled","enabledForReportingButNotEnforced","All")]
    [string]$State = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$PolicyName,
    
    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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
Write-Host "Microsoft 365 Conditional Access Policies Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("Policy.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve Conditional Access policies
Write-Host "Retrieving Conditional Access policies..." -ForegroundColor Cyan
$results = @()
$enabledCount = 0
$disabledCount = 0
$reportOnlyCount = 0

# Graph SDK ic ice nesneleri hic $null dondurmez; ayarlanmamis bir denetim de "var" gorunur.
# Bu yuzden nesnenin varligina degil IsEnabled degerine bakilir (D-033).
function Test-M365ControlEnabled {
    param($Control)
    return ($null -ne $Control -and (Get-M365PropValue $Control 'IsEnabled') -eq $true)
}

try {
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
        
        $results += $obj
    }
    
    Write-Progress -Activity "Processing Conditional Access Policies" -Completed
}
catch {
    Write-Host "Error retrieving Conditional Access policies: $_" -ForegroundColor Red
    Write-Host "Note: This feature requires Azure AD Premium P1 or P2 licensing.`n" -ForegroundColor Yellow
    Disconnect-MgGraph | Out-Null
    Stop-M365Script -Message "Error retrieving Conditional Access policies: $_" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Conditional Access Policy Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($results.Count)" -ForegroundColor White
    Write-Host "  Enabled Policies: $enabledCount" -ForegroundColor Green
    Write-Host "  Report-Only Policies: $reportOnlyCount" -ForegroundColor Yellow
    Write-Host "  Disabled Policies: $disabledCount" -ForegroundColor Red
    
    $caCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='State'; Label='Durum' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='IncludedUsers'; Label='Dahil kullanıcılar' },
        @{ Name='ExcludedUsers'; Label='Hariç kullanıcılar' },
        @{ Name='IncludedGroups'; Label='Dahil gruplar' },
        @{ Name='ExcludedGroups'; Label='Hariç gruplar' },
        @{ Name='IncludedRoles'; Label='Dahil roller' },
        @{ Name='ExcludedRoles'; Label='Hariç roller' },
        @{ Name='IncludedApplications'; Label='Dahil uygulamalar' },
        @{ Name='ExcludedApplications'; Label='Hariç uygulamalar' },
        @{ Name='IncludedPlatforms'; Label='Dahil platformlar' },
        @{ Name='ExcludedPlatforms'; Label='Hariç platformlar' },
        @{ Name='IncludedLocations'; Label='Dahil konumlar' },
        @{ Name='ExcludedLocations'; Label='Hariç konumlar' },
        @{ Name='ClientAppTypes'; Label='İstemci uygulama türleri' },
        @{ Name='SignInRiskLevels'; Label='Oturum risk düzeyleri' },
        @{ Name='UserRiskLevels'; Label='Kullanıcı risk düzeyleri' },
        @{ Name='GrantControls'; Label='Erişim denetimleri' },
        @{ Name='GrantOperator'; Label='Denetim operatörü' },
        @{ Name='SessionControls'; Label='Oturum denetimleri' }
    )
    $caSummary = @(
        @{ Label='Toplam ilke'; Value=$results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Yalnızca rapor'; Value=$reportOnlyCount; Tone=$(if ($reportOnlyCount -gt 0) { 'warn' } else { 'info' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $caNotes = @('İlke atamalarını gözden geçirerek kapsamı ve çakışmaları kontrol edin.')
    if ($disabledCount -gt 0) { $caNotes += "$disabledCount devre dışı ilke var; gerekiyorsa etkinleştirin ya da silin." }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Koşullu Erişim İlkeleri Raporu' `
        -Subtitle 'Entra ID Conditional Access ilkeleri ve yapılandırma özeti' `
        -BaseName 'M365_Kosullu_Erisim' `
        -Columns $caCols -Summary $caSummary -Notes $caNotes `
        -BadgeRules @{ State = @{ 'enabled' = 'ok'; 'disabled' = 'bad'; 'enabledForReportingButNotEnforced' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Conditional Access policies found matching the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: Requires Azure AD Premium P1 or P2 licensing.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
