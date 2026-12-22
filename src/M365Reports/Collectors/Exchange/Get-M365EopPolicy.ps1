function Get-M365EopPolicy {
    <#
    .SYNOPSIS
        Exchange Online Protection ve Defender for Office 365 ilkelerini kapsamlariyla toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Okunamayan ilke turleri ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    function New-M365EopRow {
        param([string]$PolicyType, $Policy, [string[]]$Properties, $Scope)
        $settings = @()
        foreach ($prop in $Properties) {
            $value = Get-M365PropValue $Policy $prop
            if ($null -eq $value -or "$value" -eq '') { continue }
            if ($value -is [array]) { $value = ($value -join ', ') }
            $settings += "$prop=$value"
        }

        # Safe Links ilkesinde "IsEnabled" yok; e-posta korumasi EnableSafeLinksForEmail (Learn, Set-SafeLinksPolicy).
        $isEnabled = Get-M365PropValue $Policy 'EnableSafeLinksForEmail'
        if ($null -eq $isEnabled) { $isEnabled = Get-M365PropValue $Policy 'Enabled' }
        if ($null -eq $isEnabled) { $isEnabled = Get-M365PropValue $Policy 'Enable' }

        [PSCustomObject]@{
            PolicyType = $PolicyType
            Name = Get-M365PropValue $Policy 'Name'
            IsDefault = Get-M365PropValue $Policy 'IsDefault'
            Enabled = $isEnabled
            Priority = if ($Scope) { $Scope.Priority } else { $null }
            AppliedTo = if ($Scope) { $Scope.AppliedTo } else { $null }
            RuleState = if ($Scope) { $Scope.RuleState } else { $null }
            KeySettings = if ($settings.Count -gt 0) { $settings -join '; ' } else { '' }
            Identity = Get-M365PropValue $Policy 'Identity'
        }
    }

    $rows = @()

    Write-Host "Retrieving EOP policies..." -ForegroundColor Cyan

    $contentPolicies = @(Invoke-M365Read -Source 'İstenmeyen posta (gelen) ilkeleri' -ScriptBlock { Get-HostedContentFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'İstenmeyen posta (gelen) kuralları (Get-HostedContentFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-HostedContentFilterRule })
    foreach ($p in $contentPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'HostedContentFilterPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'İçerik filtresi (spam)' -Policy $p -Scope $scope -Properties @('SpamAction', 'HighConfidenceSpamAction', 'PhishSpamAction', 'HighConfidencePhishAction', 'BulkSpamAction', 'BulkThreshold', 'QuarantineRetentionPeriod')
    }

    $outboundPolicies = @(Invoke-M365Read -Source 'İstenmeyen posta (giden) ilkeleri' -ScriptBlock { Get-HostedOutboundSpamFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'İstenmeyen posta (giden) kuralları (Get-HostedOutboundSpamFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-HostedOutboundSpamFilterRule })
    foreach ($p in $outboundPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'HostedOutboundSpamFilterPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'Giden spam filtresi' -Policy $p -Scope $scope -Properties @('RecipientLimitExternalPerHour', 'RecipientLimitInternalPerHour', 'ActionWhenThresholdReached', 'AutoForwardingMode')
    }

    $malwarePolicies = @(Invoke-M365Read -Source 'Kötü amaçlı yazılım ilkeleri' -ScriptBlock { Get-MalwareFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Kötü amaçlı yazılım kuralları (Get-MalwareFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-MalwareFilterRule })
    foreach ($p in $malwarePolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'MalwareFilterPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'Kötü amaçlı yazılım filtresi' -Policy $p -Scope $scope -Properties @('EnableFileFilter', 'FileTypeAction', 'FileTypes', 'ZapEnabled')
    }

    $safeLinksPolicies = @(Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { Get-SafeLinksPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Safe Links kuralları (Get-SafeLinksRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-SafeLinksRule })
    foreach ($p in $safeLinksPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'SafeLinksPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'Güvenli Bağlantılar' -Policy $p -Scope $scope -Properties @('EnableSafeLinksForTeams', 'EnableSafeLinksForOffice', 'TrackClicks', 'AllowClickThrough', 'ScanUrls', 'EnableForInternalSenders')
    }

    $safeAttachPolicies = @(Invoke-M365Read -Source 'Safe Attachments ilkeleri' -ScriptBlock { Get-SafeAttachmentPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Safe Attachments kuralları (Get-SafeAttachmentRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-SafeAttachmentRule })
    foreach ($p in $safeAttachPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'SafeAttachmentPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'Güvenli Ekler' -Policy $p -Scope $scope -Properties @('Action', 'Redirect', 'RedirectAddress')
    }

    $antiPhishPolicies = @(Invoke-M365Read -Source 'Anti-Phish ilkeleri' -ScriptBlock { Get-AntiPhishPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Anti-Phish kuralları (Get-AntiPhishRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-AntiPhishRule })
    foreach ($p in $antiPhishPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'AntiPhishPolicy' -RulesFailed $rulesFailed
        $rows += New-M365EopRow -PolicyType 'Kimlik avı önleme' -Policy $p -Scope $scope -Properties @('PhishThresholdLevel', 'EnableMailboxIntelligence', 'EnableSpoofIntelligence', 'TargetedUserProtectionAction')
    }

    $transportConfig = Invoke-M365Read -Source 'Taşıma (transport) yapılandırması' -ScriptBlock { Get-TransportConfig }
    if ($transportConfig) {
        $rows += New-M365EopRow -PolicyType 'Taşıma yapılandırması' -Policy $transportConfig -Properties @('SmtpClientAuthenticationDisabled', 'ExternalPostmasterAddress')
    }

    # RejectDirectSend tasima degil kurulus ayaridir (Learn, Set-OrganizationConfig).
    $orgConfig = Invoke-M365Read -Source 'Kuruluş yapılandırması (Get-OrganizationConfig)' -ScriptBlock { Get-OrganizationConfig }
    if ($orgConfig) {
        $rows += New-M365EopRow -PolicyType 'Kuruluş yapılandırması' -Policy $orgConfig -Properties @('RejectDirectSend')
    }

    Write-Host "Found $($rows.Count) policy/configuration record(s).`n" -ForegroundColor Green

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
