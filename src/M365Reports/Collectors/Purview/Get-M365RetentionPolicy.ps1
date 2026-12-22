function Get-M365RetentionPolicy {
    <#
    .SYNOPSIS
        Saklama ilkelerini ve istege bagli saklama etiketlerini toplar.
    .DESCRIPTION
        Acik bir Security & Compliance oturumu gerekir: Connect-M365Compliance
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: PolicyCount, EnabledCount, DisabledCount, LabelCount, LabelsFailed.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Exchange","SharePoint","OneDrive","Teams","All")][string]$Workload = "All",
        [switch]$IncludeLabels,
        [switch]$EnabledOnly
    )
    Clear-M365ReadError
    function Test-M365RetentionLocation {
        param($Policy, [string]$Name)
        $value = Get-M365PropValue $Policy $Name
        if ($null -eq $value) { return $false }
        if ($value -is [string]) { return -not [string]::IsNullOrWhiteSpace($value) }
        return (@($value).Count -gt 0)
    }

    $rows = @()
    $policyCount = 0
    $labelCount = 0
    $labelsFailed = $false
    $enabledCount = 0
    $disabledCount = 0

    # Learn: -DistributionDetail verilmezse *Location degerleri dogru gelmez.
    $policies = @(Get-RetentionCompliancePolicy -DistributionDetail -ErrorAction Stop)
    $policyTotal = $policies.Count
    Write-Host "Found $policyTotal retention policy/policies.`n" -ForegroundColor Green

    foreach ($policy in $policies) {
        $isEnabled = [bool](Get-M365PropValue $policy 'Enabled')

        if ($EnabledOnly -and -not $isEnabled) { continue }

        $locations = @()
        if (Test-M365RetentionLocation $policy 'ExchangeLocation') { $locations += "Exchange" }
        if (Test-M365RetentionLocation $policy 'SharePointLocation') { $locations += "SharePoint" }
        if (Test-M365RetentionLocation $policy 'OneDriveLocation') { $locations += "OneDrive" }
        if ((Test-M365RetentionLocation $policy 'TeamsChannelLocation') -or (Test-M365RetentionLocation $policy 'TeamsChatLocation')) { $locations += "Teams" }
        if (Test-M365RetentionLocation $policy 'ModernGroupLocation') { $locations += "Microsoft 365 Groups" }
        if (Test-M365RetentionLocation $policy 'PublicFolderLocation') { $locations += "Public Folders" }
        if (Test-M365RetentionLocation $policy 'SkypeLocation') { $locations += "Skype" }
        $isAdaptive = Test-M365RetentionLocation $policy 'AdaptiveScopeLocation'

        $locationsStr = $locations -join ", "

        if ($Workload -ne "All" -and -not ($locations -contains $Workload)) { continue }
        if ($isEnabled) { $enabledCount++ } else { $disabledCount++ }

        $policyName = [string](Get-M365PropValue $policy 'Name')
        $rulesFailed = $false
        $rules = @(Invoke-M365Read -Source 'Saklama ilkesi kuralları (Get-RetentionComplianceRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-RetentionComplianceRule -Policy $policyName } | Where-Object { $null -ne $_ })
        $firstRule = if ($rules.Count -gt 0) { $rules[0] } else { $null }

        $retentionDuration = if ($firstRule) { Get-M365PropValue $firstRule 'RetentionDuration' } else { $null }
        $retentionAction = if ($firstRule) { Get-M365PropValue $firstRule 'RetentionComplianceAction' } else { $null }

        $rows += [PSCustomObject]@{
            PolicyName = $policyName
            RecordType = "Policy"
            Enabled = $isEnabled
            Mode = Get-M365PropValue $policy 'Mode'
            Workloads = if ($locationsStr) { $locationsStr } elseif ($isAdaptive) { 'Adaptive scope' } else { '' }
            RetentionDuration = if ($rulesFailed) { 'Okunamadı' } elseif ($null -ne $retentionDuration) { $retentionDuration } else { "Not Set" }
            RetentionAction = if ($rulesFailed) { 'Okunamadı' } elseif ($retentionAction) { $retentionAction } else { "Not Set" }
            IsAdaptive = $isAdaptive
            CreatedBy = Get-M365PropValue $policy 'CreatedBy'
            WhenCreated = Get-M365PropValue $policy 'WhenCreatedUTC'
            WhenChanged = Get-M365PropValue $policy 'WhenChangedUTC'
        }
        $policyCount++
    }

    if ($IncludeLabels) {
        $labels = @(Invoke-M365Read -Source 'Saklama etiketleri (Get-ComplianceTag)' -Failed ([ref]$labelsFailed) -ScriptBlock { Get-ComplianceTag } | Where-Object { $null -ne $_ })
        Write-Host "Found $($labels.Count) retention label(s).`n" -ForegroundColor Green

        foreach ($label in $labels) {
            $rows += [PSCustomObject]@{
                PolicyName = Get-M365PropValue $label 'Name'
                RecordType = "Label"
                Enabled = "N/A"
                Mode = "Label"
                Workloads = "Label"
                RetentionDuration = Get-M365PropValue $label 'RetentionDuration'
                RetentionAction = Get-M365PropValue $label 'RetentionAction'
                IsAdaptive = $false
                CreatedBy = Get-M365PropValue $label 'CreatedBy'
                WhenCreated = Get-M365PropValue $label 'WhenCreatedUTC'
                WhenChanged = Get-M365PropValue $label 'WhenChangedUTC'
            }
            $labelCount++
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ PolicyCount = $policyCount; EnabledCount = $enabledCount; DisabledCount = $disabledCount; LabelCount = $labelCount; LabelsFailed = $labelsFailed })
}
