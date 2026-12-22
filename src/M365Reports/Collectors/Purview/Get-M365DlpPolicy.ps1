function Get-M365DlpPolicy {
    <#
    .SYNOPSIS
        Veri kaybi onleme (DLP) ilkelerini, kurallarini ve istege bagli olaylarini toplar.
    .DESCRIPTION
        Acik bir Security & Compliance oturumu gerekir: Connect-M365Compliance
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: PolicyTotal, EnabledCount, DisabledCount, IncidentCount, IncidentsFailed.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Exchange","SharePoint","OneDriveForBusiness","Teams","All")][string]$Workload = "All",
        [switch]$EnabledOnly,
        [switch]$IncludeIncidents,
        [datetime]$IncidentStartDate = (Get-Date).AddDays(-7)
    )
    Clear-M365ReadError
    function Test-M365DlpLocation {
        param($Policy, [string]$Name)
        $value = Get-M365PropValue $Policy $Name
        if ($null -eq $value) { return $false }
        if ($value -is [string]) { return -not [string]::IsNullOrWhiteSpace($value) }
        return (@($value).Count -gt 0)
    }

    # Learn (New-DlpComplianceRule): kosul PswsHashtable[] turundedir. Basit bicim @{Name=...}, gruplu bicim
    # @{operator; groups=@(@{operator; name; sensitivetypes=@(@{name=...}); labels=@(@{name=...})})}. Grup adi
    # ("Default" gibi) bilgi turu degildir; yalnizca icindeki tur ve etiket adlari alinir.
    function Get-M365DlpConditionName {
        param($Condition)
        foreach ($item in @($Condition | Where-Object { $null -ne $_ })) {
            $read = { param($Key) if ($item -is [System.Collections.IDictionary]) { foreach ($k in @($item.Keys)) { if ([string]$k -eq $Key) { return $item[$k] } } } else { Get-M365PropValue $item $Key } }
            $children = @('groups', 'sensitivetypes', 'labels' | ForEach-Object { & $read $_ } | Where-Object { $null -ne $_ })
            if ($children.Count -gt 0) { Get-M365DlpConditionName $children }
            else { $n = [string](& $read 'name'); if ($n) { $n } }
        }
    }

    # Retrieve DLP policies
    Write-Host "Retrieving DLP policies..." -ForegroundColor Cyan
    $rows = @()
    $enabledCount = 0
    $disabledCount = 0
    $incidentCount = 0
    $incidentsFailed = $false
    $policyTotal = 0

    $dlpPolicies = @(Get-DlpCompliancePolicy -ErrorAction Stop)
    $policyTotal = $dlpPolicies.Count

    Write-Host "Found $policyTotal DLP policy/policies. Analyzing configurations...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($policy in $dlpPolicies) {
        $progressCounter++
        if ($policyTotal -gt 0) {
            Write-Progress -Activity "Processing DLP Policies" -Status "Policy $progressCounter of $policyTotal" -PercentComplete (($progressCounter / $policyTotal) * 100)
        }

        $isEnabled = [bool](Get-M365PropValue $policy 'Enabled')

        # Filter by status
        if ($EnabledOnly -and -not $isEnabled) {
            continue
        }

        # Get policy rules
        $policyName = [string](Get-M365PropValue $policy 'Name')
        $rulesFailed = $false
        $policyRules = @(Invoke-M365Read -Source 'DLP ilke kuralları (Get-DlpComplianceRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-DlpComplianceRule -Policy $policyName })

        # Parse workload locations
        $locations = @()
        if (Test-M365DlpLocation $policy 'ExchangeLocation') { $locations += "Exchange" }
        if (Test-M365DlpLocation $policy 'SharePointLocation') { $locations += "SharePoint" }
        if (Test-M365DlpLocation $policy 'OneDriveLocation') { $locations += "OneDrive" }
        if (Test-M365DlpLocation $policy 'TeamsLocation') { $locations += "Teams" }
        if (Test-M365DlpLocation $policy 'EndpointDlpLocation') { $locations += "Endpoint" }
        if (Test-M365DlpLocation $policy 'ThirdPartyAppDlpLocation') { $locations += "Cloud Apps" }
        if (Test-M365DlpLocation $policy 'OnPremisesScannerDlpLocation') { $locations += "On-premises" }
        if (Test-M365DlpLocation $policy 'PowerBIDlpLocation') { $locations += "Power BI" }

        $locationsStr = $locations -join ", "

        # Filter by workload
        if ($Workload -ne "All") {
            if ($Workload -eq "OneDriveForBusiness") {
                if (-not (Test-M365DlpLocation $policy 'OneDriveLocation')) { continue }
            }
            elseif (-not ($locations -contains $Workload)) {
                continue
            }
        }

        # Sayilar rapordaki satirlarla ayni kumeyi saysin (-Workload filtresinden sonra)
        if ($isEnabled) { $enabledCount++ } else { $disabledCount++ }

        # Get sensitive information types
        $sensitiveTypes = @(foreach ($rule in $policyRules) { Get-M365DlpConditionName (Get-M365PropValue $rule 'ContentContainsSensitiveInformation') })
        $sensitiveTypesStr = ($sensitiveTypes | Select-Object -Unique) -join "; "

        # Parse actions
        $actions = @()
        foreach ($rule in $policyRules) {
            if (Get-M365PropValue $rule 'BlockAccess') { $actions += "BlockAccess" }
            if (Get-M365PropValue $rule 'NotifyUser') { $actions += "NotifyUser" }
            if (Get-M365PropValue $rule 'GenerateIncidentReport') { $actions += "GenerateIncidentReport" }
            if (Get-M365PropValue $rule 'GenerateAlert') { $actions += "GenerateAlert" }
        }
        $actionsStr = ($actions | Select-Object -Unique) -join "; "

        $rows += [PSCustomObject]@{
            PolicyName = $policyName
            Enabled = $isEnabled
            Mode = Get-M365PropValue $policy 'Mode'
            Workloads = $locationsStr
            RuleCount = if ($rulesFailed) { $null } else { $policyRules.Count }
            SensitiveInfoTypes = if ($rulesFailed) { 'Okunamadı' } else { $sensitiveTypesStr }
            Actions = if ($rulesFailed) { 'Okunamadı' } else { $actionsStr }
            Priority = Get-M365PropValue $policy 'Priority'
            CreatedBy = Get-M365PropValue $policy 'CreatedBy'
            ModifiedBy = Get-M365PropValue $policy 'LastModifiedBy'
            WhenCreated = Get-M365PropValue $policy 'WhenCreatedUTC'
            WhenChanged = Get-M365PropValue $policy 'WhenChangedUTC'
            Comment = Get-M365PropValue $policy 'Comment'
            PolicyGuid = Get-M365PropValue $policy 'Guid'
        }
    }

    Write-Progress -Activity "Processing DLP Policies" -Completed

    # Get DLP incidents if requested
    if ($IncludeIncidents) {
        Write-Host "`nRetrieving DLP policy match incidents..." -ForegroundColor Cyan

        try {
            # Learn: Get-DlpDetailReport kullanimdan kaldirildi; yerine Export-ActivityExplorerData.
            if (-not (Get-Command -Name 'Get-DlpDetailReport' -ErrorAction SilentlyContinue)) {
                throw 'Microsoft bu cmdlet''i kullanımdan kaldırdı. DLP olayları için Purview Etkinlik gezginini veya Export-ActivityExplorerData cmdlet''ini kullanın.'
            }
            $incidents = @(Invoke-M365Read -Source 'DLP olay ayrıntıları (Get-DlpDetailReport)' -Failed ([ref]$incidentsFailed) -ScriptBlock { Get-DlpDetailReport -StartDate $IncidentStartDate -EndDate (Get-Date) })
            $incidentCount = $incidents.Count

            if ($incidentCount -gt 0) {
                Write-Host "Found $incidentCount DLP incident(s) since $($IncidentStartDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Green

                foreach ($incident in $incidents) {
                    $rows += [PSCustomObject]@{
                        PolicyName = Get-M365PropValue $incident 'DLPPolicy'
                        EventType = Get-M365PropValue $incident 'EventType'
                        IncidentDate = Get-M365PropValue $incident 'Date'
                        User = Get-M365PropValue $incident 'Actor'
                        Workloads = Get-M365PropValue $incident 'Source'
                        FileName = Get-M365PropValue $incident 'Title'
                        Location = Get-M365PropValue $incident 'Location'
                        SensitiveInfoTypes = Get-M365PropValue $incident 'SensitiveInformationType'
                        Actions = Get-M365PropValue $incident 'Action'
                        IncidentId = Get-M365PropValue $incident 'ObjectId'
                    }
                }
            }
        }
        catch {
            $incidentsFailed = $true
            Add-M365ReadError -Source 'DLP olay ayrıntıları (Get-DlpDetailReport)' -Message $_.Exception.Message
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ PolicyTotal = $policyTotal; EnabledCount = $enabledCount; DisabledCount = $disabledCount; IncidentCount = $incidentCount; IncidentsFailed = $incidentsFailed })
}
