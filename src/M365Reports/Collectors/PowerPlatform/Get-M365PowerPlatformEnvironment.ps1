function Get-M365PowerPlatformEnvironment {
    <#
    .SYNOPSIS
        Power Platform ortamlarini, istege bagli kaynak sayilarini ve DLP ilkelerini toplar.
    .DESCRIPTION
        Acik bir Power Platform oturumu gerekir (yalnizca Windows PowerShell 5.1): Connect-M365PowerPlatform
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: ProductionCount, SandboxCount, TrialCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Production","Sandbox","Trial","Default","All")][string]$EnvironmentType = "All",
        [switch]$IncludeResourceCounts,
        [switch]$ShowDLPPolicies
    )
    Clear-M365ReadError
    # Retrieve environments
    Write-Host "Retrieving Power Platform environments..." -ForegroundColor Cyan
    $rows = @()
    $productionCount = 0
    $sandboxCount = 0
    $trialCount = 0

    $environments = @(Get-AdminPowerAppEnvironment)
    $environmentTotal = $environments.Count

    Write-Host "Found $environmentTotal environment(s). Analyzing...`n" -ForegroundColor Green

    # DLP ilkeleri bir kez okunur; hangi ortami kapsadigi FilterType / Environments ile bulunur.
    # (Get-AdminDlpPolicy'nin -EnvironmentName parametresi yoktur.)
    $dlpFailed = $false
    $allPolicies = @()
    if ($ShowDLPPolicies) {
        $allPolicies = @(Invoke-M365Read -Source 'DLP ilkeleri (Get-AdminDlpPolicy)' -Failed ([ref]$dlpFailed) -ScriptBlock { Get-AdminDlpPolicy } | Where-Object { $null -ne $_ })
    }

    $progressCounter = 0

    foreach ($environment in $environments) {
        $progressCounter++
        Write-Progress -Activity "Processing Environments" -Status "Environment $progressCounter of $environmentTotal`: $($environment.DisplayName)" -PercentComplete (($progressCounter / $environmentTotal) * 100)

        $envType = [string](Get-M365PropValue $environment 'EnvironmentType')

        # Count by type
        switch ($envType) {
            "Production" { $productionCount++ }
            "Sandbox" { $sandboxCount++ }
            "Trial" { $trialCount++ }
        }

        # Filter by type
        if ($EnvironmentType -ne "All" -and $envType -ne $EnvironmentType) {
            continue
        }

        # Get resource counts if requested
        # Istenmeyen veya okunamayan sayi bos kalir (0 degil).
        $appCount = $null
        $flowCount = $null
        $connectorCount = $null

        if ($IncludeResourceCounts) {
            try {
                $appsFailed = $flowsFailed = $connectorsFailed = $false
                $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
                $apps = @(Invoke-M365Read -Source 'Ortam uygulamaları (Get-AdminPowerApp)' -Failed ([ref]$appsFailed) -ScriptBlock { Get-AdminPowerApp -EnvironmentName $envId })
                $flows = @(Invoke-M365Read -Source 'Ortam akışları (Get-AdminFlow)' -Failed ([ref]$flowsFailed) -ScriptBlock { Get-AdminFlow -EnvironmentName $envId })
                $connectors = @(Invoke-M365Read -Source 'Ortam bağlayıcıları (Get-AdminPowerAppConnector)' -Failed ([ref]$connectorsFailed) -ScriptBlock { Get-AdminPowerAppConnector -EnvironmentName $envId })

                if (-not $appsFailed) { $appCount = $apps.Count }
                if (-not $flowsFailed) { $flowCount = $flows.Count }
                if (-not $connectorsFailed) { $connectorCount = $connectors.Count }
            }
            catch {
                Add-M365ReadError -Source 'Ortam kaynak sayıları' -Message $_.Exception.Message
            }
        }

        # Get DLP policies if requested
        $dlpPolicies = "Not Retrieved"
        if ($ShowDLPPolicies) {
            $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
            $names = @(foreach ($policy in $allPolicies) {
                $applies = Test-M365DlpPolicyApplies -Policy $policy -EnvironmentName $envId
                if ($applies -eq $false) { continue }
                $policyName = [string](Get-M365PropValue $policy 'DisplayName')
                if ($null -eq $applies) { "$policyName (kapsamı bilinmiyor)" } else { $policyName }
            })
            $dlpPolicies = if ($dlpFailed) { 'Okunamadı' } elseif ($names.Count -gt 0) { $names -join "; " } else { "None" }
        }

        # Parse security settings
        $securityGroup = Get-M365PropValue $environment 'SecurityGroupId'
        if (-not $securityGroup) { $securityGroup = "None" }

        $obj = [PSCustomObject]@{
            EnvironmentName = Get-M365PropValue $environment 'DisplayName'
            EnvironmentId = Get-M365PropValue $environment 'EnvironmentName'
            Type = $envType
            Region = Get-M365PropValue $environment 'Location'
            CreatedTime = Get-M365PropValue $environment 'CreatedTime'
            CreatedBy = Get-M365PropPath $environment 'CreatedBy.DisplayName'
            IsDefault = Get-M365PropValue $environment 'IsDefault'
            SecurityGroupId = $securityGroup
            PowerAppsCount = $appCount
            FlowsCount = $flowCount
            ConnectorsCount = $connectorCount
            DLPPolicies = $dlpPolicies
            InternalState = Get-M365PropValue $environment 'CommonDataServiceDatabaseProvisioningState'
            RuntimeState = Get-M365PropPath $environment 'Internal.properties.linkedEnvironmentMetadata.instanceState'
            LinkedEnvironmentUrl = Get-M365PropPath $environment 'Internal.properties.linkedEnvironmentMetadata.instanceUrl'
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Environments" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ ProductionCount = $productionCount; SandboxCount = $sandboxCount; TrialCount = $trialCount })
}
