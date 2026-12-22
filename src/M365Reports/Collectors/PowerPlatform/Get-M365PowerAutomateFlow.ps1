function Get-M365PowerAutomateFlow {
    <#
    .SYNOPSIS
        Power Automate akislarini toplar.
    .DESCRIPTION
        Acik bir Power Platform oturumu gerekir (yalnizca Windows PowerShell 5.1): Connect-M365PowerPlatform
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: EnabledCount, DisabledCount.
    #>
    [CmdletBinding()]
    param(
        [string]$EnvironmentName,
        [ValidateSet("Started","Stopped","Suspended","All")][string]$FlowState = "All",
        [switch]$EnabledOnly,
        [switch]$IncludeConnections
    )
    Clear-M365ReadError
    # Retrieve flows
    Write-Host "Retrieving Power Automate flows..." -ForegroundColor Cyan
    $rows = @()
    $enabledCount = 0
    $disabledCount = 0

    if ($EnvironmentName) {
        $flows = @(Get-AdminFlow -EnvironmentName $EnvironmentName)
    }
    else {
        $environments = @(Get-AdminPowerAppEnvironment)
        $collected = New-Object System.Collections.ArrayList

        foreach ($environment in $environments) {
            $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
            Write-Host "Scanning environment: $($environment.DisplayName)" -ForegroundColor Cyan
            $envFlows = @(Invoke-M365Read -Source 'Ortam akışları (Get-AdminFlow)' -ScriptBlock { Get-AdminFlow -EnvironmentName $envId })
            foreach ($f in $envFlows) { $null = $collected.Add($f) }
        }
        $flows = @($collected)
    }

    $flowTotal = $flows.Count
    Write-Host "Found $flowTotal flow(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($flow in $flows) {
        $progressCounter++
        if ($flowTotal -gt 0) {
            Write-Progress -Activity "Processing Flows" -Status "Flow $progressCounter of $flowTotal" -PercentComplete (($progressCounter / $flowTotal) * 100)
        }

        $flowEnabled = [bool](Get-M365PropValue $flow 'Enabled')
        $stateValue = [string](Get-M365PropPath $flow 'Internal.properties.state')

        if ($flowEnabled) { $enabledCount++ } else { $disabledCount++ }

        if ($EnabledOnly -and -not $flowEnabled) { continue }
        if ($FlowState -ne "All" -and $stateValue -ne $FlowState) { continue }

        # Liste yaniti yalnizca kimlik, durum ve tarihleri icerir (Learn: List Flows as Admin V2).
        # Baglantilar, tetikleyici ve olusturan icin akis tek tek okunur.
        $connections = "Not Retrieved"
        $triggerType = "Not Retrieved"
        $detail = $flow
        if ($IncludeConnections) {
            $flowId = [string](Get-M365PropValue $flow 'FlowName')
            $flowEnv = [string](Get-M365PropValue $flow 'EnvironmentName')
            if (-not $flowEnv) { $flowEnv = $EnvironmentName }
            $detailFailed = $false
            $read = Invoke-M365Read -Source 'Akış ayrıntısı (Get-AdminFlow -FlowName)' -Failed ([ref]$detailFailed) -ScriptBlock { Get-AdminFlow -FlowName $flowId -EnvironmentName $flowEnv }
            if ($detailFailed -or $null -eq $read) {
                $connections = 'Okunamadı'
                $triggerType = 'Okunamadı'
            }
            else {
                $detail = $read
                # connectionReferences dizi (Learn) veya ad -> baglanti sozlugu olabilir.
                $refs = Get-M365PropPath $detail 'Internal.properties.connectionReferences'
                # Tek elemanli dizi PowerShell'de tek nesneye acilir; kendi displayName'i varsa baglantinin kendisidir.
                $items = @(foreach ($ref in @($refs)) {
                    if ($null -eq $ref) { continue }
                    if ($null -ne (Get-M365PropValue $ref 'displayName')) { $ref }
                    else { $ref.PSObject.Properties | ForEach-Object { $_.Value } }
                })
                $connNames = @($items | ForEach-Object { Get-M365PropValue $_ 'displayName' } | Where-Object { $_ })
                $connections = if ($connNames.Count -gt 0) { $connNames -join "; " } else { "None" }

                $triggers = @(Get-M365PropPath $detail 'Internal.properties.definitionSummary.triggers' | Where-Object { $null -ne $_ })
                $triggerType = if ($triggers.Count -gt 0) { [string](Get-M365PropValue $triggers[0] 'type') } else { '' }
            }
        }

        # Olusturan nesnesi ad veya UPN icermez; yalnizca objectId / userId (Learn: UserIdentity).
        $creatorId = Get-M365PropPath $detail 'CreatedBy.objectId'
        if (-not $creatorId) { $creatorId = Get-M365PropPath $detail 'CreatedBy.userId' }

        $obj = [PSCustomObject]@{
            FlowName = Get-M365PropValue $flow 'DisplayName'
            FlowId = Get-M365PropValue $flow 'FlowName'
            Environment = Get-M365PropValue $flow 'EnvironmentName'
            Enabled = $flowEnabled
            State = $stateValue
            CreatedTime = Get-M365PropValue $flow 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $flow 'LastModifiedTime'
            CreatedBy = $creatorId
            TriggerType = $triggerType
            Connections = $connections
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Flows" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ EnabledCount = $enabledCount; DisabledCount = $disabledCount })
}
