function Get-M365PowerBIWorkspace {
    <#
    .SYNOPSIS
        Power BI calisma alanlarini, istege bagli veri kumelerini ve raporlarini toplar.
    .DESCRIPTION
        Acik bir Power BI oturumu gerekir: Connect-M365PowerBI
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: OrphanedCount, PremiumCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Workspace","Group","PersonalGroup","All")][string]$WorkspaceType = "All",
        [switch]$IncludeDatasets,
        [switch]$IncludeReports,
        [switch]$OrphanedOnly
    )
    Clear-M365ReadError
    # Retrieve workspaces
    Write-Host "Retrieving Power BI workspaces..." -ForegroundColor Cyan
    $rows = @()
    $orphanedCount = 0
    $premiumCount = 0

    $workspaces = @(Get-PowerBIWorkspace -Scope Organization -All)
    $workspaceTotal = $workspaces.Count

    Write-Host "Found $workspaceTotal workspace(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($workspace in $workspaces) {
        $progressCounter++
        if ($workspaceTotal -gt 0) {
            Write-Progress -Activity "Processing Workspaces" -Status "Workspace $progressCounter of $workspaceTotal" -PercentComplete (($progressCounter / $workspaceTotal) * 100)
        }

        $wsType = [string](Get-M365PropValue $workspace 'Type')

        # Filter by type
        if ($WorkspaceType -ne "All" -and $wsType -ne $WorkspaceType) { continue }

        # Check for admins
        $users = @(Get-M365PropValue $workspace 'Users')
        $admins = @($users | Where-Object { (Get-M365PropValue $_ 'AccessRight') -eq "Admin" })
        $isOrphaned = ($admins.Count -eq 0)

        if ($isOrphaned) { $orphanedCount++ }
        if ($OrphanedOnly -and -not $isOrphaned) { continue }

        # Check premium capacity
        $isPremium = [bool](Get-M365PropValue $workspace 'IsOnDedicatedCapacity')
        if ($isPremium) { $premiumCount++ }

        # Get datasets if requested
        $datasetCount = $null
        $datasetNames = "Not Retrieved"
        if ($IncludeDatasets) {
            try {
                $wsId = [string](Get-M365PropValue $workspace 'Id')
                $readFailed = $false
                $datasets = @(Invoke-M365Read -Source 'Çalışma alanı veri kümeleri (Get-PowerBIDataset)' -Failed ([ref]$readFailed) -ScriptBlock { Get-PowerBIDataset -Scope Organization -WorkspaceId $wsId })
                if ($readFailed) {
                    $datasetNames = 'Okunamadı'
                }
                elseif ($datasets.Count -gt 0) {
                    $datasetCount = $datasets.Count
                    $datasetNames = ($datasets | ForEach-Object { Get-M365PropValue $_ 'Name' }) -join "; "
                }
                else {
                    $datasetCount = 0
                    $datasetNames = "None"
                }
            }
            catch {
                $datasetNames = 'Okunamadı'
                Add-M365ReadError -Source 'Çalışma alanı veri kümeleri (Get-PowerBIDataset)' -Message $_.Exception.Message
            }
        }

        # Get reports if requested
        $reportCount = $null
        $reportNames = "Not Retrieved"
        if ($IncludeReports) {
            try {
                $wsId = [string](Get-M365PropValue $workspace 'Id')
                $readFailed = $false
                $reports = @(Invoke-M365Read -Source 'Çalışma alanı raporları (Get-PowerBIReport)' -Failed ([ref]$readFailed) -ScriptBlock { Get-PowerBIReport -Scope Organization -WorkspaceId $wsId })
                if ($readFailed) {
                    $reportNames = 'Okunamadı'
                }
                elseif ($reports.Count -gt 0) {
                    $reportCount = $reports.Count
                    $reportNames = ($reports | ForEach-Object { Get-M365PropValue $_ 'Name' }) -join "; "
                }
                else {
                    $reportCount = 0
                    $reportNames = "None"
                }
            }
            catch {
                $reportNames = 'Okunamadı'
                Add-M365ReadError -Source 'Çalışma alanı raporları (Get-PowerBIReport)' -Message $_.Exception.Message
            }
        }

        # Parse members
        $adminList = ($admins | ForEach-Object { Get-M365PropValue $_ 'UserPrincipalName' }) -join "; "
        $memberCount = $users.Count

        $obj = [PSCustomObject]@{
            WorkspaceName = Get-M365PropValue $workspace 'Name'
            WorkspaceId = Get-M365PropValue $workspace 'Id'
            Type = $wsType
            State = Get-M365PropValue $workspace 'State'
            IsOrphaned = $isOrphaned
            AdminCount = $admins.Count
            Admins = if ($adminList) { $adminList } else { "None" }
            TotalMembers = $memberCount
            DatasetCount = $datasetCount
            Datasets = $datasetNames
            ReportCount = $reportCount
            Reports = $reportNames
            IsPremium = $isPremium
            CapacityId = Get-M365PropValue $workspace 'CapacityId'
            Description = Get-M365PropValue $workspace 'Description'
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Workspaces" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ OrphanedCount = $orphanedCount; PremiumCount = $premiumCount })
}
