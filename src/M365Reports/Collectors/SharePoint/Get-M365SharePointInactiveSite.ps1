function Get-M365SharePointInactiveSite {
    <#
    .SYNOPSIS
        Hareketsiz ve sahipsiz SharePoint sitelerini toplar.
    .DESCRIPTION
        Acik bir SharePoint Online oturumu gerekir: Connect-M365SharePoint
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: OrphanedCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 3650)][int]$InactiveDays = 180,
        [switch]$OrphanedOnly,
        [int]$MinimumStorageGB
    )
    Clear-M365ReadError
    $rows = @()
    $orphanedCount = 0

    $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    $siteTotal = $sites.Count

    Write-Host "Found $siteTotal site(s). Analyzing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing Sites" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
        $storageUsedGB = [math]::Round($storageUsedMB / 1024, 2)

        $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
        $lastModified = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd') } else { "Never" }
        $daysSinceModified = if ($lastModifiedRaw) {
            (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days
        } else { $null }

        $isInactive = ($null -eq $daysSinceModified -or $daysSinceModified -gt $InactiveDays)
        $owner = [string](Get-M365PropValue $site 'Owner')
        $isOrphaned = [string]::IsNullOrWhiteSpace($owner)

        if ($isOrphaned) { $orphanedCount++ }

        if ($OrphanedOnly -and -not $isOrphaned) { continue }
        if ($MinimumStorageGB -and $storageUsedGB -lt $MinimumStorageGB) { continue }
        if (-not $isInactive -and -not $isOrphaned) { continue }

        $rows += [PSCustomObject]@{
            SiteUrl = Get-M365PropValue $site 'Url'
            Title = Get-M365PropValue $site 'Title'
            Owner = $owner
            LastModified = $lastModified
            DaysSinceModified = $daysSinceModified
            StorageUsedGB = $storageUsedGB
            IsInactive = $isInactive
            IsOrphaned = $isOrphaned
            Template = Get-M365PropValue $site 'Template'
            SharingCapability = Get-M365PropValue $site 'SharingCapability'
            LockState = Get-M365PropValue $site 'LockState'
            Status = if ($isOrphaned) { "Orphaned" } elseif ($isInactive) { "Inactive" } else { "Active" }
        }
    }

    Write-Progress -Activity "Analyzing Sites" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ OrphanedCount = $orphanedCount })
}
