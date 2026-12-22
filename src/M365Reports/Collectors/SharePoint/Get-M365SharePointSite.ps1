function Get-M365SharePointSite {
    <#
    .SYNOPSIS
        SharePoint site koleksiyonlarinin envanterini toplar.
    .DESCRIPTION
        Acik bir SharePoint Online oturumu gerekir: Connect-M365SharePoint
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeOneDrive
    )
    Clear-M365ReadError
    Write-Host "Retrieving site collections..." -ForegroundColor Cyan
    $rows = @()

    if ($IncludeOneDrive) {
        $sites = @(Get-SPOSite -Limit All)
    }
    else {
        $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal site collection(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Processing Sites" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
        $storageQuotaMB = [double](Get-M365PropValue $site 'StorageQuota')
        $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
        $template = [string](Get-M365PropValue $site 'Template')

        $rows += [PSCustomObject]@{
            SiteUrl = Get-M365PropValue $site 'Url'
            Title = Get-M365PropValue $site 'Title'
            Owner = Get-M365PropValue $site 'Owner'
            Template = $template
            StorageUsedGB = [math]::Round($storageUsedMB / 1024, 2)
            StorageQuotaGB = [math]::Round($storageQuotaMB / 1024, 2)
            SharingCapability = Get-M365PropValue $site 'SharingCapability'
            LockState = Get-M365PropValue $site 'LockState'
            Status = Get-M365PropValue $site 'Status'
            LastModified = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd') } else { "Never" }
            DaysSinceModified = if ($lastModifiedRaw) { (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days } else { $null }
            IsOneDrive = ($template -eq 'SPSPERS#10')
        }
    }

    Write-Progress -Activity "Processing Sites" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
