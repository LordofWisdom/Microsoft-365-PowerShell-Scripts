function Get-M365SharePointHubSite {
    <#
    .SYNOPSIS
        SharePoint hub sitelerini ve izinlerini toplar.
    .DESCRIPTION
        Acik bir SharePoint Online oturumu gerekir: Connect-M365SharePoint
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    Write-Host "Retrieving hub sites..." -ForegroundColor Cyan
    $rows = @()

    $hubs = @(Get-SPOHubSite)
    $hubTotal = $hubs.Count

    Write-Host "Found $hubTotal hub site(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($hub in $hubs) {
        $progressCounter++
        if ($hubTotal -gt 0) {
            Write-Progress -Activity "Processing Hub Sites" -Status "Hub $progressCounter of $hubTotal" -PercentComplete (($progressCounter / $hubTotal) * 100)
        }

        $permissions = @(Get-M365PropValue $hub 'Permissions' | Where-Object { $null -ne $_ })
        $hubId = Get-M365PropValue $hub 'ID'
        if (-not $hubId) { $hubId = Get-M365PropValue $hub 'Id' }

        $rows += [PSCustomObject]@{
            HubTitle = Get-M365PropValue $hub 'Title'
            HubId = $hubId
            SiteId = Get-M365PropValue $hub 'SiteId'
            Description = Get-M365PropValue $hub 'Description'
            PermissionCount = $permissions.Count
            Permissions = if ($permissions.Count -gt 0) { $permissions -join "; " } else { "None" }
        }
    }

    Write-Progress -Activity "Processing Hub Sites" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
