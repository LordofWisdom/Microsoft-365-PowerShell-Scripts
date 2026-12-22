function Get-M365OneDriveUsage {
    <#
    .SYNOPSIS
        OneDrive alanlarinin kota kullanimini ve hareketsizligini toplar.
    .DESCRIPTION
        Acik SharePoint Online ve Microsoft Graph oturumlari gerekir: Connect-M365SharePoint;
        Connect-M365GraphService -Scopes 'User.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalStorageGB, TotalUsedGB, InactiveCount, OverQuotaCount.
    #>
    [CmdletBinding()]
    param(
        [string]$UserPrincipalName,
        [int]$MinimumStorageGB,
        [ValidateRange(1, 3650)][int]$InactiveDays = 90,
        [switch]$InactiveSitesOnly,
        [switch]$OverQuotaOnly
    )
    if ($UserPrincipalName) {
        $UserPrincipalName = $UserPrincipalName.Trim()
        if (-not (Test-M365UserPrincipalName $UserPrincipalName)) { throw "Gecersiz UserPrincipalName: '$UserPrincipalName'." }
    }
    Clear-M365ReadError
    # Retrieve OneDrive sites
    Write-Host "Retrieving OneDrive for Business sites..." -ForegroundColor Cyan
    $rows = @()
    $totalStorageGB = 0
    $totalUsedGB = 0
    $inactiveCount = 0
    $overQuotaCount = 0

    # Learn (Get-SPOSite -Filter): Template yalnizca filtredeki tek ozellikse kullanilabilir ve
    # SharePoint filtresinde tirnak kacisi belgelenmemis. Bu yuzden sunucuya yalnizca Template
    # gider; sahip (Owner) eslesmesi istemcide yapilir (Faz 5.3, D-027).
    $sites = @(Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Template -eq 'SPSPERS#10'")
    if ($UserPrincipalName) {
        $sites = @($sites | Where-Object { [string]$_.Owner -eq $UserPrincipalName })
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal OneDrive site(s). Analyzing storage usage...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing OneDrive Sites" -Status "Site $progressCounter of $siteTotal`: $(Get-M365PropValue $site 'Owner')" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        try {
            # Calculate storage metrics
            $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
            $storageQuotaMB = [double](Get-M365PropValue $site 'StorageQuota')
            $storageUsedGB = [math]::Round($storageUsedMB / 1024, 2)
            $storageQuotaGB = [math]::Round($storageQuotaMB / 1024, 2)
            $percentUsed = if ($storageQuotaGB -gt 0) { [math]::Round(($storageUsedGB / $storageQuotaGB) * 100, 2) } else { 0 }

            # Determine activity status
            $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
            $daysSinceModified = if ($lastModifiedRaw) {
                (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days
            } else {
                $null
            }

            $isInactive = ($null -eq $daysSinceModified -or $daysSinceModified -gt $InactiveDays)
            $isOverQuota = ($percentUsed -gt 100)

            if ($isInactive) { $inactiveCount++ }
            if ($isOverQuota) { $overQuotaCount++ }

            # Apply filters
            $includeSite = $true
            if ($InactiveSitesOnly -and -not $isInactive) { $includeSite = $false }
            if ($OverQuotaOnly -and -not $isOverQuota) { $includeSite = $false }
            if ($MinimumStorageGB -and $storageUsedGB -lt $MinimumStorageGB) { $includeSite = $false }

            if ($includeSite) {
                $totalStorageGB += $storageQuotaGB
                $totalUsedGB += $storageUsedGB

                # Get user details from Graph
                $userDisplayName = "Unknown"
                $userEnabled = "Unknown"

                try {
                    $owner = Get-M365PropValue $site 'Owner'
                    if ($owner) {
                        $mgUser = Invoke-M365Read -Source 'OneDrive sahibi kullanıcı ayrıntıları (Get-MgUser)' -ScriptBlock { Get-MgUser -UserId $owner -Property DisplayName, AccountEnabled }
                        if ($mgUser) {
                            $userDisplayName = Get-M365PropValue $mgUser 'DisplayName'
                            $userEnabled = Get-M365PropValue $mgUser 'AccountEnabled'
                        }
                    }
                }
                catch {
                    Add-M365ReadError -Source 'OneDrive sahibi kullanıcı ayrıntıları (Get-MgUser)' -Message $_.Exception.Message
                }

                $rows += [PSCustomObject]@{
                    DisplayName = $userDisplayName
                    Owner = Get-M365PropValue $site 'Owner'
                    AccountEnabled = $userEnabled
                    SiteUrl = Get-M365PropValue $site 'Url'
                    StorageUsedGB = $storageUsedGB
                    StorageQuotaGB = $storageQuotaGB
                    PercentUsed = $percentUsed
                    LastModifiedDate = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd HH:mm:ss') } else { "Never" }
                    DaysSinceModified = $daysSinceModified
                    IsInactive = $isInactive
                    IsOverQuota = $isOverQuota
                    Status = if ($isOverQuota) { "Over Quota" } elseif ($isInactive) { "Inactive" } else { "Active" }
                    SharingCapability = Get-M365PropValue $site 'SharingCapability'
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen OneDrive sitesi' -Message "$(Get-M365PropValue $site 'Url'): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Analyzing OneDrive Sites" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TotalStorageGB = $totalStorageGB; TotalUsedGB = $totalUsedGB; InactiveCount = $inactiveCount; OverQuotaCount = $overQuotaCount })
}
