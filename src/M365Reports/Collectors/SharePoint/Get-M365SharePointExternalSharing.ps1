function Get-M365SharePointExternalSharing {
    <#
    .SYNOPSIS
        Sitelerin harici kullanicilarini ve anonim paylasim ayarini toplar.
    .DESCRIPTION
        Acik bir SharePoint Online oturumu gerekir: Connect-M365SharePoint
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: AnonymousLinksCount.
    #>
    [CmdletBinding()]
    param(
        [string]$SiteUrl,
        [ValidateSet("AnonymousAccess","Direct","All")][string]$SharingLinkType = "All",
        [switch]$IncludeOneDrive
    )
    Clear-M365ReadError
    # Determine sites to check
    Write-Host "Retrieving SharePoint sites..." -ForegroundColor Cyan
    $rows = @()
    $anonymousLinksCount = 0
    $unreadSites = 0
    $firstReadError = ''

    if ($SiteUrl) {
        $sites = @(Get-SPOSite -Identity $SiteUrl)
    }
    elseif ($IncludeOneDrive) {
        $sites = @(Get-SPOSite -Limit All)
    }
    else {
        $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal site(s). Analyzing external sharing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing Site Sharing" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $siteUrlValue = [string](Get-M365PropValue $site 'Url')
        $siteTitle = [string](Get-M365PropValue $site 'Title')
        $sharingCapability = [string](Get-M365PropValue $site 'SharingCapability')
        $allowsAnonymous = ($sharingCapability -eq "ExternalUserAndGuestSharing")

        try {
            # Direct external users on this site collection
            # Learn: -PageSize <= 50, -Position = sifir tabanli baslangic indeksi. Sayfa dolu geldikce devam.
            $externalUsers = New-Object System.Collections.Generic.List[object]
            $seenExternal = @{}
            $position = 0
            for ($pageNo = 0; $pageNo -lt 2000; $pageNo++) {
                $page = @(Get-SPOExternalUser -SiteUrl $siteUrlValue -Position $position -PageSize 50 -ErrorAction Stop)
                $added = 0
                foreach ($u in $page) {
                    $key = [string](Get-M365PropValue $u 'Email')
                    if (-not $key) { $key = "#$position-$added" }
                    if (-not $seenExternal.ContainsKey($key)) { $seenExternal[$key] = $true; $externalUsers.Add($u); $added++ }
                }
                if ($page.Count -lt 50 -or $added -eq 0) { break }
                $position += $page.Count
            }
            if ($SharingLinkType -eq "All" -or $SharingLinkType -eq "Direct") {
                foreach ($externalUser in $externalUsers) {
                    $rows += [PSCustomObject]@{
                        SiteUrl = $siteUrlValue
                        SiteTitle = $siteTitle
                        ShareType = "Doğrudan harici kullanıcı"
                        ExternalUser = Get-M365PropValue $externalUser 'Email'
                        DisplayName = Get-M365PropValue $externalUser 'DisplayName'
                        InvitedBy = Get-M365PropValue $externalUser 'InvitedBy'
                        WhenCreated = Get-M365PropValue $externalUser 'WhenCreated'
                        SharingCapability = $sharingCapability
                        AllowsAnonymous = $allowsAnonymous
                        RiskLevel = if ($allowsAnonymous) { "High" } else { "Medium" }
                    }
                }
            }

            # Site-level anonymous sharing capability
            if ($allowsAnonymous) {
                $anonymousLinksCount++
                if ($SharingLinkType -eq "All" -or $SharingLinkType -eq "AnonymousAccess") {
                    $rows += [PSCustomObject]@{
                        SiteUrl = $siteUrlValue
                        SiteTitle = $siteTitle
                        ShareType = "Anonim paylaşım açık"
                        ExternalUser = "N/A"
                        DisplayName = "N/A"
                        InvitedBy = "N/A"
                        WhenCreated = "N/A"
                        SharingCapability = $sharingCapability
                        AllowsAnonymous = $true
                        RiskLevel = "High"
                    }
                }
            }
        }
        catch {
            # Okunamayan site raporda gorunur (Faz 3.5): "harici paylasim yok" sanilmasin.
            Write-Warning "Error processing site $siteUrlValue`: $($_.Exception.Message)"
            $unreadSites++
            if (-not $firstReadError) { $firstReadError = $_.Exception.Message }
            $rows += [PSCustomObject]@{
                SiteUrl = $siteUrlValue
                SiteTitle = $siteTitle
                ShareType = "Okunamadı"
                ExternalUser = "Okunamadı: $($_.Exception.Message)"
                DisplayName = ""
                InvitedBy = ""
                WhenCreated = $null
                SharingCapability = $sharingCapability
                AllowsAnonymous = $allowsAnonymous
                RiskLevel = "Unknown"
            }
        }
    }

    Write-Progress -Activity "Analyzing Site Sharing" -Completed
    if ($unreadSites -gt 0) {
        Add-M365ReadError -Source "Harici kullanıcı listesi ($unreadSites site)" -Message $firstReadError
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ AnonymousLinksCount = $anonymousLinksCount })
}
