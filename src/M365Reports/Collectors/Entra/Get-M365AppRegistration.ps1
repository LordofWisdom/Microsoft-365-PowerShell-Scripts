function Get-M365AppRegistration {
    <#
    .SYNOPSIS
        Uygulama kayitlarini, sahipleri ve kimlik bilgisi surelerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Application.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalApps, OrphanedCount, ExpiringCount, ExpiredCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$ExpiringCredentialsOnly,
        [ValidateRange(0, 3650)]
        [int]$ExpiringInDays = 30,
        [switch]$IncludePermissions,
        [switch]$OrphanedAppsOnly
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $expiringCount = 0
    $expiredCount = 0
    $orphanedCount = 0
    $totalApps = 0

    function Get-M365OwnerName {
        param($Owner)
        $addl = Get-M365PropValue $Owner 'AdditionalProperties'
        $upn = $null
        $display = $null
        if ($addl) {
            if ($addl -is [System.Collections.IDictionary]) {
                $upn = $addl['userPrincipalName']
                $display = $addl['displayName']
            }
            else {
                $upn = Get-M365PropValue $addl 'userPrincipalName'
                $display = Get-M365PropValue $addl 'displayName'
            }
        }
        if ($upn) { return $upn }
        if ($display) { return $display }
        return [string](Get-M365PropValue $Owner 'Id')
    }

    Write-Host "Retrieving Entra ID app registrations..." -ForegroundColor Cyan

    $apps = @(Get-MgApplication -All -ErrorAction Stop)
    $totalApps = $apps.Count

    Write-Host "Found $totalApps app registration(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0
    $thresholdDate = (Get-Date).AddDays($ExpiringInDays)

    foreach ($app in $apps) {
        $progressCounter++
        if ($totalApps -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $totalApps" -PercentComplete (($progressCounter / $totalApps) * 100)
        }

        $appObjectId = [string](Get-M365PropValue $app 'Id')

        # Get owners
        $ownersFailed = $false
        $owners = @(Invoke-M365Read -Source 'Uygulama sahipleri (Get-MgApplicationOwner)' -Failed ([ref]$ownersFailed) -ScriptBlock { Get-MgApplicationOwner -ApplicationId $appObjectId })
        $ownerCount = $owners.Count
        $isOrphaned = $ownerCount -eq 0

        if ($ownersFailed) {
            $ownerCount = $null
            $isOrphaned = 'Okunamadı'
        }
        elseif ($isOrphaned) { $orphanedCount++ }
        if ($OrphanedAppsOnly -and -not $isOrphaned) { continue }

        # Check credential expiration
        $credentials = New-Object System.Collections.ArrayList
        foreach ($c in @(Get-M365PropValue $app 'PasswordCredentials')) { if ($null -ne $c) { $null = $credentials.Add($c) } }
        foreach ($c in @(Get-M365PropValue $app 'KeyCredentials')) { if ($null -ne $c) { $null = $credentials.Add($c) } }

        $hasExpiringCreds = $false
        $hasExpiredCreds = $false
        $nextExpiry = $null
        $credentialCount = $credentials.Count

        foreach ($cred in $credentials) {
            $endDate = ConvertFrom-M365ServiceTime (Get-M365PropValue $cred 'EndDateTime')
            if ($endDate) {
                if ($endDate -lt (Get-Date)) {
                    $hasExpiredCreds = $true
                }
                elseif ($endDate -lt $thresholdDate) {
                    $hasExpiringCreds = $true
                }

                if (-not $nextExpiry -or $endDate -lt $nextExpiry) {
                    $nextExpiry = $endDate
                }
            }
        }

        if ($hasExpiredCreds) { $expiredCount++ }
        if ($hasExpiringCreds) { $expiringCount++ }

        if ($ExpiringCredentialsOnly -and -not $hasExpiringCreds -and -not $hasExpiredCreds) { continue }

        # Get permissions if requested
        $permissions = "Not Retrieved"
        $permissionCount = $null

        if ($IncludePermissions) {
            $permissionCount = 0
            $apiPermissions = @(Get-M365PropValue $app 'RequiredResourceAccess' | Where-Object { $null -ne $_ })
            if ($apiPermissions.Count -gt 0) {
                $permList = @()
                foreach ($api in $apiPermissions) {
                    $permCount = @(Get-M365PropValue $api 'ResourceAccess' | Where-Object { $null -ne $_ }).Count
                    $permissionCount += $permCount
                    $permList += "$(Get-M365PropValue $api 'ResourceAppId'): $permCount permission(s)"
                }
                $permissions = if ($permList.Count -gt 0) { $permList -join "; " } else { "None" }
            }
            else {
                $permissions = "None"
            }
        }

        # Get owner names
        $ownerNames = if ($ownersFailed) { 'Okunamadı' } else { 'None' }
        if ($owners.Count -gt 0) {
            $ownerNames = (@($owners | ForEach-Object { Get-M365OwnerName $_ }) | Where-Object { $_ }) -join "; "
        }

        $daysUntilExpiry = if ($nextExpiry) { (New-TimeSpan -Start (Get-Date) -End $nextExpiry).Days } else { "N/A" }

        $rows.Add([PSCustomObject]@{
            ApplicationName = Get-M365PropValue $app 'DisplayName'
            ApplicationId = Get-M365PropValue $app 'AppId'
            ObjectId = $appObjectId
            CreatedDateTime = Get-M365PropValue $app 'CreatedDateTime'
            Owners = $ownerNames
            OwnerCount = $ownerCount
            IsOrphaned = $isOrphaned
            CredentialCount = $credentialCount
            HasExpiringCredentials = $hasExpiringCreds
            HasExpiredCredentials = $hasExpiredCreds
            NextCredentialExpiry = $nextExpiry
            DaysUntilExpiry = $daysUntilExpiry
            SignInAudience = Get-M365PropValue $app 'SignInAudience'
            PermissionCount = $permissionCount
            APIPermissions = $permissions
            PublisherDomain = Get-M365PropValue $app 'PublisherDomain'
            Notes = Get-M365PropValue $app 'Notes'
        })
    }

    Write-Progress -Activity "Processing Apps" -Completed

    $notes = @(
        'Sahipsiz uygulamalara sahip atayın; süresi geçmiş kimlik bilgilerini hemen yenileyin veya kaldırın.',
        "Kimlik bilgisi bitiş eşiği: $ExpiringInDays gün."
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ TotalApps = $totalApps; OrphanedCount = $orphanedCount; ExpiringCount = $expiringCount; ExpiredCount = $expiredCount }) `
        -Notes $notes
}
