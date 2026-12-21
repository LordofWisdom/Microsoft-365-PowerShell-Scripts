function Get-M365ServicePrincipalPermission {
    <#
    .SYNOPSIS
        Servis sorumlularini, temsili izinleri ve istege bagli uygulama rollerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Application.Read.All','Directory.Read.All','DelegatedPermissionGrant.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: MicrosoftOwned, CustomOwned, ThirdPartyOwned, UnknownOwned, DisabledCount, WithGrants.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeAppRoles
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $microsoftOwned = 0
    $customOwned = 0
    $thirdPartyOwned = 0
    $unknownOwned = 0
    # Microsoft first-party tenants (Microsoft Learn: "Verify first-party Microsoft applications
    # in sign-in reports"): f8cdef31 = Microsoft Services, 72f988bf = Microsoft
    $microsoftTenantIds = @('f8cdef31-a31e-4b4a-93e4-5f571e91255a', '72f988bf-86f1-41af-91ab-2d7cd011db47')
    $ownTenantId = [string](Get-M365PropValue (Get-MgContext) 'TenantId')
    $disabledCount = 0

    Write-Host "Retrieving service principals..." -ForegroundColor Cyan

    $spUri = 'https://graph.microsoft.com/v1.0/servicePrincipals?$select=id,appId,displayName,servicePrincipalType,accountEnabled,appOwnerOrganizationId'
    $servicePrincipals = @(Get-M365GraphAll -Uri $spUri)
    $spTotal = $servicePrincipals.Count
    Write-Host "Found $spTotal service principal(s). Processing...`n" -ForegroundColor Green

    Write-Host "Retrieving delegated permission grants..." -ForegroundColor Cyan
    $grants = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants')

    # Map grants by clientId
    $grantMap = @{}
    foreach ($grant in $grants) {
        $clientId = [string](Get-M365PropValue $grant 'clientId')
        if (-not $clientId) { continue }
        if (-not $grantMap.ContainsKey($clientId)) {
            $grantMap[$clientId] = New-Object System.Collections.ArrayList
        }
        $null = $grantMap[$clientId].Add($grant)
    }

    $progressCounter = 0

    foreach ($sp in $servicePrincipals) {
        $progressCounter++
        if ($spTotal -gt 0) {
            Write-Progress -Activity "Processing Service Principals" -Status "SP $progressCounter of $spTotal" -PercentComplete (($progressCounter / $spTotal) * 100)
        }

        $spType = [string](Get-M365PropValue $sp 'servicePrincipalType')
        $ownerTenant = [string](Get-M365PropValue $sp 'appOwnerOrganizationId')
        # Owner = Microsoft / own tenant / another tenant (third party) / not reported
        $ownerType = if (-not $ownerTenant) { 'Bilinmiyor' }
                     elseif ($microsoftTenantIds -contains $ownerTenant) { 'Microsoft' }
                     elseif ($ownTenantId -and $ownerTenant -eq $ownTenantId) { 'Kurum' }
                     elseif ($ownTenantId) { 'Üçüncü taraf' }
                     else { 'Bilinmiyor' }
        switch ($ownerType) {
            'Microsoft'    { $microsoftOwned++ }
            'Kurum'        { $customOwned++ }
            'Üçüncü taraf' { $thirdPartyOwned++ }
            default        { $unknownOwned++ }
        }

        $isEnabled = Get-M365PropValue $sp 'accountEnabled'
        if ($isEnabled -eq $false) { $disabledCount++ }

        $spObjectId = [string](Get-M365PropValue $sp 'id')
        $delegatedScopes = @()
        $grantCount = 0
        if ($grantMap.ContainsKey($spObjectId)) {
            $spGrants = @($grantMap[$spObjectId])
            $grantCount = $spGrants.Count
            foreach ($g in $spGrants) {
                $scope = [string](Get-M365PropValue $g 'scope')
                if ($scope) {
                    foreach ($s in ($scope -split '\s+')) {
                        if ($s -and -not ($delegatedScopes -contains $s)) { $delegatedScopes += $s }
                    }
                }
            }
        }

        $appRoleCount = $null
        if ($IncludeAppRoles) {
            try {
                $roleUri = "https://graph.microsoft.com/v1.0/servicePrincipals/$spObjectId/appRoleAssignments"
                $appRoles = @(Get-M365GraphAll -Uri $roleUri)
                $appRoleCount = $appRoles.Count
            }
            catch {
                Add-M365ReadError -Source 'Uygulama rolü atamaları (appRoleAssignments)' -Message $_.Exception.Message
            }
        }

        $rows.Add([PSCustomObject]@{
            DisplayName = Get-M365PropValue $sp 'displayName'
            AppId = Get-M365PropValue $sp 'appId'
            ServicePrincipalType = $spType
            AccountEnabled = $isEnabled
            OwnerType = $ownerType
            DelegatedGrantCount = $grantCount
            DelegatedScopes = if ($delegatedScopes.Count -gt 0) { $delegatedScopes -join ', ' } else { 'None' }
            AppRoleCount = $appRoleCount
            AppOwnerTenantId = $ownerTenant
            ObjectId = $spObjectId
        })
    }

    Write-Progress -Activity "Processing Service Principals" -Completed

    $withGrants = @($rows | Where-Object { $_.DelegatedGrantCount -gt 0 }).Count

    $notes = @(
        'Geniş temsili izinlere (ör. Mail.ReadWrite, Directory.ReadWrite.All) sahip uygulamaları düzenli gözden geçirin.',
        'Uygulama rolleri yalnızca -IncludeAppRoles ile toplanır ve servis sorumlusu başına ek çağrı yapar.',
        'Sahip: Microsoft = Microsoft birinci taraf kiracıları (f8cdef31…, 72f988bf…); Kurum = bu kiracı; Üçüncü taraf = başka bir kiracı; Bilinmiyor = Graph sahip kiracı bildirmedi (ör. yönetilen kimlik, eski uygulama).'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ MicrosoftOwned = $microsoftOwned; CustomOwned = $customOwned; ThirdPartyOwned = $thirdPartyOwned; UnknownOwned = $unknownOwned; DisabledCount = $disabledCount; WithGrants = $withGrants }) `
        -Notes $notes
}
