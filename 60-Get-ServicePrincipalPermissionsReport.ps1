<#
====================================================================================
Script Name: 60-Get-ServicePrincipalPermissionsReport.ps1
Description: Service principal inventory and delegated/application permissions report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$IncludeAppRoles,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Service Principal Permissions Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Application.Read.All','Directory.Read.All','DelegatedPermissionGrant.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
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

try {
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

        $script:Results += [PSCustomObject]@{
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
        }
    }

    Write-Progress -Activity "Processing Service Principals" -Completed
}
catch {
    Write-Host "Error retrieving service principals: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving service principals: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $withGrants = @($script:Results | Where-Object { $_.DelegatedGrantCount -gt 0 }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Service Principal Summary:" -ForegroundColor Green
    Write-Host "  Total Service Principals: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Microsoft-owned: $microsoftOwned" -ForegroundColor White
    Write-Host "  Own tenant apps: $customOwned" -ForegroundColor White
    Write-Host "  Third-party apps: $thirdPartyOwned" -ForegroundColor Yellow
    Write-Host "  Owner not reported: $unknownOwned" -ForegroundColor White
    Write-Host "  With delegated grants: $withGrants" -ForegroundColor Yellow
    Write-Host "  Disabled: $disabledCount" -ForegroundColor Red

    $spCols = @(
        @{ Name='DisplayName'; Label='Ad' },
        @{ Name='AppId'; Label='Uygulama kimliği' },
        @{ Name='ServicePrincipalType'; Label='Tür' },
        @{ Name='AccountEnabled'; Label='Etkin' },
        @{ Name='OwnerType'; Label='Sahip' },
        @{ Name='DelegatedGrantCount'; Label='Temsili izin sayısı' },
        @{ Name='DelegatedScopes'; Label='Temsili kapsamlar' },
        @{ Name='AppRoleCount'; Label='Uygulama rolü sayısı' },
        @{ Name='AppOwnerTenantId'; Label='Sahip kiracı kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' }
    )
    $spSummary = @(
        @{ Label='Servis sorumlusu'; Value=$script:Results.Count },
        @{ Label='Kurum uygulaması'; Value=$customOwned; Tone='info' },
        @{ Label='Üçüncü taraf uygulama'; Value=$thirdPartyOwned; Tone=$(if ($thirdPartyOwned -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Sahibi bilinmiyor'; Value=$unknownOwned; Tone='info' },
        @{ Label='İzinli'; Value=$withGrants; Tone=$(if ($withGrants -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $spNotes = @(
        'Geniş temsili izinlere (ör. Mail.ReadWrite, Directory.ReadWrite.All) sahip uygulamaları düzenli gözden geçirin.',
        'Uygulama rolleri yalnızca -IncludeAppRoles ile toplanır ve servis sorumlusu başına ek çağrı yapar.',
        'Sahip: Microsoft = Microsoft birinci taraf kiracıları (f8cdef31…, 72f988bf…); Kurum = bu kiracı; Üçüncü taraf = başka bir kiracı; Bilinmiyor = Graph sahip kiracı bildirmedi (ör. yönetilen kimlik, eski uygulama).'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Servis Sorumlusu İzinleri Raporu' `
        -Subtitle 'Uygulama kimlikleri, temsili izinler ve uygulama rolleri' `
        -BaseName 'Servis_Sorumlusu_Izinleri' `
        -Columns $spCols -Summary $spSummary -Notes $spNotes `
        -BadgeRules @{ AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' }; OwnerType = @{ 'Microsoft' = 'info'; 'Kurum' = 'ok'; 'Üçüncü taraf' = 'warn'; 'Bilinmiyor' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No service principals found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
