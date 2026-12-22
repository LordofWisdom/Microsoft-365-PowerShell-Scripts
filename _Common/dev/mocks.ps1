#requires -Version 5.1
<#
    Graph / Exchange cmdlet sahteleri (offline test icin).
    Rapor scriptlerini gercek tenant olmadan calistirmaya yarar.
    Kullanim:
        . _Common\dev\mocks.ps1
        & .\02-Get-M365InactiveUsersReport.ps1 -NoPrompt -OutputDirectory $env:TEMP\m365test
    Not: SKU/kullanici GUID'leri sabit literal'dir (kapsam sorunu olmasin diye).
#>
$ErrorActionPreference = 'Stop'

# Sabit test kimlikleri (fonksiyonlar icinde literal olarak kullanilir)

function Get-Module {
    param($Name, [switch]$ListAvailable)
    # M365_MOCK_MODULE_MISSING='A,B': bu moduller kurulu degilmis gibi davranir (IP-11 testleri).
    if ("$env:M365_MOCK_MODULE_MISSING" -split ',' -contains $Name) { return }
    [pscustomobject]@{ Name = $Name; Version = [version]'9.9.9' }
}
# Gercek galeriden ASLA kurulum yapilmaz; cagri hata akisina yazilir (IP-11 testleri).
function Install-Module {
    param($Name, $RequiredVersion, $Scope, $Repository, [switch]$Force, [switch]$AllowClobber, $ErrorAction)
    [Console]::Error.WriteLine("MOCK-INSTALL $Name $RequiredVersion $Scope $Repository clobber=$AllowClobber")
}
# Son Connect-MgGraph cagrisinin parametreleri $global:M365MockGraphConnect'e yazilir (IP-12 testleri).
# Parametre kumeleri SDK ile ayni (Get-Command Connect-MgGraph -Syntax): gecersiz birlesim mock'ta da hata verir.
# M365_MOCK_APPROLES='A,B': app-only oturumda uygulamaya verilmis izinler (yoksa yalnizca CallRecords.Read.All).
function Connect-MgGraph {
    [CmdletBinding(DefaultParameterSetName = 'User')]
    param(
        [Parameter(ParameterSetName = 'User')][string[]]$Scopes,
        [Parameter(ParameterSetName = 'User')][Parameter(ParameterSetName = 'Cert', Mandatory)][Parameter(ParameterSetName = 'Identity')][string]$ClientId,
        [Parameter(ParameterSetName = 'User')][Parameter(ParameterSetName = 'Cert')][string]$TenantId,
        [Parameter(ParameterSetName = 'Cert', Mandatory)][string]$CertificateThumbprint,
        [Parameter(ParameterSetName = 'Identity', Mandatory)][switch]$Identity,
        [ValidateSet('Process', 'CurrentUser')][string]$ContextScope,
        [switch]$NoWelcome
    )
    $global:M365MockGraphConnect = [pscustomobject]@{ Scopes = @($Scopes); ClientId = $ClientId; TenantId = $TenantId; CertificateThumbprint = $CertificateThumbprint; AppOnly = ($PSCmdlet.ParameterSetName -ne 'User') }
}
function Disconnect-MgGraph { param($ErrorAction) }
# $env:M365_MOCK_APPONLY = '1' -> sertifikali uygulama (app-only) oturumu gibi davranir.
function Get-MgContext {
    param($ErrorAction)
    if ($env:M365_MOCK_APPONLY -eq '1') {
        return [pscustomobject]@{ Account = $null; AuthType = 'AppOnly'; ClientId = '99999999-8888-7777-6666-555555555555'; TenantId = '11111111-2222-3333-4444-555555555555'; Scopes = @('CallRecords.Read.All') }
    }
    $conn = Get-Variable -Name M365MockGraphConnect -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($conn -and $conn.AppOnly) {
        $roles = if ($env:M365_MOCK_APPROLES) { @($env:M365_MOCK_APPROLES -split ',') } else { @('CallRecords.Read.All') }
        return [pscustomobject]@{ Account = $null; AuthType = 'AppOnly'; ClientId = $(if ($conn.ClientId) { $conn.ClientId } else { '99999999-8888-7777-6666-555555555555' }); CertificateThumbprint = $conn.CertificateThumbprint; TenantId = '11111111-2222-3333-4444-555555555555'; Scopes = $roles }
    }
    [pscustomobject]@{ Account = 'admin@contoso.com'; AuthType = 'Delegated'; TenantId = '11111111-2222-3333-4444-555555555555' }
}
function Get-MgOrganization {
    param($Property, $ErrorAction)
    @([pscustomobject]@{ DisplayName = 'Contoso Ltd.'; Id = '11111111-2222-3333-4444-555555555555'; InitialDomain = 'contoso.onmicrosoft.com'; OnPremisesSyncEnabled = $true; OnPremisesLastSyncDateTime = (Get-Date).AddMinutes(-30) })
}

# --- Lisans SKU'lari -----------------------------------------------------------
function Get-MgSubscribedSku {
    param([switch]$All, $ErrorAction)
    Assert-MockItemRead 'Get-MgSubscribedSku'
    # M365_MOCK_SINGLE_SKU=1: tek SKU'lu kiraci (tek nesne doner; StrictMode .Count sinamasi)
    $skus = @(
        [pscustomobject]@{
            SkuId = 'a1111111-1111-1111-1111-111111111111'; SkuPartNumber = 'SPB'; ConsumedUnits = 8
            PrepaidUnits = [pscustomobject]@{ Enabled = 10; Suspended = 0; Warning = 0 }
            ServicePlans = @(
                [pscustomobject]@{ ServicePlanName = 'EXCHANGE_S_STANDARD'; ProvisioningStatus = 'Success' },
                [pscustomobject]@{ ServicePlanName = 'TEAMS1'; ProvisioningStatus = 'Success' }
            )
        },
        [pscustomobject]@{
            SkuId = 'b2222222-2222-2222-2222-222222222222'; SkuPartNumber = 'O365_BUSINESS_PREMIUM'; ConsumedUnits = 2
            PrepaidUnits = [pscustomobject]@{ Enabled = 5; Suspended = 0; Warning = 0 }
            ServicePlans = @()
        }
    )
    if ($env:M365_MOCK_SINGLE_SKU -eq '1') { return $skus[0] }
    $skus
}

# --- Kullanicilar ---------------------------------------------------------------
function New-MockUser {
    param(
        $Id, $Name, $Upn, [bool]$Enabled, $Licenses = @(),
        $LastSignIn, $LastNonInteractive, $Created, $Dept = '', $Title = '', $Mail = ''
    )
    $s = $null
    if ($LastSignIn -or $LastNonInteractive) {
        $s = [pscustomobject]@{
            LastSignInDateTime               = $LastSignIn
            LastNonInteractiveSignInDateTime = $LastNonInteractive
        }
    }
    $lic = @()
    foreach ($l in $Licenses) { $lic += [pscustomobject]@{ SkuId = $l } }
    [pscustomobject]@{
        Id = $Id; DisplayName = $Name; UserPrincipalName = $Upn; AccountEnabled = $Enabled
        UserType = 'Member'; Mail = $Mail; Department = $Dept; JobTitle = $Title; OfficeLocation = ''
        CreatedDateTime = $Created
        AssignedLicenses = $lic
        LicenseAssignmentStates = @()
        SignInActivity = $s
        OnPremisesSyncEnabled = $true
        OnPremisesLastSyncDateTime = (Get-Date).AddHours(-2)
        OnPremisesProvisioningErrors = @()
        OnPremisesDomainName = 'contoso.local'
        OnPremisesSamAccountName = ($Upn -split '@')[0]
        OnPremisesDistinguishedName = "CN=$Name,OU=Users,DC=contoso,DC=local"
        OnPremisesImmutableId = $Id
    }
}

# Faz 5.3: Graph OData ve Exchange OPATH filtrelerinde metin degerindeki tek tirnak '' olarak yazilir
# (Learn: graph/query-parameters "Escaping single quotes"; powershell/exchange/recipient-filters).
# Kacissiz tirnak gercek hizmette sozdizimi hatasidir; mock da tek sayida tirnak iceren filtreyi reddeder.
function Assert-MockFilterSyntax {
    param([string]$Filter)
    if ($Filter -and ((($Filter.ToCharArray() | Where-Object { $_ -eq "'" }) | Measure-Object).Count % 2) -ne 0) {
        throw "Invalid filter clause: Unbalanced quotes in filter: $Filter"
    }
}
# Filtredeki '...' metin literalini cozer ('' -> ').
function ConvertFrom-MockFilterLiteral {
    param([string]$Filter, [string]$Prefix)
    if ($Filter -match ([regex]::Escape($Prefix) + "\s*'((?:[^']|'')*)'")) { return $Matches[1].Replace("''", "'") }
    return $null
}

# $env:M365_MOCK_ITEM_READ_FAIL = 'Get-TeamUser,Get-MgApplicationOwner' -> bu okumalar yetki hatasi verir.
function Assert-MockItemRead([string]$Name) {
    if (@(([string]$env:M365_MOCK_ITEM_READ_FAIL) -split ',') -contains $Name) { throw "Mock: $Name icin yetki yok (Forbidden)." }
}

# Gercek Graph, istenmeyen ($select / -Property) alanlari $null dondurur. Mock hepsini dolu verirse
# eksik -Property hatasi testlerde gorunmez (40 ve 54'te boyle oldu, D-033).
function Select-MockGraphProperty {
    param($InputObject, [string[]]$Property, [string[]]$Default)
    $wanted = @(if ($Property) { $Property } else { $Default })
    foreach ($item in @($InputObject)) {
        if ($null -eq $item) { continue }
        $copy = [ordered]@{}
        foreach ($p in $item.PSObject.Properties) {
            $copy[$p.Name] = $null
            if ($wanted -contains $p.Name) { $copy[$p.Name] = $p.Value }   # "= if (...)" tek elemanli diziyi acardi
        }
        [pscustomobject]$copy
    }
}
# Learn user-list: $select verilmezse donen alanlar.
function Get-MgUser {
    param($UserId, $Filter, $ConsistencyLevel, $CountVariable, [switch]$All, [string[]]$Property, $Top, $ErrorAction)
    $found = Get-MockUserData -UserId $UserId -Filter $Filter
    Select-MockGraphProperty -InputObject $found -Property $Property -Default @('BusinessPhones', 'DisplayName', 'GivenName', 'Id', 'JobTitle', 'Mail', 'MobilePhone', 'OfficeLocation', 'PreferredLanguage', 'Surname', 'UserPrincipalName')
}
function Get-MockUserData {
    param($UserId, $Filter)
    if ($UserId) { Assert-MockItemRead 'Get-MgUser' }
    Assert-MockFilterSyntax $Filter
    $allUsers = @(
        New-MockUser -Id '1' -Name 'Ayşe Yılmaz' -Upn 'ayse@contoso.com' -Enabled $true `
            -Licenses @('a1111111-1111-1111-1111-111111111111') -LastSignIn (Get-Date).AddDays(-200) -LastNonInteractive (Get-Date).AddDays(-150) `
            -Created (Get-Date).AddDays(-400) -Dept 'Rezervasyon' -Title 'Uzman' -Mail 'ayse@contoso.com'
        New-MockUser -Id '2' -Name 'Mehmet Demir' -Upn 'mehmet@contoso.com' -Enabled $false `
            -Licenses @('a1111111-1111-1111-1111-111111111111', 'b2222222-2222-2222-2222-222222222222') -Created (Get-Date).AddDays(-30) `
            -Dept 'Muhasebe' -Title 'Muhasebeci' -Mail 'mehmet@contoso.com'
        New-MockUser -Id '3' -Name 'Zeynep Kaya' -Upn 'zeynep@contoso.com' -Enabled $true `
            -Licenses @() -LastSignIn (Get-Date).AddDays(-10) -Created (Get-Date).AddDays(-90) `
            -Dept 'Satış' -Title 'Satış Temsilcisi' -Mail 'zeynep@contoso.com'
        [pscustomobject]@{
            Id = 'g1'; DisplayName = 'Partner Kullanıcı'; UserPrincipalName = 'partner_example.com#EXT#@contoso.onmicrosoft.com'
            UserType = 'Guest'; Mail = 'partner@example.com'; AccountEnabled = $true; ExternalUserState = 'Accepted'
            CompanyName = 'Partner Ltd.'; CreatedDateTime = (Get-Date).AddDays(-200)
            SignInActivity = [pscustomobject]@{ LastSignInDateTime = (Get-Date).AddDays(-120); LastNonInteractiveSignInDateTime = (Get-Date).AddDays(-110) }
            AssignedLicenses = @(); LicenseAssignmentStates = @(); Department = ''; JobTitle = ''; OfficeLocation = ''
        }
        [pscustomobject]@{
            Id = 'g2'; DisplayName = 'Danışman Kullanıcı'; UserPrincipalName = 'danisman_example.org#EXT#@contoso.onmicrosoft.com'
            UserType = 'Guest'; Mail = 'danisman@example.org'; AccountEnabled = $true; ExternalUserState = 'PendingAcceptance'
            CompanyName = 'Danışman A.Ş.'; CreatedDateTime = (Get-Date).AddDays(-20)
            SignInActivity = [pscustomobject]@{ LastSignInDateTime = (Get-Date).AddDays(-5); LastNonInteractiveSignInDateTime = (Get-Date).AddDays(-5) }
            AssignedLicenses = @(); LicenseAssignmentStates = @(); Department = ''; JobTitle = ''; OfficeLocation = ''
        }
    )
    if ($UserId) {
        return @($allUsers | Where-Object { $_.Id -eq $UserId -or $_.UserPrincipalName -eq $UserId })
    }
    if ($Filter -match "userType eq 'Guest'") { return @($allUsers | Where-Object { $_.UserType -eq 'Guest' }) }
    if ($Filter -match 'onPremisesSyncEnabled eq true') {
        $synced = @($allUsers | Where-Object { $_.PSObject.Properties['OnPremisesSyncEnabled'] -and $_.OnPremisesSyncEnabled })
        # M365_MOCK_EDGE_CASES=1: 60 gun once eslenmis bir kullanicida cakisma hatasi (Learn: onPremisesProvisioningError)
        if ($env:M365_MOCK_EDGE_CASES -eq '1') {
            $synced[2].OnPremisesLastSyncDateTime = (Get-Date).AddDays(-60)
            $synced[2].OnPremisesProvisioningErrors = @([pscustomobject]@{ Category = 'PropertyConflict'; OccurredDateTime = (Get-Date).AddDays(-60); PropertyCausingError = 'ProxyAddresses'; Value = 'SMTP:zeynep@contoso.com' })
        }
        return $synced
    }
    return $allUsers
}

# --- Gruplar --------------------------------------------------------------------
function Get-MgGroup {
    param($GroupId, $Filter, [switch]$All, $Property, $ErrorAction)
    Assert-MockFilterSyntax $Filter
    $allGroups = @(
        [pscustomobject]@{ Id = 'g1'; DisplayName = 'Satış Ekibi'; Mail = 'satis@contoso.com'; MailEnabled = $true; SecurityEnabled = $false; GroupTypes = @('Unified'); Description = 'Satış grubu'; CreatedDateTime = (Get-Date).AddDays(-300); ExpirationDateTime = (Get-Date).AddDays(20); Visibility = 'Private' },
        [pscustomobject]@{ Id = 'g2'; DisplayName = 'BT Güvenlik'; Mail = $null; MailEnabled = $false; SecurityEnabled = $true; GroupTypes = @(); Description = ''; CreatedDateTime = (Get-Date).AddDays(-100); Visibility = 'Public' }
    )
    # M365_MOCK_EDGE_CASES=1: dagitim listesi ve guvenlik ozellikli Microsoft 365 grubu (Learn: groups-overview)
    if ($env:M365_MOCK_EDGE_CASES -eq '1') {
        $allGroups += [pscustomobject]@{ Id = 'g3'; DisplayName = 'Duyuru Listesi'; Mail = 'duyuru@contoso.com'; MailEnabled = $true; SecurityEnabled = $false; GroupTypes = @(); Description = ''; CreatedDateTime = (Get-Date).AddDays(-50); Visibility = $null }
        $allGroups += [pscustomobject]@{ Id = 'g4'; DisplayName = 'Proje Ekibi'; Mail = 'proje@contoso.com'; MailEnabled = $true; SecurityEnabled = $true; GroupTypes = @('Unified', 'DynamicMembership'); Description = ''; CreatedDateTime = (Get-Date).AddDays(-50); Visibility = 'Private' }
    }
    if ($GroupId) { $allGroups = @($allGroups | Where-Object { $_.Id -eq $GroupId }) }
    if ($Filter -match "groupTypes/any\(c:c eq 'Unified'\)") { $allGroups = @($allGroups | Where-Object { $_.GroupTypes -contains 'Unified' }) }
    if ($Filter -match 'onPremisesSyncEnabled eq true') {
        Assert-MockItemRead 'Get-MgGroup'
        foreach ($g in $allGroups) {
            $failed = $g.Id -eq 'g2' -and $env:M365_MOCK_EDGE_CASES -eq '1'
            $g | Add-Member -NotePropertyMembers @{
                OnPremisesSyncEnabled = $true; OnPremisesLastSyncDateTime = (Get-Date).AddHours(-2); OnPremisesDomainName = 'contoso.local'
                OnPremisesSamAccountName = $g.Id; OnPremisesSecurityIdentifier = "S-1-5-21-$($g.Id)"
                OnPremisesProvisioningErrors = @(if ($failed) { [pscustomobject]@{ Category = 'PropertyConflict'; PropertyCausingError = 'ProxyAddresses'; Value = 'SMTP:bt@contoso.com' } })
            }
        }
    }
    if ($Property) { return @(Select-MockGraphProperty -InputObject $allGroups -Property $Property) }
    return $allGroups
}

# --- Dizin rolleri --------------------------------------------------------------
function Get-MgDirectoryRole {
    param($DirectoryRoleId, $Filter, [switch]$All, $Property, $ErrorAction)
    Assert-MockFilterSyntax $Filter
    $allRoles = @(
        [pscustomobject]@{ Id = 'role1'; DisplayName = 'Global Administrator'; Description = 'Global admin'; RoleTemplateId = 'rt1' },
        [pscustomobject]@{ Id = 'role2'; DisplayName = 'User Administrator'; Description = 'User admin'; RoleTemplateId = 'rt2' }
    )
    if ($Filter -and $Filter -match "Global Administrator") { return @($allRoles | Where-Object { $_.DisplayName -eq 'Global Administrator' }) }
    return $allRoles
}
# PIM uygun atamalar (v1.0 roleEligibilityScheduleInstances, $expand=principal,roleDefinition).
# Gercek SDK'da Principal bir directoryObject'tir; ayrintilar AdditionalProperties sozlugundedir.
function Get-MgRoleManagementDirectoryRoleEligibilityScheduleInstance {
    param([switch]$All, $Filter, $ExpandProperty, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgRoleManagementDirectoryRoleEligibilityScheduleInstance'
    @(
        [pscustomobject]@{
            Id = 'elig-1'; PrincipalId = '2'; RoleDefinitionId = '62e90394-69f5-4237-9190-012177145e10'
            DirectoryScopeId = '/'; MemberType = 'Direct'; StartDateTime = (Get-Date).AddDays(-30); EndDateTime = (Get-Date).AddDays(335)
            Principal = [pscustomobject]@{ Id = '2'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.user'; displayName = 'Mehmet Demir'; userPrincipalName = 'mehmet@contoso.com'; userType = 'Member'; accountEnabled = $true } }
            RoleDefinition = [pscustomobject]@{ Id = '62e90394-69f5-4237-9190-012177145e10'; DisplayName = 'Global Administrator'; TemplateId = '62e90394-69f5-4237-9190-012177145e10' }
        },
        [pscustomobject]@{
            Id = 'elig-2'; PrincipalId = '3'; RoleDefinitionId = 'fe930be7-5e62-47db-91af-98c3a49a38b1'
            DirectoryScopeId = '/administrativeUnits/au-1'; MemberType = 'Direct'; StartDateTime = (Get-Date).AddDays(-10); EndDateTime = $null
            Principal = [pscustomobject]@{ Id = '3'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.user'; displayName = 'Zeynep Kaya'; userPrincipalName = 'zeynep@contoso.com'; userType = 'Member'; accountEnabled = $true } }
            RoleDefinition = [pscustomobject]@{ Id = 'fe930be7-5e62-47db-91af-98c3a49a38b1'; DisplayName = 'User Administrator'; TemplateId = 'fe930be7-5e62-47db-91af-98c3a49a38b1' }
        }
    )
}
function Get-MgDirectoryRoleMember {
    param($DirectoryRoleId, [switch]$All, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgDirectoryRoleMember'
    if ($DirectoryRoleId -eq 'role1') {
        @(
            [pscustomobject]@{ Id = '1'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.user' } },
            [pscustomobject]@{ Id = 'g1'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.group' } }
        )
    }
    else {
        @([pscustomobject]@{ Id = '3'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.user' } })
    }
}
function Get-MgGroupSetting {
    param([switch]$All, $Property, $ErrorAction)
    @([pscustomobject]@{
        Id = 'setting-1'; DisplayName = 'Group.Unified'
        Values = @(
            [pscustomobject]@{ Name = 'ExpirationRequired'; Value = 'True' },
            [pscustomobject]@{ Name = 'GroupLifetimeInDays'; Value = '180' }
        )
    })
}
function Get-MgGroupLifecyclePolicy {
    param($GroupLifecyclePolicyId, [switch]$All, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgGroupLifecyclePolicy'
    @([pscustomobject]@{ Id = 'glp-1'; GroupLifetimeInDays = 180; ManagedGroupTypes = 'All'; AlternateNotificationEmails = 'it@contoso.com' })
}
function Get-MgUserMemberOf {
    param($UserId, [switch]$All, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgUserMemberOf'
    if ($UserId -eq 'g1') {
        return @([pscustomobject]@{ Id = 'g1'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.group'; displayName = 'Satış Ekibi' } },
            [pscustomobject]@{ Id = 'r1'; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.directoryRole'; displayName = 'Rapor Okuyucusu' } })
    }
    return @()
}
function Get-MgGroupMember {
    param($GroupId, [switch]$All, $Property, $ErrorAction)
    @([pscustomobject]@{ Id = '1' }, [pscustomobject]@{ Id = '3' })
}
function Get-MgGroupOwner {
    param($GroupId, [switch]$All, $Property, $ErrorAction)
    if ($GroupId -eq 'g1') { @([pscustomobject]@{ Id = '1' }) } else { @() }
}

# --- B2B / Identity Protection --------------------------------------------------
function Get-MgPolicyAuthorizationPolicy {
    param($Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgPolicyAuthorizationPolicy'
    [pscustomobject]@{
        GuestUserRoleId = '2af84b1e-32c8-42b7-82bc-daa82404023b'
        AllowInvitesFrom = 'everyone'
        AllowedToSignUpEmailBasedSubscriptions = $false
    }
}
function Get-MgPolicyCrossTenantAccessPolicyDefault {
    param($Property, $ErrorAction)
    [pscustomobject]@{
        InboundTrust = [pscustomobject]@{ IsCompliantDeviceAccepted = $true; IsHybridAzureADJoinedDeviceAccepted = $false }
        B2BCollaborationOutbound = [pscustomobject]@{ Applications = [pscustomobject]@{ AccessType = 'allowed' } }
    }
}
function Get-MgRiskyUser {
    param([switch]$All, $Filter, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgRiskyUser'
    if ($env:M365_MOCK_READ_ERRORS -eq '1') { throw 'Your tenant is not licensed for this feature (Entra ID P2).' }
    @(
        [pscustomobject]@{ UserDisplayName = 'Ayşe Yılmaz'; UserPrincipalName = 'ayse@contoso.com'; RiskLevel = 'high'; RiskState = 'atRisk'; RiskDetail = 'none'; RiskLastUpdatedDateTime = (Get-Date).AddDays(-1) },
        [pscustomobject]@{ UserDisplayName = 'Mehmet Demir'; UserPrincipalName = 'mehmet@contoso.com'; RiskLevel = 'medium'; RiskState = 'remediated'; RiskDetail = 'userPassedMfa'; RiskLastUpdatedDateTime = (Get-Date).AddDays(-3) }
    )
}
function Get-MgRiskDetection {
    param([switch]$All, $Filter, $Property, $ErrorAction)
    Assert-MockItemRead 'Get-MgRiskDetection'
    @(
        [pscustomobject]@{ RiskEventType = 'unlikelyTravel'; RiskState = 'atRisk'; RiskLevel = 'high'; UserPrincipalName = 'ayse@contoso.com'; DetectionTimingType = 'offline'; AdditionalInfo = 'Beklenmedik konum'; DetectedDateTime = (Get-Date).AddDays(-2); Location = [pscustomobject]@{ City = 'İstanbul' }; IpAddress = '203.0.113.5'; Source = 'IdentityProtection' },
        [pscustomobject]@{ RiskEventType = 'anonymizedIPAddress'; RiskState = 'dismissed'; RiskLevel = 'low'; UserPrincipalName = 'mehmet@contoso.com'; DetectionTimingType = 'realtime'; AdditionalInfo = ''; DetectedDateTime = (Get-Date).AddDays(-4); Location = $null; IpAddress = '198.51.100.9'; Source = 'IdentityProtection' }
    )
}

# --- Giris gunlukleri (sign-in logs) --------------------------------------------
# Filtredeki "riskLevelDuringSignIn eq '<duzey>'" ifadesine uyar (gercek API gibi).
# $env:M365_MOCK_RISK_HIDDEN = '1' -> P2 olmayan kiraci gibi risk alanlari 'hidden' doner.
function Get-MgAuditLogSignIn {
    param($Filter, [switch]$All, $Top, $Property, $ErrorAction)
    Assert-MockFilterSyntax $Filter
    $hidden = ($env:M365_MOCK_RISK_HIDDEN -eq '1')
    $rows = @(
        [pscustomobject]@{
            CreatedDateTime = (Get-Date).AddHours(-2); UserPrincipalName = 'ayse@contoso.com'; UserDisplayName = 'Ayşe Yılmaz'; UserId = '1'
            AppDisplayName = 'Office 365'; ClientAppUsed = 'Browser'
            DeviceDetail = [pscustomobject]@{ Browser = 'Edge'; OperatingSystem = 'Windows 11' }
            Location = [pscustomobject]@{ City = 'İstanbul'; CountryOrRegion = 'TR' }
            IpAddress = '203.0.113.5'
            Status = [pscustomobject]@{ ErrorCode = 0; FailureReason = '' }
            AppliedConditionalAccessPolicies = @([pscustomobject]@{ DisplayName = 'Yöneticiler için MFA'; Result = 'success' })
            IsInteractive = $true; RiskLevelDuringSignIn = 'none'; RiskLevelAggregated = 'none'; RiskState = 'none'; RiskDetail = 'none'
            RiskEventTypesV2 = @(); CorrelationId = 'c1'
        },
        [pscustomobject]@{
            CreatedDateTime = (Get-Date).AddHours(-5); UserPrincipalName = 'mehmet@contoso.com'; UserDisplayName = 'Mehmet Demir'; UserId = '2'
            AppDisplayName = 'Exchange Online'; ClientAppUsed = 'Mobile Apps and Desktop clients'
            DeviceDetail = $null; Location = $null; IpAddress = '198.51.100.7'
            Status = [pscustomobject]@{ ErrorCode = 50126; FailureReason = 'Invalid username or password' }
            AppliedConditionalAccessPolicies = @([pscustomobject]@{ DisplayName = 'Rapor modu ilkesi'; Result = 'notApplied' })
            IsInteractive = $false; RiskLevelDuringSignIn = 'medium'; RiskLevelAggregated = 'medium'; RiskState = 'atRisk'; RiskDetail = 'none'
            RiskEventTypesV2 = @('anonymizedIPAddress'); CorrelationId = 'c2'
        },
        [pscustomobject]@{
            CreatedDateTime = (Get-Date).AddDays(-2); UserPrincipalName = 'ayse@contoso.com'; UserDisplayName = 'Ayşe Yılmaz'; UserId = '1'
            AppDisplayName = 'Azure Portal'; ClientAppUsed = 'Browser'
            DeviceDetail = $null; Location = [pscustomobject]@{ City = 'Lagos'; CountryOrRegion = 'NG' }; IpAddress = '192.0.2.44'
            Status = [pscustomobject]@{ ErrorCode = 0; FailureReason = '' }
            AppliedConditionalAccessPolicies = @()
            IsInteractive = $true; RiskLevelDuringSignIn = 'high'; RiskLevelAggregated = 'high'; RiskState = 'atRisk'; RiskDetail = 'none'
            RiskEventTypesV2 = @('unlikelyTravel'); CorrelationId = 'c3'
        }
    )
    if ($hidden) {
        foreach ($r in $rows) { $r.RiskLevelDuringSignIn = 'hidden'; $r.RiskLevelAggregated = 'hidden'; $r.RiskDetail = 'hidden' }
    }
    if ($Filter -and $Filter -match "riskLevelDuringSignIn eq '(\w+)'") {
        $lvl = $Matches[1]
        $rows = @($rows | Where-Object { $_.RiskLevelDuringSignIn -eq $lvl })
    }
    $upn = ConvertFrom-MockFilterLiteral $Filter 'userPrincipalName eq'
    if ($null -ne $upn) {
        $rows = @($rows | Where-Object { $_.UserPrincipalName -eq $upn })
    }
    if ($Top) { $rows = @($rows | Select-Object -First ([int]$Top)) }
    $rows
}

# --- Kosullu erisim ilkeleri ----------------------------------------------------
function New-MockCaPolicy {
    # Gercek SDK'da ic ice nesneler $null olmaz; ayarlanmamis denetim bos (IsEnabled = $null) nesnedir (D-033).
    param($Id, $Name, $State, $Roles = @(), $BuiltIn = @('mfa'), $Strength = $null, $Terms = @(), $GuestTypes = $null, [switch]$WithSession, $UserRisk = @(), $SignInRisk = @())
    $on = if ($WithSession) { $true } else { $null }
    [pscustomobject]@{
        Id = $Id; DisplayName = $Name; State = $State
        CreatedDateTime = (Get-Date).AddDays(-200); ModifiedDateTime = (Get-Date).AddDays(-10)
        Conditions = [pscustomobject]@{
            Users = [pscustomobject]@{ IncludeUsers = @('All'); ExcludeUsers = @(); IncludeGroups = @(); ExcludeGroups = @(); IncludeRoles = $Roles; ExcludeRoles = @()
                IncludeGuestsOrExternalUsers = [pscustomobject]@{ GuestOrExternalUserTypes = $GuestTypes }; ExcludeGuestsOrExternalUsers = [pscustomobject]@{ GuestOrExternalUserTypes = $null } }
            Applications = [pscustomobject]@{ IncludeApplications = @('All'); ExcludeApplications = @(); IncludeUserActions = @(); IncludeAuthenticationContextClassReferences = @() }
            Platforms = [pscustomobject]@{ IncludePlatforms = @('all'); ExcludePlatforms = @() }
            Locations = [pscustomobject]@{ IncludeLocations = @('All'); ExcludeLocations = @() }
            ClientAppTypes = @('all'); SignInRiskLevels = $SignInRisk; UserRiskLevels = $UserRisk
        }
        GrantControls = [pscustomobject]@{ BuiltInControls = $BuiltIn; CustomAuthenticationFactors = @(); Operator = 'OR'; TermsOfUse = $Terms; AuthenticationStrength = [pscustomobject]@{ DisplayName = $Strength } }
        SessionControls = [pscustomobject]@{
            SignInFrequency = [pscustomobject]@{ IsEnabled = $on; Type = $(if ($on) { 'hours' }); Value = $(if ($on) { 4 }); FrequencyInterval = $(if ($on) { 'timeBased' }) }
            PersistentBrowser = [pscustomobject]@{ IsEnabled = $on; Mode = $(if ($on) { 'never' }) }
            CloudAppSecurity = [pscustomobject]@{ IsEnabled = $null; CloudAppSecurityType = $null }
            ApplicationEnforcedRestrictions = [pscustomobject]@{ IsEnabled = $null }
            DisableResilienceDefaults = $null
        }
    }
}
function Get-MgIdentityConditionalAccessPolicy {
    param($PolicyId, [switch]$All, $Property, $ErrorAction)
    @(
        New-MockCaPolicy -Id 'p1' -Name 'Yöneticiler için MFA' -State 'enabled' -Roles @('Rol-1')
        New-MockCaPolicy -Id 'p2' -Name 'Eski ilke' -State 'disabled' -BuiltIn @() -Strength 'Phishing-resistant MFA' -Terms @('tou-1')
        New-MockCaPolicy -Id 'p3' -Name 'Rapor modu ilkesi' -State 'enabledForReportingButNotEnforced' -BuiltIn @() -GuestTypes 'b2bCollaborationGuest' -WithSession
        New-MockCaPolicy -Id 'p4' -Name 'Yüksek kullanıcı riski' -State 'enabled' -BuiltIn @('passwordChange') -UserRisk @('high')
    )
}

function Get-MgUserAuthenticationMethod {
    param($UserId, $ErrorAction)
    # $env:M365_MOCK_READ_ERRORS = '1' -> kullanici 3 icin yetki hatasi (okunamayan veri gorunurlugu, Faz 3.5)
    if ($env:M365_MOCK_READ_ERRORS -eq '1' -and $UserId -eq '3') { throw 'Insufficient privileges to complete the operation.' }
    if ($UserId -eq '1') {
        @([pscustomobject]@{ AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.microsoftAuthenticatorAuthenticationMethod' } })
    } else { @() }
}

# --- Exchange Online ------------------------------------------------------------
function Connect-ExchangeOnline { param([switch]$ShowBanner, [switch]$UseRPSSession, $ErrorAction) }
function Connect-IPPSSession { param([switch]$ShowBanner, $ErrorAction) }
function Disconnect-IPPSSession { param([switch]$Confirm, $ErrorAction) }
function Get-SupervisoryReviewPolicyV2 {
    param($ErrorAction)
    @(
        [pscustomobject]@{ Name = 'Hassas Veri Gözetimi'; Enabled = $true; Comment = 'Kişisel veri anahtar sözcükleri'; CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'admin@contoso.com'; WhenCreated = (Get-Date).AddDays(-120); WhenChanged = (Get-Date).AddDays(-10); Reviewers = @('ayse@contoso.com'); Identity = 'srp-1' },
        [pscustomobject]@{ Name = 'Eski Politika'; Enabled = $false; Comment = 'Devre dışı bırakıldı'; CreatedBy = 'eskiden@contoso.com'; LastModifiedBy = 'admin@contoso.com'; WhenCreated = (Get-Date).AddDays(-400); WhenChanged = (Get-Date).AddDays(-200); Reviewers = @(); Identity = 'srp-2' }
    )
}
function Get-InformationBarrierPolicy {
    param($ErrorAction)
    @(
        [pscustomobject]@{ Name = 'Satış - Araştırma'; State = 'Active'; AssignedSegment = 'Satış'; SegmentsBlocked = @('Araştırma'); SegmentsAllowed = @(); Comment = 'Bilgi paylaşımı engeli'; CreatedBy = 'admin@contoso.com'; WhenCreated = (Get-Date).AddDays(-90); Guid = 'ibp-1' },
        [pscustomobject]@{ Name = 'Eski Engel'; State = 'Inactive'; AssignedSegment = 'BT'; SegmentsBlocked = @(); SegmentsAllowed = @('Finans'); Comment = 'Kullanım dışı'; CreatedBy = 'admin@contoso.com'; WhenCreated = (Get-Date).AddDays(-300); Guid = 'ibp-2' }
    )
}
function Disconnect-ExchangeOnline { param([switch]$Confirm, $ErrorAction) }
function Get-ConnectionInformation { param($ErrorAction) @() }
function Get-JournalRule {
    param($ErrorAction)
    Assert-MockItemRead 'Get-JournalRule'
    @([pscustomobject]@{ Name = 'Kurumsal Günlük'; Enabled = $true; Scope = 'Global'; Recipient = 'journal@contoso.com'; JournalEmailAddress = 'journal@contoso.com'; Identity = 'jr1' })
}
function Get-MessageTrace {
    param($StartDate, $EndDate, $PageSize, $SenderAddress, $RecipientAddress, $Status, $ErrorAction)
    @(
        [pscustomobject]@{ Received = (Get-Date).AddHours(-1); SenderAddress = 'ayse@contoso.com'; RecipientAddress = 'mehmet@contoso.com'; Subject = 'Toplantı'; Status = 'Delivered'; FromIP = '203.0.113.5'; ToIP = '198.51.100.8'; Size = '15 KB'; MessageId = 'm1'; MessageTraceId = 't1' },
        [pscustomobject]@{ Received = (Get-Date).AddHours(-2); SenderAddress = 'zeynep@contoso.com'; RecipientAddress = 'yok@example.com'; Subject = 'Rapor'; Status = 'Failed'; FromIP = '203.0.113.6'; ToIP = ''; Size = '22 KB'; MessageId = 'm2'; MessageTraceId = 't2' }
    )
}
# Get-MessageTraceV2 (Learn): sorgu basina en fazla 10 gun, ResultSize 1..5000 (varsayilan 1000),
# sayfalama yok; devam: -StartingRecipientAddress + -EndDate (son kaydin alicisi / Received).
# Sonuclar Received'a gore yeniden eskiye (siralama belgelenmemis; mock varsayimi).
#   M365_MOCK_PAGING=1: son 20 gune yayilmis 12.000 kayit (her 144 saniyede bir)
function Get-MessageTraceV2 {
    param($StartDate, $EndDate, $ResultSize, $StartingRecipientAddress, $SenderAddress, $RecipientAddress, $Status, $MessageId, $MessageTraceId, $ErrorAction)
    if (-not $StartDate) { $StartDate = (Get-Date).ToUniversalTime().AddHours(-48) }
    if (-not $EndDate) { $EndDate = (Get-Date).ToUniversalTime() }
    if (([datetime]$EndDate - [datetime]$StartDate).TotalDays -gt 10.0001) { throw 'The date range must be 10 days or less per query.' }
    $size = if ($ResultSize) { [int]$ResultSize } else { 1000 }
    if ($size -lt 1 -or $size -gt 5000) { throw 'ResultSize must be between 1 and 5000.' }
    if (-not (Test-Path variable:global:M365MockTraceData)) {
        # Learn: cikti zamanlari UTC'dir; nesnede dilim bilgisi yoktur (Kind=Unspecified)
        $now = [datetime]::SpecifyKind((Get-Date).ToUniversalTime(), 'Unspecified')
        if ($env:M365_MOCK_PAGING -eq '1') {
            $global:M365MockTraceData = @(for ($i = 0; $i -lt 12000; $i++) {
                    [pscustomobject]@{ Received = $now.AddSeconds(-144 * $i - 60); SenderAddress = "gonderen$($i % 40)@example.com"; RecipientAddress = "alici$($i % 7)@contoso.com"; Subject = "İleti $i"; Status = $(if ($i % 25 -eq 0) { 'Failed' } else { 'Delivered' }); FromIP = '203.0.113.5'; ToIP = ''; Size = 2048; MessageId = "<m$i@example.com>"; MessageTraceId = [guid]::NewGuid().ToString() }
                })
        }
        else {
            $global:M365MockTraceData = @(
                [pscustomobject]@{ Received = $now.AddHours(-1); SenderAddress = 'ayse@contoso.com'; RecipientAddress = 'mehmet@contoso.com'; Subject = 'Toplantı'; Status = 'Delivered'; FromIP = '203.0.113.5'; ToIP = '198.51.100.8'; Size = 15360; MessageId = 'm1'; MessageTraceId = 't1' },
                [pscustomobject]@{ Received = $now.AddHours(-2); SenderAddress = 'zeynep@contoso.com'; RecipientAddress = 'yok@example.com'; Subject = 'Rapor'; Status = 'Failed'; FromIP = '203.0.113.6'; ToIP = ''; Size = 22528; MessageId = 'm2'; MessageTraceId = 't2' }
            )
        }
    }
    $hits = @($global:M365MockTraceData | Where-Object {
            $_.Received -ge [datetime]$StartDate -and $_.Received -le [datetime]$EndDate -and
            (-not $StartingRecipientAddress -or $_.Received -lt [datetime]$EndDate -or $_.RecipientAddress -gt $StartingRecipientAddress) -and
            (-not $SenderAddress -or $_.SenderAddress -eq $SenderAddress) -and
            (-not $RecipientAddress -or $_.RecipientAddress -eq $RecipientAddress) -and
            (-not $Status -or $_.Status -eq $Status)
        })
    return @($hits | Select-Object -First $size)
}
function Get-Mailbox {
    param($ResultSize, $RecipientTypeDetails, $Identity, $Filter, $ErrorAction)
    Assert-MockFilterSyntax $Filter
    @(
        [pscustomobject]@{ DisplayName = 'Ayşe Yılmaz'; PrimarySmtpAddress = 'ayse@contoso.com'; UserPrincipalName = 'ayse@contoso.com'; RecipientTypeDetails = 'UserMailbox'; Database = 'DB01'; ProhibitSendQuota = '49.5 GB'; ProhibitSendReceiveQuota = '50 GB'; ForwardingAddress = $null; ForwardingSmtpAddress = 'smtp:disari@example.org'; DeliverToMailboxAndForward = $false; GrantSendOnBehalfTo = @(); ArchiveStatus = 'None'; ArchiveQuota = '100 GB'; ArchiveWarningQuota = '90 GB'; AutoExpandingArchiveEnabled = $false },
        [pscustomobject]@{ DisplayName = 'Satış Havuzu'; PrimarySmtpAddress = 'satis@contoso.com'; UserPrincipalName = 'satis@contoso.com'; RecipientTypeDetails = 'SharedMailbox'; Database = 'DB01'; ProhibitSendQuota = '49.5 GB'; ProhibitSendReceiveQuota = '50 GB'; ForwardingAddress = $null; ForwardingSmtpAddress = $null; DeliverToMailboxAndForward = $false; GrantSendOnBehalfTo = @(); ArchiveStatus = 'None'; ArchiveQuota = '100 GB'; ArchiveWarningQuota = '90 GB'; AutoExpandingArchiveEnabled = $false },
        [pscustomobject]@{ DisplayName = 'İç Yönlendirme'; PrimarySmtpAddress = 'ic@contoso.com'; UserPrincipalName = 'ic@contoso.com'; RecipientTypeDetails = 'UserMailbox'; Database = 'DB01'; ProhibitSendQuota = '49.5 GB'; ProhibitSendReceiveQuota = '50 GB'; ForwardingAddress = $null; ForwardingSmtpAddress = 'smtp:sef@contoso.com'; DeliverToMailboxAndForward = $true; GrantSendOnBehalfTo = @('onbehalf@contoso.com'); ArchiveStatus = 'Active'; ArchiveQuota = '100 GB'; ArchiveWarningQuota = '90 GB'; AutoExpandingArchiveEnabled = $true }
    )
    # M365_MOCK_QUOTA_CASES=1: sinira yakin, dolu, sinirsiz ve kotasi okunamayan kutular (istatistik: 1.234 GB)
    if ($env:M365_MOCK_QUOTA_CASES -eq '1') {
        foreach ($c in @(@('uyari', '1.3 GB (1,395,864,371 bytes)'), @('dolu', '1.2 GB (1,288,490,188 bytes)'), @('sinirsiz', 'Unlimited'), @('kotasiz', $null))) {
            [pscustomobject]@{ DisplayName = $c[0]; PrimarySmtpAddress = "$($c[0])@contoso.com"; UserPrincipalName = "$($c[0])@contoso.com"; RecipientTypeDetails = 'UserMailbox'; Database = 'DB01'; ProhibitSendQuota = $c[1]; ProhibitSendReceiveQuota = $c[1] }
        }
    }
    # $env:M365_MOCK_FWD_CASES = '1' -> yonlendirme siniflandirmasi icin ek kenar durumlari
    if ($env:M365_MOCK_FWD_CASES -eq '1') {
        $base = @{ RecipientTypeDetails = 'UserMailbox'; Database = 'DB01'; ProhibitSendQuota = '49.5 GB'; ProhibitSendReceiveQuota = '50 GB'; DeliverToMailboxAndForward = $false; GrantSendOnBehalfTo = @(); ArchiveStatus = 'None'; ArchiveQuota = '100 GB'; ArchiveWarningQuota = '90 GB'; AutoExpandingArchiveEnabled = $false }
        foreach ($c in @(
            @{ DisplayName = 'Taklit Alan Adı'; PrimarySmtpAddress = 'taklit@contoso.com'; ForwardingAddress = $null; ForwardingSmtpAddress = 'smtp:x@kotucontoso.com' },
            @{ DisplayName = 'Kişiye Yönlendirme'; PrimarySmtpAddress = 'kisi@contoso.com'; ForwardingAddress = 'Dış Ortak'; ForwardingSmtpAddress = $null },
            @{ DisplayName = 'İkinci Alan Adı'; PrimarySmtpAddress = 'iki@contoso.com'; ForwardingAddress = $null; ForwardingSmtpAddress = 'smtp:mudur@contoso.com.tr' },
            @{ DisplayName = 'Kural Okunamayan'; PrimarySmtpAddress = 'hata@contoso.com'; ForwardingAddress = $null; ForwardingSmtpAddress = $null },
            @{ DisplayName = 'EX Kural'; PrimarySmtpAddress = 'ex@contoso.com'; ForwardingAddress = $null; ForwardingSmtpAddress = $null }
        )) {
            $h = $base.Clone(); foreach ($k in $c.Keys) { $h[$k] = $c[$k] }; $h['UserPrincipalName'] = $c.PrimarySmtpAddress
            [pscustomobject]$h
        }
    }
}
function Get-AcceptedDomain {
    param($ErrorAction)
    Assert-MockItemRead 'Get-AcceptedDomain'
    @(
        [pscustomobject]@{ DomainName = 'contoso.com'; DomainType = 'Authoritative'; Default = $true },
        [pscustomobject]@{ DomainName = 'contoso.com.tr'; DomainType = 'Authoritative'; Default = $false },
        [pscustomobject]@{ DomainName = 'contoso.onmicrosoft.com'; DomainType = 'Authoritative'; Default = $false }
    )
}
function Get-Recipient {
    param($Identity, $ErrorAction)
    switch -Wildcard ([string]$Identity) {
        'Dış Ortak'          { return [pscustomobject]@{ Name = 'Dış Ortak'; RecipientType = 'MailContact'; PrimarySmtpAddress = 'disortak@contoso.com'; ExternalEmailAddress = 'SMTP:ortak@partner.example' } }
        '/o=*cn=sef*'        { return [pscustomobject]@{ Name = 'Şef'; RecipientType = 'UserMailbox'; PrimarySmtpAddress = 'sef@contoso.com'; ExternalEmailAddress = $null } }
        '/o=*cn=kontak*'     { return [pscustomobject]@{ Name = 'Kontak'; RecipientType = 'MailContact'; PrimarySmtpAddress = 'kontak@contoso.com'; ExternalEmailAddress = 'SMTP:gizli@gmail.example' } }
        default              { throw "Mock: recipient '$Identity' not found" }
    }
}
function Get-HostedContentFilterPolicy {
    param($ErrorAction)
    if ($env:M365_MOCK_READ_ERRORS -eq '1') { throw 'The operation could not be performed because the user does not have the required role.' }
    @([pscustomobject]@{ Name = 'Varsayılan'; IsDefault = $true; SpamAction = 'MoveToJmf'; HighConfidenceSpamAction = 'Quarantine'; PhishSpamAction = 'Quarantine'; BulkSpamAction = 'MoveToJmf'; QuarantineRetentionPeriod = 30; HighConfidencePhishAction = 'Quarantine'; BulkThreshold = 7; Identity = 'Default' })
}
function Get-HostedOutboundSpamFilterPolicy {
    param($ErrorAction)
    @([pscustomobject]@{ Name = 'Varsayılan'; IsDefault = $true; RecipientLimitExternalPerHour = 500; RecipientLimitInternalPerHour = 1000; ActionWhenThresholdReached = 'BlockUser'; AutoForwardingMode = 'Automatic'; Identity = 'Default' })
}
function Get-MalwareFilterPolicy {
    param($ErrorAction)
    @([pscustomobject]@{ Name = 'Varsayılan'; IsDefault = $true; EnableFileFilter = $true; FileTypes = @('exe', 'js'); ZapEnabled = $true; FileTypeAction = 'Reject'; Identity = 'Default' })
}
function Get-TransportConfig {
    param($ErrorAction)
    [pscustomobject]@{ SmtpClientAuthenticationDisabled = $true; ExternalPostmasterAddress = 'postmaster@contoso.com' }
}
function Get-OrganizationConfig {
    param($ErrorAction)
    [pscustomobject]@{ Name = 'contoso.onmicrosoft.com'; Identity = 'contoso.onmicrosoft.com'; RejectDirectSend = $false }
}
function Get-SafeLinksPolicy {
    param($ErrorAction)
    if ($env:M365_MOCK_READ_ERRORS -eq '1') { throw 'The term ''Get-SafeLinksPolicy'' is not recognized (Defender for Office 365 lisansi yok).' }
    @([pscustomobject]@{ Name = 'Default SafeLinks'; EnableSafeLinksForEmail = $true; EnableSafeLinksForTeams = $true; EnableSafeLinksForOffice = $true; TrackClicks = $true; AllowClickThrough = $false; ScanUrls = $true; EnableForInternalSenders = $true })
}
function Get-SafeAttachmentPolicy {
    param($ErrorAction)
    @([pscustomobject]@{ Name = 'Default SafeAttachments'; Enable = $true; Action = 'Block'; Redirect = $false; RedirectAddress = $null })
}
function Get-AntiPhishPolicy {
    param($ErrorAction)
    @([pscustomobject]@{ Name = 'Default AntiPhish'; IsDefault = $true; Enabled = $true; EnableMailboxIntelligence = $true; EnableSpoofIntelligence = $true; PhishThresholdLevel = 2; TargetedUserProtectionAction = 'NoAction' })
}
# Exchange tehdit ilkesi kurallari: oncelik ve kapsam ilkede degil kuraldadir (Learn).
function Get-SafeLinksRule { param($Identity, $State, $ErrorAction) @([pscustomobject]@{ Name = 'SafeLinks kuralı'; SafeLinksPolicy = 'Default SafeLinks'; Priority = 0; State = 'Enabled'; SentTo = @(); SentToMemberOf = @(); RecipientDomainIs = @('contoso.com'); ExceptIfSentTo = @('istisna@contoso.com') }) }
function Get-SafeAttachmentRule { param($Identity, $State, $ErrorAction) @([pscustomobject]@{ Name = 'SafeAttachments kuralı'; SafeAttachmentPolicy = 'Default SafeAttachments'; Priority = 0; State = 'Disabled'; SentTo = @('ayse@contoso.com'); SentToMemberOf = @(); RecipientDomainIs = @() }) }
function Get-AntiPhishRule { param($Identity, $State, $ErrorAction) @() }
function Get-HostedContentFilterRule { param($Identity, $State, $ErrorAction) @() }
function Get-HostedOutboundSpamFilterRule { param($Identity, $State, $ErrorAction) @() }
function Get-MalwareFilterRule { param($Identity, $State, $ErrorAction) @() }
# Learn: -Page ve -PageSize 1..1000; varsayilan PageSize 100, Page 1.
#   M365_MOCK_PAGING=1: 2300 karantina iletisi
function Get-QuarantineMessage {
    param($StartReceivedDate, $EndReceivedDate, $PageSize, $Page, $RecipientAddress, $ErrorAction)
    $all = @(
        [pscustomobject]@{ ReceivedTime = (Get-Date).AddDays(-1); SenderAddress = 'spam@example.com'; RecipientAddress = @('ayse@contoso.com'); Subject = 'Şüpheli teklif'; QuarantineTypes = @('Spam'); PolicyName = 'Default'; PolicyType = 'Spam'; Direction = 'Inbound'; Size = '12 KB'; Expires = (Get-Date).AddDays(15); ReleaseStatus = 'NotReleased'; Identity = 'q1' },
        [pscustomobject]@{ ReceivedTime = (Get-Date).AddDays(-2); SenderAddress = 'bad@example.net'; RecipientAddress = @('mehmet@contoso.com'); Subject = 'Fatura'; QuarantineTypes = @('Malware'); PolicyName = 'Default'; PolicyType = 'Malware'; Direction = 'Inbound'; Size = '34 KB'; Expires = (Get-Date).AddDays(15); ReleaseStatus = 'NotReleased'; Identity = 'q2' }
    )
    #   M365_MOCK_QUARANTINE_TYPES=1: Learn'deki butun karantina nedenlerinden birer ileti
    if ($env:M365_MOCK_QUARANTINE_TYPES -eq '1') {
        $all += @(foreach ($qt in 'Bulk', 'DataLossPrevention', 'FileTypeBlock', 'HighConfPhish', 'Phish', 'SPOMalware', 'TransportRule') { [pscustomobject]@{ ReceivedTime = (Get-Date).AddHours(-3); SenderAddress = "$qt@example.org"; RecipientAddress = @('ayse@contoso.com'); Subject = "Neden $qt"; QuarantineTypes = $qt; PolicyName = 'Default'; PolicyType = 'HostedContentFilterPolicy'; Direction = 'Inbound'; Size = 1024; Expires = (Get-Date).AddDays(15); ReleaseStatus = 'NotReleased'; Identity = "q-$qt" } })
    }
    if ($env:M365_MOCK_PAGING -eq '1') {
        $all += @(for ($i = 3; $i -le 2300; $i++) { [pscustomobject]@{ ReceivedTime = (Get-Date).AddMinutes(-$i); SenderAddress = "spam$i@example.com"; RecipientAddress = @('ayse@contoso.com'); Subject = "Toplu ileti $i"; QuarantineTypes = @('Spam'); PolicyName = 'Default'; PolicyType = 'Spam'; Direction = 'Inbound'; Size = '5 KB'; Expires = (Get-Date).AddDays(15); ReleaseStatus = 'NotReleased'; Identity = "q$i" } })
    }
    $size = if ($PageSize) { [int]$PageSize } else { 100 }
    $pg = if ($Page) { [int]$Page } else { 1 }
    if ($size -lt 1 -or $size -gt 1000 -or $pg -lt 1 -or $pg -gt 1000) { throw 'Page and PageSize must be between 1 and 1000.' }
    $start = ($pg - 1) * $size
    if ($start -ge $all.Count) { return @() }
    return @($all[$start..([Math]::Min($start + $size, $all.Count) - 1)])
}
function New-MockTransportRule {
    param($Name, $State, $Priority, [hashtable]$Set = @{})
    $rule = [pscustomobject]@{
        Name = $Name; State = $State; Priority = $Priority; Mode = 'Enforce'
        From = $null; FromMemberOf = $null; SentTo = $null; SentToMemberOf = $null
        SubjectContainsWords = @(); SubjectOrBodyContainsWords = @(); AttachmentExtensionMatchesWords = @()
        FromScope = 'NotInOrganization'; SentToScope = 'InOrganization'
        ExceptIfFrom = @(); ExceptIfSentTo = @()
        RejectMessageReasonText = $null; DeleteMessage = $false; Quarantine = $false
        RedirectMessageTo = @(); BlindCopyTo = @(); CopyTo = @(); PrependSubject = $null
        SetSCL = $null; ApplyClassification = $null; ApplyHtmlDisclaimerText = $null
        SetHeaderName = $null; SetHeaderValue = $null
        Comments = ''; CreatedBy = 'admin@contoso.com'; WhenChanged = (Get-Date).AddDays(-10)
        RuleVersion = '15.0'; Identity = $Name
        Description = "If the message: Is received from 'Outside the organization'`r`nTake the following actions: $Name"
    }
    foreach ($k in $Set.Keys) { $rule.$k = $Set[$k] }
    $rule
}
function Get-TransportRule {
    param($ErrorAction)
    @(
        New-MockTransportRule -Name 'Harici göndereni engelle' -State 'Enabled' -Priority 0 -Set @{ DeleteMessage = $true }
        New-MockTransportRule -Name 'İmza ekle' -State 'Disabled' -Priority 1 -Set @{ CopyTo = @('disari@example.com') }
    )
}
function Get-Place {
    param($Identity, $ErrorAction)
    # Kimlige gore farkli konum/kapasite (09 -Location / -MinimumCapacity filtrelerini sinamak icin).
    switch -Wildcard ([string]$Identity) {
        'satis@*' { return [pscustomobject]@{ City = 'Ankara'; Building = 'Şube'; Capacity = 4 } }
        'ic@*'    { return [pscustomobject]@{ City = 'İzmir'; Building = 'Merkez'; Capacity = 20 } }
        default   { return [pscustomobject]@{ City = 'İstanbul'; Building = 'Merkez'; Capacity = 12 } }
    }
}
function Get-CalendarProcessing {
    param($Identity, $ErrorAction)
    Assert-MockItemRead 'Get-CalendarProcessing'
    [pscustomobject]@{
        AutomateProcessing = 'AutoAccept'; AllowConflicts = $false; BookingWindowInDays = 180
        MaximumDurationInMinutes = 1440; ResourceDelegates = @('ayse@contoso.com')
        AllBookInPolicy = $true; BookInPolicy = @(); RequestInPolicy = @()
    }
}
# Birlesik denetim gunlugu (Learn: Search-UnifiedAuditLog). SessionId + ReturnLargeSet ile ayni
# komut tekrarlandikca sonraki sayfa doner; bitince bos. Her kayitta ResultIndex / ResultCount.
#   M365_MOCK_AUDIT_COUNT=N          : N adet uretilmis kayit (sayfalama sinamasi)
#   M365_MOCK_AUDIT_REPORTED_TOTAL=N : hizmetin bildirdigi toplam (ResultCount) N; oturum ise
#                                      eldeki kayitlarla biter (50.000 siniri benzetimi)
$global:M365MockAuditSessions = @{}
function Search-UnifiedAuditLog {
    param($StartDate, $EndDate, $ResultSize, $SessionId, $SessionCommand, $UserIds, $Operations, $RecordType, $ObjectIds, $SiteIds, $ErrorAction)
    if ($env:M365_MOCK_READ_ERRORS -eq '1') { throw 'The operation could not be performed because the user does not have the required role (View-Only Audit Logs).' }
    if ($ResultSize -and [int]$ResultSize -gt 5000) { throw 'ResultSize must be between 1 and 5000.' }
    # Faz 5.2c: RecordType gercek cmdlet'te AuditRecordType enum'udur; gecersiz ad (or. "Exchange",
    # "Teams") parametre baglamada hata verir. Liste: Management Activity API AuditLogRecordType (bir kismi).
    if ($RecordType) {
        $validRecordTypes = @('ExchangeAdmin', 'ExchangeItem', 'ExchangeItemGroup', 'SharePoint', 'SharePointFileOperation',
            'OneDrive', 'AzureActiveDirectory', 'AzureActiveDirectoryAccountLogon', 'SharePointSharingOperation',
            'MicrosoftTeams', 'MicrosoftTeamsAdmin', 'ThreatIntelligence', 'ThreatIntelligenceUrl',
            'ThreatIntelligenceAtpContent', 'SecurityComplianceCenterEOPCmdlet', 'ExchangeAggregatedOperation',
            'SkypeForBusinessCmdlets', 'SkypeForBusinessPSTNUsage', 'SkypeForBusinessUsersBlocked')
        # Faz 5.2d: 22 numarali tur Learn'de "Viva Engage" diye yaziliyor; cmdlet adi dogrulanamadigi icin listede yok.
        if ($validRecordTypes -notcontains [string]$RecordType) {
            throw "Cannot bind parameter 'RecordType'. Cannot convert value `"$RecordType`" to an audit record type (mock: AuditLogRecordType listesinde yok)."
        }
    }
    $n = 0
    if ($env:M365_MOCK_AUDIT_COUNT) { $n = [int]$env:M365_MOCK_AUDIT_COUNT }
    if ($n -gt 0) {
        $now = Get-Date
        $data = for ($i = 0; $i -lt $n; $i++) {
            [pscustomobject]@{ CreationDate = $now.AddMinutes(-$i); UserIds = "u$($i % 50)@contoso.com"; Operations = 'FileDeleted'; RecordType = 'SharePointFileOperation'; AuditData = ('{{"Workload":"SharePoint","UserId":"u{0}@contoso.com","ObjectId":"doc{1}","SiteUrl":"https://contoso.sharepoint.com/sites/s{0}","SourceFileName":"dosya{1}.docx","SourceFileExtension":"docx"}}' -f ($i % 50), $i); ResultIndex = 0; ResultCount = 0 }
        }
        $data = @($data)
    }
    else {
        $data = @(
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-1); UserIds = 'ayse@contoso.com'; Operations = 'FileAccessed'; RecordType = 'SharePointFileOperation'; AuditData = '{"Workload":"SharePoint","UserId":"ayse@contoso.com","ClientIP":"203.0.113.5","ObjectId":"doc1","SiteUrl":"https://contoso.sharepoint.com"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-2); UserIds = 'mehmet@contoso.com'; Operations = 'MailboxLogin'; RecordType = 'ExchangeItem'; AuditData = '{"UserType":0,"Workload":"Exchange","UserId":"mehmet@contoso.com"}'; ResultIndex = 0; ResultCount = 0 },
            # Faz 5.2c: UserType gercekte sayidir (Self.UserType, Edm.Int32; 0 Regular, 2 Admin)
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-3); UserIds = 'admin@contoso.com'; Operations = 'Set-Mailbox'; RecordType = 'ExchangeAdmin'; AuditData = '{"UserType":2,"Workload":"Exchange","ObjectId":"ayse@contoso.com","ClientIP":"10.0.0.5","UserAgent":"PowerShell","ResultStatus":"Success","Parameters":[{"Name":"ForwardingSmtpAddress","Value":"x"}]}'; ResultIndex = 0; ResultCount = 0 },
            # Faz 4.3b: Learn "Audit log activities" islem adlari ve Defender kayit turleri (28/41/47)
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-4); UserIds = 'admin@contoso.com'; Operations = 'Change user license.'; RecordType = 'AzureActiveDirectory'; AuditData = '{"Workload":"AzureActiveDirectory","ObjectId":"mehmet@contoso.com","ClientIP":"10.0.0.5","ResultStatus":"Success"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-5); UserIds = 'admin@contoso.com'; Operations = 'Add member to role.'; RecordType = 'AzureActiveDirectory'; AuditData = '{"Workload":"AzureActiveDirectory","ObjectId":"zeynep@contoso.com","ResultStatus":"Success"}'; ResultIndex = 0; ResultCount = 0 },
            # Faz 5.2c: Entra yonetici islemi UserType 0 ile kaydedilir (Learn); listede olmayan Exchange
            # yonetici cmdlet'i ise UserType 2 ile yakalanir
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-5.5); UserIds = 'admin@contoso.com'; Operations = 'Update user.'; RecordType = 'AzureActiveDirectory'; AuditData = '{"UserType":0,"Workload":"AzureActiveDirectory","ObjectId":"ayse@contoso.com","ResultStatus":"Success"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-5.7); UserIds = 'admin@contoso.com'; Operations = 'Set-AdminAuditLogConfig'; RecordType = 'ExchangeAdmin'; AuditData = '{"UserType":2,"Workload":"Exchange","ObjectId":"Admin Audit Log Settings","ResultStatus":"True"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-6); UserIds = 'ayse@contoso.com'; Operations = 'FileDeleted'; RecordType = 'SharePointFileOperation'; AuditData = '{"Workload":"SharePoint","ObjectId":"https://contoso.sharepoint.com/sites/satis/Shared Documents/teklif.docx","SiteUrl":"https://contoso.sharepoint.com/sites/satis/","SourceFileName":"teklif.docx","SourceFileExtension":"docx"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-7); UserIds = 'mehmet@contoso.com'; Operations = 'FileDeletedFirstStageRecycleBin'; RecordType = 'SharePointFileOperation'; AuditData = '{"Workload":"SharePoint","ObjectId":"https://contoso.sharepoint.com/sites/ik/Shared Documents/bordro.xlsx","SiteUrl":"https://contoso.sharepoint.com/sites/ik/","SourceFileName":"bordro.xlsx","SourceFileExtension":"xlsx"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-8); UserIds = ''; Operations = 'ThreatIntelligence'; RecordType = 'ThreatIntelligence'; AuditData = '{"Workload":"ThreatIntelligence","P1Sender":"bounce@kotu.example","P2Sender":"fatura@kotu.example","Recipients":["ayse@contoso.com"],"Subject":"Ödenmemiş fatura","Verdict":"Phish","DetectionMethod":"URL detonation","ThreatsAndDetectionTech":"[\"Phish: [URL detonation reputation]\"]","Delivery Action":"Blocked","SenderIp":"198.51.100.20","MessageTime":"2026-12-19T08:00:00Z"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-9); UserIds = 'mehmet@contoso.com'; Operations = 'ThreatIntelligenceUrl'; RecordType = 'ThreatIntelligenceUrl'; AuditData = '{"Workload":"ThreatIntelligence","UserId":"mehmet@contoso.com","AppName":"Mail","URL":"http://kotu.example/giris","URLClickAction":2,"UserIp":"10.0.0.9","TimeOfClick":"2026-12-19T09:00:00Z"}'; ResultIndex = 0; ResultCount = 0 },
            [pscustomobject]@{ CreationDate = (Get-Date).AddHours(-10); UserIds = ''; Operations = 'ThreatIntelligenceAtpContent'; RecordType = 'ThreatIntelligenceAtpContent'; AuditData = '{"Workload":"ThreatIntelligence","FileData":{"FileName":"zararli.docm"},"SourceWorkload":0,"DetectionMethod":"ATP safe attachments","LastModifiedBy":"zeynep@contoso.com"}'; ResultIndex = 0; ResultCount = 0 }
        )
    }
    # Sunucu tarafi filtreler (Learn): Operations (herhangi biri), RecordType, ObjectIds (joker),
    # SiteIds (site GUID; URL verilirse eslesmez)
    if ($Operations) { $ops = @($Operations); $data = @($data | Where-Object { $ops -contains $_.Operations }) }
    if ($RecordType) { $data = @($data | Where-Object { $_.RecordType -eq [string]$RecordType }) }
    if ($ObjectIds) { $pats = @($ObjectIds); $data = @($data | Where-Object { $oid = [string](($_.AuditData | ConvertFrom-Json).PSObject.Properties['ObjectId'].Value); @($pats | Where-Object { $oid -like $_ }).Count -gt 0 }) }
    if ($SiteIds) { $ids = @($SiteIds); $data = @($data | Where-Object { $sp = ($_.AuditData | ConvertFrom-Json).PSObject.Properties['SiteId']; $sp -and ($ids -contains [string]$sp.Value) }) }
    $reported = $data.Count
    if ($env:M365_MOCK_AUDIT_REPORTED_TOTAL) { $reported = [int]$env:M365_MOCK_AUDIT_REPORTED_TOTAL }
    $cap = [Math]::Min($data.Count, 50000)
    $size = if ($ResultSize) { [int]$ResultSize } else { 100 }
    $offset = 0
    if ($SessionId) {
        if ($global:M365MockAuditSessions.ContainsKey($SessionId)) { $offset = $global:M365MockAuditSessions[$SessionId] }
    }
    if ($offset -ge $cap) { return @() }
    $last = [Math]::Min($offset + $size, $cap) - 1
    if ($SessionId) { $global:M365MockAuditSessions[$SessionId] = $last + 1 }
    $page = @($data[$offset..$last])
    # Learn: kayit zamani UTC; nesnede dilim bilgisi yoktur
    for ($i = 0; $i -lt $page.Count; $i++) { if ($page[$i].CreationDate.Kind -eq 'Local') { $page[$i].CreationDate = [datetime]::SpecifyKind($page[$i].CreationDate.ToUniversalTime(), 'Unspecified') } $page[$i].ResultIndex = $offset + $i + 1; $page[$i].ResultCount = $reported }
    return $page
}
function Get-MailboxPermission {
    param($Identity, $ErrorAction)
    Assert-MockItemRead 'Get-MailboxPermission'
    @([pscustomobject]@{ User = 'delege@contoso.com'; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false })
}
function Get-RecipientPermission {
    param($Identity, $ErrorAction)
    @([pscustomobject]@{ Trustee = 'sendas@contoso.com'; AccessRights = @('SendAs'); IsInherited = $false })
}
function Get-InboxRule {
    param($Mailbox, [switch]$All, $ErrorAction)
    if ($Mailbox -eq 'ayse@contoso.com') {
        @([pscustomobject]@{ Name = 'Harici yönlendir'; Enabled = $true; ForwardTo = @('[SMTP:disari@example.com]'); ForwardAsAttachmentTo = @(); RedirectTo = @() })
    }
    elseif ($Mailbox -eq 'ic@contoso.com') {
        @([pscustomobject]@{ Name = 'Şefe yönlendir'; Enabled = $true; ForwardTo = @('[SMTP:sef@contoso.com]'); ForwardAsAttachmentTo = @(); RedirectTo = @() })
    }
    elseif ($Mailbox -eq 'hata@contoso.com') {
        throw "Mock: The operation couldn't be performed because object 'hata@contoso.com' couldn't be found."
    }
    elseif ($Mailbox -eq 'ex@contoso.com') {
        @(
            [pscustomobject]@{ Name = 'Şefe EX'; Enabled = $true; ForwardTo = @('"Şef" [EX:/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=sef]'); ForwardAsAttachmentTo = @(); RedirectTo = @() },
            [pscustomobject]@{ Name = 'Kontağa EX'; Enabled = $false; ForwardTo = @(); ForwardAsAttachmentTo = @(); RedirectTo = @('"Kontak" [EX:/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=kontak]') }
        )
    }
    else { @() }
}
function Get-MailboxStatistics {
    param($Identity, [switch]$Archive, $ErrorAction)
    Assert-MockItemRead 'Get-MailboxStatistics'
    [pscustomobject]@{
        TotalItemSize        = '1.234 GB (1,325,000,000 bytes)'
        TotalDeletedItemSize = '12 MB (12,582,912 bytes)'
        ItemCount            = 4321
        DeletedItemCount     = 42
        LastLogonTime        = (Get-Date).AddDays(-3)
        LastUserActionTime   = (Get-Date).AddDays(-2)
        Database             = 'DB01'
    }
}

# --- Power Platform --------------------------------------------------------------
function Add-PowerAppsAccount { param($ErrorAction) }
function Remove-PowerAppsAccount { param($ErrorAction) }
function New-MockPpEnvironment {
    param($Name, $Id, $Type, [bool]$IsDefault, $Region, $InstanceUrl)
    [pscustomobject]@{
        DisplayName = $Name
        EnvironmentName = $Id
        EnvironmentType = $Type
        IsDefault = $IsDefault
        Location = $Region
        CreatedTime = (Get-Date).AddDays(-300)
        CreatedBy = [pscustomobject]@{ id = 'u-admin'; displayName = 'admin@contoso.com'; userPrincipalName = 'admin@contoso.com' }
        CommonDataServiceDatabaseProvisioningState = 'Succeeded'
        Internal = [pscustomobject]@{
            name = $Id
            properties = [pscustomobject]@{
                linkedEnvironmentMetadata = if ($InstanceUrl) { [pscustomobject]@{ instanceUrl = $InstanceUrl; instanceState = 'Ready' } } else { $null }
            }
        }
    }
}
function Get-AdminPowerAppEnvironment {
    param($EnvironmentName, $ErrorAction)
    @(
        New-MockPpEnvironment -Name 'Contoso (varsayılan)' -Id 'Default-1111' -Type 'Default' -IsDefault $true -Region 'Europe' -InstanceUrl ''
        New-MockPpEnvironment -Name 'Üretim CRM' -Id 'Prod-2222' -Type 'Production' -IsDefault $false -Region 'Europe' -InstanceUrl 'https://contoso.crm4.dynamics.com'
        New-MockPpEnvironment -Name 'Test Alanı' -Id 'Sandbox-3333' -Type 'Sandbox' -IsDefault $false -Region 'Europe' -InstanceUrl ''
    )
}
function New-MockPpApp {
    param($Name, $AppName, $Env, $AppType, [bool]$Published)
    [pscustomobject]@{
        DisplayName = $Name
        AppName = $AppName
        EnvironmentName = $Env
        Owner = [pscustomobject]@{ DisplayName = 'Ayşe Yılmaz'; Email = 'ayse@contoso.com' }
        CreatedTime = (Get-Date).AddDays(-120)
        LastModifiedTime = (Get-Date).AddDays(-5)
        Internal = [pscustomobject]@{
            properties = [pscustomobject]@{
                displayName = $Name
                appType = $AppType
                lifeCycleId = if ($Published) { 'Published' } else { 'Draft' }
                appVersion = '1.0.0'
                description = 'Örnek uygulama'
                connectionReferences = [pscustomobject]@{
                    shared_office365 = [pscustomobject]@{ displayName = 'Office 365 Outlook' }
                    shared_commondataservice = [pscustomobject]@{ displayName = 'Microsoft Dataverse' }
                }
            }
        }
    }
}
function Get-AdminPowerApp {
    param($EnvironmentName, $ErrorAction)
    Assert-MockItemRead 'Get-AdminPowerApp'
    @(
        New-MockPpApp -Name 'İzin Talep' -AppName 'app-izin' -Env $EnvironmentName -AppType 'ClassicCanvasApp' -Published $true
        New-MockPpApp -Name 'Satış Panosu' -AppName 'app-satis' -Env $EnvironmentName -AppType 'ModelDriven' -Published $false
    )
}
function New-MockPpFlow {
    param($Name, $FlowName, $Env, [bool]$Enabled, $State, [switch]$Detail)
    # Liste yaniti yalnizca kimlik, durum ve tarihleri icerir (Learn: List Flows as Admin V2).
    $creator = if ($Detail) { [pscustomobject]@{ tenantId = 't-1'; objectId = 'obj-mehmet'; userId = 'obj-mehmet'; userType = 'ActiveDirectory' } } else { $null }
    $properties = [ordered]@{ displayName = $Name; state = $State }
    if ($Detail) {
        $properties.creator = $creator
        $properties.definitionSummary = [pscustomobject]@{ triggers = @([pscustomobject]@{ type = 'Recurrence' }) }
        $properties.connectionReferences = @([pscustomobject]@{ connectionName = 'c1'; displayName = 'Office 365 Outlook'; id = '/providers/Microsoft.PowerApps/apis/shared_office365' })
    }
    [pscustomobject]@{
        DisplayName = $Name
        FlowName = $FlowName
        EnvironmentName = $Env
        Enabled = $Enabled
        CreatedTime = (Get-Date).AddDays(-90)
        LastModifiedTime = (Get-Date).AddDays(-2)
        CreatedBy = $creator
        Internal = [pscustomobject]@{ name = $FlowName; properties = [pscustomobject]$properties }
    }
}
function Get-AdminFlow {
    param($EnvironmentName, $FlowName, $ErrorAction)
    if ($FlowName) {
        Assert-MockItemRead 'Get-AdminFlow -FlowName'
        New-MockPpFlow -Name 'Günlük rapor' -FlowName $FlowName -Env $EnvironmentName -Enabled $true -State 'Started' -Detail
        return
    }
    Assert-MockItemRead 'Get-AdminFlow'
    @(
        New-MockPpFlow -Name 'Günlük rapor' -FlowName 'flow-gunluk' -Env $EnvironmentName -Enabled $true -State 'Started'
        New-MockPpFlow -Name 'Eski aktarım' -FlowName 'flow-eski' -Env $EnvironmentName -Enabled $false -State 'Stopped'
    )
}
function Get-AdminPowerAppConnector {
    param($EnvironmentName, $ErrorAction)
    Assert-MockItemRead 'Get-AdminPowerAppConnector'
    @([pscustomobject]@{ Name = 'shared_office365'; DisplayName = 'Office 365 Outlook' })
}
function Get-AdminDlpPolicy {
    [CmdletBinding()]
    param([string]$Filter, [string]$PolicyName, [string]$CreatedBy, $ApiVersion)
    Assert-MockItemRead 'Get-AdminDlpPolicy'
    $api = { param($n) [pscustomobject]@{ id = "/providers/Microsoft.PowerApps/apis/$n"; name = $n; type = 'Microsoft.PowerApps/apis' } }
    $envRef = { param($n) [pscustomobject]@{ id = "/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments/$n"; name = $n; type = 'Microsoft.BusinessAppPlatform/scopes/environments' } }
    $editor = [pscustomobject]@{ id = 'u-admin'; displayName = 'Yönetici'; userPrincipalName = 'admin@contoso.com' }
    @(
        [pscustomobject]@{
            DisplayName = 'Kurumsal DLP'; PolicyName = 'dlp-tenant-1'; Type = 'Microsoft.BusinessAppPlatform/scopes/apiPolicies'
            CreatedTime = (Get-Date).AddDays(-200); CreatedBy = $editor; LastModifiedTime = (Get-Date).AddDays(-20); LastModifiedBy = $editor
            Constraints = [pscustomobject]@{}; BusinessDataGroup = @((& $api 'shared_office365'), (& $api 'shared_sharepointonline'))
            NonBusinessDataGroup = @(& $api 'shared_twitter'); BlockedGroup = $null; FilterType = $null; Environments = $null
        },
        [pscustomobject]@{
            DisplayName = 'Üretim Dışı DLP'; PolicyName = 'dlp-haric-1'; Type = 'Microsoft.BusinessAppPlatform/scopes/apiPolicies'
            CreatedTime = (Get-Date).AddDays(-60); CreatedBy = $editor; LastModifiedTime = (Get-Date).AddDays(-6); LastModifiedBy = $editor
            Constraints = [pscustomobject]@{}; BusinessDataGroup = @(); NonBusinessDataGroup = @(& $api 'shared_sql'); BlockedGroup = @(& $api 'shared_twitter')
            FilterType = 'exclude'; Environments = @(& $envRef 'Prod-2222')
        },
        [pscustomobject]@{
            DisplayName = 'Üretim Ortamı DLP'; PolicyName = 'dlp-env-1'; Type = 'Microsoft.BusinessAppPlatform/scopes/apiPolicies'
            CreatedTime = (Get-Date).AddDays(-90); CreatedBy = $editor; LastModifiedTime = (Get-Date).AddDays(-5); LastModifiedBy = $editor
            Constraints = [pscustomobject]@{}; BusinessDataGroup = @(& $api 'shared_sql'); NonBusinessDataGroup = @(); BlockedGroup = @()
            FilterType = 'include'; Environments = @(& $envRef 'Prod-2222')
        }
    )
}
function Get-AdminPowerAppRoleAssignment {
    param($AppName, $EnvironmentName, $ErrorAction)
    Assert-MockItemRead 'Get-AdminPowerAppRoleAssignment'
    @(
        [pscustomobject]@{ PrincipalDisplayName = 'Ayşe Yılmaz'; PrincipalEmail = 'ayse@contoso.com'; PrincipalObjectId = 'u-1'; PrincipalType = 'User'; RoleType = 'Owner' }
        [pscustomobject]@{ PrincipalDisplayName = 'Satış Ekibi'; PrincipalEmail = $null; PrincipalObjectId = 'g-1'; PrincipalType = 'Group'; RoleType = 'CanView' }
        [pscustomobject]@{ PrincipalDisplayName = $null; PrincipalEmail = $null; PrincipalObjectId = 't-1'; PrincipalType = 'Tenant'; RoleType = 'CanView' }
    )
}

# --- Power BI --------------------------------------------------------------------
function Connect-PowerBIServiceAccount { param($ErrorAction) }
function Disconnect-PowerBIServiceAccount { param($ErrorAction) }
function Get-PowerBIWorkspace {
    param($Scope, [switch]$All, $WorkspaceId, $ErrorAction)
    @(
        [pscustomobject]@{
            Name = 'Kurumsal Raporlar'; Id = 'ws-1'; Type = 'Workspace'; State = 'Active'
            IsOnDedicatedCapacity = $true; CapacityId = 'cap-1'; Description = 'Yönetim raporları'
            Users = @(
                [pscustomobject]@{ UserPrincipalName = 'ayse@contoso.com'; AccessRight = 'Admin' }
                [pscustomobject]@{ UserPrincipalName = 'mehmet@contoso.com'; AccessRight = 'Member' }
            )
        },
        [pscustomobject]@{
            Name = 'Sahipsiz Alan'; Id = 'ws-2'; Type = 'Workspace'; State = 'Active'
            IsOnDedicatedCapacity = $false; CapacityId = $null; Description = ''
            Users = @()
        },
        [pscustomobject]@{
            Name = 'Kişisel Alan'; Id = 'ws-3'; Type = 'PersonalGroup'; State = 'Active'
            IsOnDedicatedCapacity = $false; CapacityId = $null; Description = ''
            Users = @([pscustomobject]@{ UserPrincipalName = 'admin@contoso.com'; AccessRight = 'Admin' })
        }
    )
}
function Get-PowerBIDataset {
    param($Scope, $WorkspaceId, $ErrorAction)
    Assert-MockItemRead 'Get-PowerBIDataset'
    @([pscustomobject]@{ Name = 'Satış Veri Kümesi' }, [pscustomobject]@{ Name = 'Finans Veri Kümesi' })
}
function Get-PowerBIReport {
    param($Scope, $WorkspaceId, $ErrorAction)
    Assert-MockItemRead 'Get-PowerBIReport'
    @([pscustomobject]@{ Name = 'Aylık Satış Raporu' })
}

# --- DLP / Compliance ------------------------------------------------------------
function Get-DlpCompliancePolicy {
    param($Identity, $ErrorAction)
    @(
        [pscustomobject]@{
            Name = 'Müşteri Verisi Koruması'; Enabled = $true; Mode = 'Enable'
            ExchangeLocation = @('All'); SharePointLocation = @('All'); OneDriveLocation = @('All'); TeamsLocation = @()
            Priority = 0; CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'degistiren@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-200); WhenChangedUTC = (Get-Date).AddDays(-20)
            Comment = 'Kredi kartı ve TCKN koruması'; Guid = 'dlp-1'
        },
        [pscustomobject]@{
            Name = 'Test DLP'; Enabled = $false; Mode = 'TestWithNotifications'
            ExchangeLocation = @(); SharePointLocation = @(); OneDriveLocation = @(); TeamsLocation = @('All'); EndpointDlpLocation = @('All')
            Priority = 1; CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-100); WhenChangedUTC = (Get-Date).AddDays(-10)
            Comment = ''; Guid = 'dlp-2'
        }
    )
}
function Get-DlpComplianceRule {
    param($Policy, $Identity, $ErrorAction)
    Assert-MockItemRead 'Get-DlpComplianceRule'
    if ($Policy -eq 'Müşteri Verisi Koruması') {
        return @([pscustomobject]@{
            Name = 'Kredi Kartı Kuralı'
            ContentContainsSensitiveInformation = @(@{ name = 'Kredi Kartı Numarası'; mincount = '1' }, @{ name = 'Türkiye Kimlik Numarası'; mincount = '1' })
            BlockAccess = $true; NotifyUser = 'NotifyUser'; GenerateIncidentReport = 'admin@contoso.com'; GenerateAlert = $true
        })
    }
    return @([pscustomobject]@{ Name = 'Test Kuralı'; ContentContainsSensitiveInformation = @(@{ operator = 'And'; groups = @(@{ operator = 'Or'; name = 'Default'; sensitivetypes = @(@{ name = 'Hassas Bilgi' }) }) }); BlockAccess = $false; NotifyUser = 'NotifyUser'; GenerateIncidentReport = $null; GenerateAlert = $false })
}
# Learn: kullanimdan kaldirildi. M365_MOCK_DLPDETAIL_RETIRED=1 cmdlet'in artik bulunmadigi kiraciyi taklit eder.
if ($env:M365_MOCK_DLPDETAIL_RETIRED -ne '1') {
function Get-DlpDetailReport {
    param($StartDate, $EndDate, $ErrorAction)
    Assert-MockItemRead 'Get-DlpDetailReport'
    @(
        [pscustomobject]@{ DLPPolicy = 'Müşteri Verisi Koruması'; EventType = 'DLPRuleHits'; Date = (Get-Date).AddDays(-1); Actor = 'ayse@contoso.com'; Source = 'EXCH'; Title = 'musteri.xlsx'; Location = 'E-posta'; SensitiveInformationType = 'Kredi Kartı Numarası'; Action = 'BlockAccess'; ObjectId = 'inc-1' },
        [pscustomobject]@{ DLPPolicy = 'Müşteri Verisi Koruması'; EventType = 'DLPRuleHits'; Date = (Get-Date).AddDays(-2); Actor = 'mehmet@contoso.com'; Source = 'SPO'; Title = 'liste.docx'; Location = 'SharePoint'; SensitiveInformationType = 'Türkiye Kimlik Numarası'; Action = 'NotifyUser'; ObjectId = 'inc-2' }
    )
}
}

# --- Retention / eDiscovery / Sensitivity ---------------------------------------
# Learn: -DistributionDetail verilmezse *Location degerleri dogru degildir (mock bos dondurur).
function Get-RetentionCompliancePolicy {
    param($Identity, [switch]$DistributionDetail, $ErrorAction)
    $policies = @(
        [pscustomobject]@{
            Name = 'Kurumsal Saklama'; Enabled = $true; Mode = 'Enforce'
            ExchangeLocation = @('All'); SharePointLocation = @('All'); OneDriveLocation = @('All'); TeamsChannelLocation = @()
            TeamsChatLocation = @(); ModernGroupLocation = @('All'); AdaptiveScopeLocation = @(); CreatedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-400); WhenChangedUTC = (Get-Date).AddDays(-40)
        },
        [pscustomobject]@{
            Name = 'Teams Saklama'; Enabled = $false; Mode = 'TestWithNotifications'
            ExchangeLocation = @(); SharePointLocation = @(); OneDriveLocation = @(); TeamsChannelLocation = @('All')
            TeamsChatLocation = @('All'); ModernGroupLocation = @(); AdaptiveScopeLocation = @(); CreatedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-100); WhenChangedUTC = (Get-Date).AddDays(-10)
        }
    )
    if (-not $DistributionDetail) {
        foreach ($p in $policies) { foreach ($prop in @($p.PSObject.Properties | Where-Object { $_.Name -like '*Location' })) { $prop.Value = @() } }
    }
    $policies
}
function Get-RetentionComplianceRule {
    param($Policy, $Identity, $ErrorAction)
    Assert-MockItemRead 'Get-RetentionComplianceRule'
    @([pscustomobject]@{ Name = 'Saklama Kuralı'; RetentionDuration = '7 yıl'; RetentionComplianceAction = 'Keep' })
}
function Get-ComplianceTag {
    param($ErrorAction)
    Assert-MockItemRead 'Get-ComplianceTag'
    @(
        [pscustomobject]@{ Name = 'Gizli'; RetentionDuration = '5 yıl'; RetentionAction = 'KeepAndDelete'; CreatedBy = 'admin@contoso.com'; WhenCreatedUTC = (Get-Date).AddDays(-200); WhenChangedUTC = (Get-Date).AddDays(-30) },
        [pscustomobject]@{ Name = 'Genel'; RetentionDuration = '1 yıl'; RetentionAction = 'Delete'; CreatedBy = 'admin@contoso.com'; WhenCreatedUTC = (Get-Date).AddDays(-150); WhenChangedUTC = (Get-Date).AddDays(-20) }
    )
}
function Get-ComplianceCase {
    param($Identity, $CaseType = 'eDiscovery', $ErrorAction)
    # Learn: varsayilan CaseType = eDiscovery (Standard)
    if ($CaseType -eq 'AdvancedEdiscovery') {
        return @([pscustomobject]@{ Name = 'Premium-2026-02'; Status = 'Active'; CaseType = 'AdvancedEdiscovery'; CreatedDateTime = (Get-Date).AddDays(-20); ClosedDateTime = $null; CreatedBy = 'admin@contoso.com'; Description = 'Premium dava'; Identity = 'case-3' })
    }
    @(
        [pscustomobject]@{ Name = 'Dava-2026-01'; Status = 'Active'; CaseType = 'eDiscovery'; CreatedDateTime = (Get-Date).AddDays(-60); ClosedDateTime = $null; CreatedBy = 'admin@contoso.com'; Description = 'Sözleşme incelemesi'; Identity = 'case-1' },
        [pscustomobject]@{ Name = 'Dava-2025-09'; Status = 'Closed'; CaseType = 'eDiscovery'; CreatedDateTime = (Get-Date).AddDays(-300); ClosedDateTime = (Get-Date).AddDays(-100); CreatedBy = 'admin@contoso.com'; Description = 'Kapanmış dava'; Identity = 'case-2' }
    )
}
function Get-ComplianceCaseMember {
    param($Case, $ErrorAction)
    Assert-MockItemRead 'Get-ComplianceCaseMember'
    @([pscustomobject]@{ Name = 'admin@contoso.com' }, [pscustomobject]@{ Name = 'avukat@contoso.com' })
}
function Get-ComplianceSearch {
    param($Case, $Identity, $ErrorAction)
    Assert-MockItemRead 'Get-ComplianceSearch'
    @([pscustomobject]@{ Name = 'Arama-1' })
}
function Get-CaseHoldPolicy {
    param($Case, $ErrorAction)
    Assert-MockItemRead 'Get-CaseHoldPolicy'
    @([pscustomobject]@{ Name = 'Bekletme-1' })
}
function Get-Label {
    param($Identity, $ErrorAction)
    @(
        [pscustomobject]@{
            DisplayName = 'Gizli'; Comment = 'Şirket gizli bilgisi'; Guid = 'label-1'; Priority = 0
            Name = 'gizli-adi'; ImmutableId = 'label-1'
            LabelActions = @(
                '{"Type":"encrypt","SubType":null,"Settings":[{"Key":"protectiontype","Value":"template"},{"Key":"disabled","Value":"false"}]}'
                '{"Type":"applycontentmarking","SubType":"header","Settings":[{"Key":"text","Value":"GIZLI"},{"Key":"disabled","Value":"false"}]}'
            )
            ParentId = $null; Tooltip = 'Yalnızca yetkili kişilerle paylaşın'
            CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-250)
        },
        [pscustomobject]@{
            DisplayName = 'Genel'; Comment = 'Genel paylaşım'; Guid = 'label-2'; Priority = 1
            LabelActions = @('{"Type":"encrypt","SubType":null,"Settings":[{"Key":"disabled","Value":"true"}]}')
            ParentId = $null; Tooltip = ''
            CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-240)
        },
        [pscustomobject]@{
            DisplayName = 'Taslak Etiket'; Comment = ''; Guid = 'label-3'; Priority = 2
            LabelActions = @('{"Type":"encrypt","SubType":null,"Settings":[{"Key":"disabled","Value":"true"}]}')
            ParentId = $null; Tooltip = ''
            CreatedBy = 'admin@contoso.com'; LastModifiedBy = 'admin@contoso.com'
            WhenCreatedUTC = (Get-Date).AddDays(-30)
        }
    )
}
function Get-LabelPolicy {
    param($Identity, $ErrorAction)
    Assert-MockItemRead 'Get-LabelPolicy'
    @([pscustomobject]@{ Name = 'Kurumsal Etiket İlkesi'; Labels = @('label-1', 'label-2') })
}

# --- Microsoft Teams -------------------------------------------------------------
function Connect-MicrosoftTeams { param($ErrorAction) }
function Disconnect-MicrosoftTeams { param($ErrorAction) }
function Get-Team {
    param($DisplayName, $User, $Visibility, $Archived, $ErrorAction)
    @(
        [pscustomobject]@{ GroupId = 'team-1'; DisplayName = 'Satış Ekibi'; Description = 'Satış ekibi iş birliği'; Visibility = 'Private'; Archived = $false; MailNickName = 'satis'; Classification = $null },
        [pscustomobject]@{ GroupId = 'team-2'; DisplayName = 'Arşiv Proje'; Description = 'Tamamlanmış proje'; Visibility = 'Private'; Archived = $true; MailNickName = 'arsiv'; Classification = $null },
        [pscustomobject]@{ GroupId = 'team-3'; DisplayName = 'Sahipsiz Ekip'; Description = 'Sahibi ayrılmış'; Visibility = 'Public'; Archived = $false; MailNickName = 'sahipsiz'; Classification = $null }
    )
}
function Get-TeamChannel {
    param($GroupId, $ErrorAction)
    Assert-MockItemRead 'Get-TeamChannel'
    if ($env:M365_MOCK_READ_ERRORS -eq '1' -and $GroupId -ne 'team-1') { throw "Team $GroupId : Forbidden (kanal listesi okunamadi)." }
    if ($GroupId -eq 'team-1') {
        return @(
            [pscustomobject]@{ Id = 'ch-1'; DisplayName = 'Genel'; Description = 'Genel kanal'; MembershipType = 'Standard' },
            [pscustomobject]@{ Id = 'ch-2'; DisplayName = 'Yönetim'; Description = 'Özel yönetim kanalı'; MembershipType = 'Private' }
        )
    }
    return @([pscustomobject]@{ Id = 'ch-3'; DisplayName = 'Genel'; Description = ''; MembershipType = 'Standard' })
}
function Get-TeamChannelUser {
    param($GroupId, $DisplayName, $ErrorAction)
    Assert-MockItemRead 'Get-TeamChannelUser'
    @(
        [pscustomobject]@{ User = 'ayse@contoso.com'; Role = 'Owner' },
        [pscustomobject]@{ User = 'mehmet@contoso.com'; Role = 'Member' }
    )
}
function Get-CsTenantFederationConfiguration {
    param($ErrorAction)
    Assert-MockItemRead 'Get-CsTenantFederationConfiguration'
    [pscustomobject]@{
        AllowFederatedUsers = $true
        AllowedDomains = [pscustomobject]@{ AllowedDomain = @([pscustomobject]@{ Domain = 'partner.com' }, [pscustomobject]@{ Domain = 'example.org' }) }
        BlockedDomains = [pscustomobject]@{ BlockedDomain = @([pscustomobject]@{ Domain = 'blocked.example' }) }
    }
}
function Get-CsTeamsMeetingPolicy {
    param($ErrorAction)
    Assert-MockItemRead 'Get-CsTeamsMeetingPolicy'
    @(
        [pscustomobject]@{ Identity = 'Global'; Description = 'Varsayılan toplantı ilkesi'; AllowAnonymousUsersToJoinMeeting = $false; AutoAdmittedUsers = 'EveryoneInCompany'; AllowCloudRecording = $true; AllowExternalParticipantGiveRequestControl = $false; AllowTranscription = $true },
        [pscustomobject]@{ Identity = 'Tag:Derslik'; Description = 'Derslik toplantıları'; AllowAnonymousUsersToJoinMeeting = $true; AutoAdmittedUsers = 'Everyone'; AllowCloudRecording = $false; AllowExternalParticipantGiveRequestControl = $true; AllowTranscription = $false }
    )
}
function Get-CsTeamsMessagingPolicy {
    param($ErrorAction)
    @(
        [pscustomobject]@{ Identity = 'Global'; Description = 'Varsayılan mesajlaşma'; AllowUserChat = $true; AllowUserEditMessage = $true; AllowUserDeleteMessage = $true; AllowGiphy = $true; AllowMemes = $true },
        [pscustomobject]@{ Identity = 'Tag:Kısıtlı'; Description = 'Kısıtlı sohbet'; AllowUserChat = $true; AllowUserEditMessage = $false; AllowUserDeleteMessage = $false; AllowGiphy = $false; AllowMemes = $false }
    )
}
function Get-CsTeamsCallingPolicy {
    param($ErrorAction)
    @(
        [pscustomobject]@{ Identity = 'Global'; Description = 'Varsayılan arama'; AllowPrivateCalling = $true; AllowVoicemail = 'AlwaysEnabled'; AllowCallGroups = $true; AllowDelegation = $true },
        [pscustomobject]@{ Identity = 'Tag:SadeceToplantı'; Description = 'Arama kapalı'; AllowPrivateCalling = $false; AllowVoicemail = 'Disabled'; AllowCallGroups = $false; AllowDelegation = $false }
    )
}
function Get-TeamsApp {
    param($Id, $ExternalId, $ErrorAction)
    @(
        [pscustomobject]@{ Id = 'app-t1'; DisplayName = 'Kurumsal İntranet'; DistributionMethod = 'organization' },
        [pscustomobject]@{ Id = 'app-t2'; DisplayName = 'Proje Yönetimi'; DistributionMethod = 'global' },
        [pscustomobject]@{ Id = 'app-t3'; DisplayName = 'Deneme Botu'; DistributionMethod = 'sideloaded' }
    )
}
function Get-CsOnlineUser {
    param($Filter, $ErrorAction)
    @(
        [pscustomobject]@{
            UserPrincipalName = 'ayse@contoso.com'; DisplayName = 'Ayşe Yılmaz'; Department = 'Satış'
            EnterpriseVoiceEnabled = $true; LineURI = 'tel:+901234567890'
            TelephoneNumbers = @([pscustomobject]@{ TelephoneNumber = '+901234567890'; AssignmentCategory = 'Primary' })
            OnlineVoiceRoutingPolicy = [pscustomobject]@{ Name = 'TR-Yonlendirme'; Authority = 'Tenant' }; TeamsCallingPolicy = $null; TenantDialPlan = [pscustomobject]@{ Name = 'TR-DialPlan'; Authority = 'Tenant' }
            Identity = '11111111-2222-3333-4444-555555555551'
        },
        [pscustomobject]@{
            UserPrincipalName = 'mehmet@contoso.com'; DisplayName = 'Mehmet Demir'; Department = 'BT'
            EnterpriseVoiceEnabled = $false; LineURI = ''
            TelephoneNumbers = @([pscustomobject]@{ TelephoneNumber = '+902120000000'; AssignmentCategory = 'Private' })
            OnlineVoiceRoutingPolicy = $null; TeamsCallingPolicy = [pscustomobject]@{ Name = 'SadeceToplanti'; Authority = 'Tenant' }; TenantDialPlan = $null
            Identity = '11111111-2222-3333-4444-555555555552'
        },
        [pscustomobject]@{
            UserPrincipalName = 'admin@contoso.com'; DisplayName = 'Admin'; Department = 'BT'
            EnterpriseVoiceEnabled = $false; LineURI = ''
            TelephoneNumbers = @(); OnlineVoiceRoutingPolicy = $null
            TeamsCallingPolicy = $null; TenantDialPlan = $null
            Identity = '11111111-2222-3333-4444-555555555553'
        }
    )
}
function Get-CsTeamsGuestMessagingConfiguration { param($ErrorAction) [pscustomobject]@{ AllowUserChat = $true } }
function Get-CsTeamsGuestCallingConfiguration { param($ErrorAction) [pscustomobject]@{ AllowPrivateCalling = $false } }
function Get-CsTeamsGuestMeetingConfiguration { param($ErrorAction) [pscustomobject]@{ AllowMeetNow = $true } }
function Get-TeamUser {
    param($GroupId, $Role, $ErrorAction)
    Assert-MockItemRead 'Get-TeamUser'
    if ($GroupId -eq 'team-1') {
        return @(
            [pscustomobject]@{ User = 'ayse@contoso.com'; Role = 'Owner'; Name = 'Ayşe Yılmaz' },
            [pscustomobject]@{ User = 'mehmet@contoso.com'; Role = 'Member'; Name = 'Mehmet Demir' },
            [pscustomobject]@{ User = 'zeynep@contoso.com'; Role = 'Member'; Name = 'Zeynep Kaya' },
            [pscustomobject]@{ User = 'guest@example.com'; Role = 'Guest'; Name = 'Guest User' }
        )
    }
    if ($GroupId -eq 'team-2') {
        return @(
            [pscustomobject]@{ User = 'admin@contoso.com'; Role = 'Owner'; Name = 'Admin' },
            [pscustomobject]@{ User = 'ayse@contoso.com'; Role = 'Member'; Name = 'Ayşe Yılmaz' }
        )
    }
    return @(
        [pscustomobject]@{ User = 'mehmet@contoso.com'; Role = 'Member'; Name = 'Mehmet Demir' }
    )
}

# --- Entra uygulama kayitlari ----------------------------------------------------
function New-MockApp {
    param($Name, $AppId, $ObjId, $PasswordCreds = @(), $KeyCreds = @(), $Perms = $null)
    [pscustomobject]@{
        DisplayName = $Name; AppId = $AppId; Id = $ObjId
        CreatedDateTime = (Get-Date).AddDays(-250)
        PasswordCredentials = $PasswordCreds
        KeyCredentials = $KeyCreds
        RequiredResourceAccess = $Perms
        SignInAudience = 'AzureADMyOrg'; PublisherDomain = 'contoso.com'; Notes = ''
    }
}
function Get-MgApplication {
    param([switch]$All, $Filter, $ErrorAction)
    @(
        New-MockApp -Name 'Satış API' -AppId 'appid-1' -ObjId 'obj-1' `
            -PasswordCreds @([pscustomobject]@{ DisplayName = 'secret1'; EndDateTime = (Get-Date).AddDays(10) }) `
            -Perms @([pscustomobject]@{ ResourceAppId = 'graph-id'; ResourceAccess = @([pscustomobject]@{ Id = 'p1'; Type = 'Scope' }, [pscustomobject]@{ Id = 'p2'; Type = 'Role' }) })
        New-MockApp -Name 'Eski Entegrasyon' -AppId 'appid-2' -ObjId 'obj-2' `
            -PasswordCreds @([pscustomobject]@{ DisplayName = 'old'; EndDateTime = (Get-Date).AddDays(-5) })
        New-MockApp -Name 'Muhasebe' -AppId 'appid-3' -ObjId 'obj-3'
    )
}
function Get-MgApplicationOwner {
    param($ApplicationId, $All, $ErrorAction)
    Assert-MockItemRead 'Get-MgApplicationOwner'
    if ($ApplicationId -eq 'obj-1') {
        return @([pscustomobject]@{ Id = 'owner-1'; AdditionalProperties = @{ userPrincipalName = 'ayse@contoso.com'; displayName = 'Ayşe Yılmaz' } })
    }
    if ($ApplicationId -eq 'obj-3') {
        return @(
            [pscustomobject]@{ Id = 'owner-2'; AdditionalProperties = @{ userPrincipalName = 'mehmet@contoso.com'; displayName = 'Mehmet Demir' } },
            [pscustomobject]@{ Id = 'owner-3'; AdditionalProperties = @{ userPrincipalName = 'admin@contoso.com'; displayName = 'Admin' } }
        )
    }
    return @()
}

# --- SharePoint Online -----------------------------------------------------------
function Connect-SPOService { param($Url, $ErrorAction) }
function Disconnect-SPOService { param($ErrorAction) }
function New-MockSpoSite {
    param($Url, $Title, $Owner, $Template, $StorageMB, $QuotaMB, $Sharing, $Modified, $Lock)
    [pscustomobject]@{
        Url = $Url; Title = $Title; Owner = $Owner; Template = $Template
        StorageUsageCurrent = $StorageMB; StorageQuota = $QuotaMB
        SharingCapability = $Sharing; LockState = $Lock; Status = 'Active'
        LastContentModifiedDate = $Modified
    }
}
function Get-SPOSite {
    param($Identity, $Limit, $Filter, $IncludePersonalSite, $ErrorAction)
    $sites = @(
        New-MockSpoSite -Url 'https://contoso.sharepoint.com/sites/satis' -Title 'Satış' -Owner 'ayse@contoso.com' -Template 'STS#3' -StorageMB 5120 -QuotaMB 25600 -Sharing 'ExternalUserAndGuestSharing' -Modified (Get-Date).AddDays(-400) -Lock 'Unlock'
        New-MockSpoSite -Url 'https://contoso.sharepoint.com/sites/ik' -Title 'İnsan Kaynakları' -Owner '' -Template 'STS#3' -StorageMB 1024 -QuotaMB 25600 -Sharing 'ExternalUserSharingOnly' -Modified (Get-Date).AddDays(-200) -Lock 'Unlock'
        New-MockSpoSite -Url 'https://contoso-my.sharepoint.com/personal/ayse_contoso_com' -Title 'OneDrive - Ayşe' -Owner 'ayse@contoso.com' -Template 'SPSPERS#10' -StorageMB 2048 -QuotaMB 1048576 -Sharing 'Disabled' -Modified (Get-Date).AddDays(-5) -Lock 'Unlock'
    )
    if ($env:M365_MOCK_EDGE_CASES -eq '1') {
        $sites += New-MockSpoSite -Url 'https://contoso.sharepoint.com/sites/edge' -Title 'Edge' -Owner 'ayse@contoso.com' -Template 'STS#3' -StorageMB 1 -QuotaMB 25600 -Sharing 'Disabled' -Modified $null -Lock 'Unlock'
        $sites += New-MockSpoSite -Url 'https://contoso-my.sharepoint.com/personal/edge' -Title 'OneDrive - Edge' -Owner 'ayse@contoso.com' -Template 'SPSPERS#10' -StorageMB 1 -QuotaMB 1024 -Sharing 'Disabled' -Modified $null -Lock 'Unlock'
    }
    if ($Filter) {
        Assert-MockFilterSyntax $Filter
        # Learn (Get-SPOSite -Filter): Template yalnizca filtredeki tek ozellikse kullanilabilir.
        if ($Filter -match '\bTemplate\b' -and $Filter -match '\b(Owner|Url|LockState|IsAuthoritative)\b') {
            throw "Template filter can be used only when it is the only property in the filter: $Filter"
        }
        $ownerFilter = ConvertFrom-MockFilterLiteral $Filter 'Owner -eq'
        if ($null -ne $ownerFilter) {
            $sites = @($sites | Where-Object { $_.Owner -eq $ownerFilter })
        }
        elseif ($Filter -match "Template -eq 'SPSPERS#10'") {
            $sites = @($sites | Where-Object { $_.Template -eq 'SPSPERS#10' })
        }
        elseif ($Filter -match "Template -ne 'SPSPERS#10'") {
            $sites = @($sites | Where-Object { $_.Template -ne 'SPSPERS#10' })
        }
    }
    if ($Identity) { return @($sites | Where-Object { $_.Url -eq $Identity }) }
    return $sites
}
# Learn: -PageSize en fazla 50; -Position sifir tabanli indeks. PageSize verilmezse kac kayit
# dondugu belgelenmemis; mock ilk 50'yi dondurur (TA-03 varsayimi).
#   M365_MOCK_PAGING=1: 'satis' sitesinde 120 harici kullanici
function Get-SPOExternalUser {
    param($SiteUrl, $PageSize, $Position, $ErrorAction)
    if ($env:M365_MOCK_READ_ERRORS -eq '1' -and $SiteUrl -eq 'https://contoso.sharepoint.com/sites/ik') { throw 'Access denied. You do not have permission to perform this action.' }
    if ($PageSize -and [int]$PageSize -gt 50) { throw 'PageSize must be less than or equal to 50.' }
    $all = @()
    if ($SiteUrl -eq 'https://contoso.sharepoint.com/sites/satis') {
        $all = @([pscustomobject]@{ Email = 'partner@example.com'; DisplayName = 'Partner Kullanıcı'; InvitedBy = 'ayse@contoso.com'; WhenCreated = (Get-Date).AddDays(-100) })
        if ($env:M365_MOCK_PAGING -eq '1') {
            $all += @(for ($i = 2; $i -le 120; $i++) { [pscustomobject]@{ Email = "misafir$i@example.com"; DisplayName = "Misafir $i"; InvitedBy = 'ayse@contoso.com'; WhenCreated = (Get-Date).AddDays(-$i) } })
        }
    }
    $start = if ($Position) { [int]$Position } else { 0 }
    $size = if ($PageSize) { [int]$PageSize } else { 50 }
    if ($start -ge $all.Count) { return @() }
    return @($all[$start..([Math]::Min($start + $size, $all.Count) - 1)])
}
function Get-SPOHubSite {
    param($Identity, $ErrorAction)
    @(
        [pscustomobject]@{ ID = 'hub-1'; Title = 'Kurumsal Portal'; SiteId = 'site-guid-1'; Description = 'Ana portal'; Permissions = @('Hub Sahipleri') },
        [pscustomobject]@{ ID = 'hub-2'; Title = 'İK Merkezi'; SiteId = 'site-guid-2'; Description = ''; Permissions = @() }
    )
    # M365_MOCK_EDGE_CASES=1: izin listesi null donen hub
    if ($env:M365_MOCK_EDGE_CASES -eq '1') { [pscustomobject]@{ ID = 'hub-3'; Title = 'Null İzinli'; SiteId = 'site-guid-3'; Description = ''; Permissions = $null } }
}

# --- Intune ----------------------------------------------------------------------
function Get-MgDeviceManagementManagedDevice {
    param([switch]$All, $Filter, $Top, $ErrorAction)
    # M365_MOCK_EDGE_CASES=1: parametre kumesinde olmayan isletim sistemi ve hic esitlenmemis cihaz
    if ($env:M365_MOCK_EDGE_CASES -eq '1') {
        [pscustomobject]@{
            Id = 'dev-9'; DeviceName = 'iPad-EDGE'; UserPrincipalName = 'ayse@contoso.com'
            ComplianceState = 'compliant'; OperatingSystem = 'iPadOS'; OsVersion = '17.5'
            Model = 'iPad'; Manufacturer = 'Apple'; SerialNumber = 'SN009'
            LastSyncDateTime = $null; EnrolledDateTime = (Get-Date).AddDays(-3)
            ManagementAgent = 'mdm'; IsEncrypted = $true; IsSupervised = $false; JailBroken = $false
            ManagedDeviceOwnerType = 'company'; DeviceEnrollmentType = 'appleBulkWithUser'
        }
    }
    @(
        [pscustomobject]@{
            Id = 'dev-1'; DeviceName = 'PC-AYSE'; UserPrincipalName = 'ayse@contoso.com'
            ComplianceState = 'compliant'; OperatingSystem = 'Windows'; OsVersion = '10.0.22631'
            Model = 'ThinkPad T14'; Manufacturer = 'Lenovo'; SerialNumber = 'SN001'
            LastSyncDateTime = (Get-Date).AddHours(-2); EnrolledDateTime = (Get-Date).AddDays(-200)
            ManagementAgent = 'mdm'; IsEncrypted = $true; IsSupervised = $false; JailBroken = $null
            ManagedDeviceOwnerType = 'company'; DeviceEnrollmentType = 'windowsAzureADJoin'; PartnerReportedThreatState = 'secured'
        },
        [pscustomobject]@{
            Id = 'dev-2'; DeviceName = 'iPhone-MEHMET'; UserPrincipalName = 'mehmet@contoso.com'
            ComplianceState = 'noncompliant'; OperatingSystem = 'iOS'; OsVersion = '17.5'
            Model = 'iPhone 13'; Manufacturer = 'Apple'; SerialNumber = 'SN002'
            LastSyncDateTime = (Get-Date).AddDays(-65); EnrolledDateTime = (Get-Date).AddDays(-300)
            ManagementAgent = 'mdm'; IsEncrypted = $true; IsSupervised = $true; JailBroken = $false
            ManagedDeviceOwnerType = 'company'; DeviceEnrollmentType = 'appleBulkWithUser'; PartnerReportedThreatState = 'highSeverity'
        },
        [pscustomobject]@{
            Id = 'dev-3'; DeviceName = 'Android-Zeynep'; UserPrincipalName = 'zeynep@contoso.com'
            ComplianceState = 'inGracePeriod'; OperatingSystem = 'Android'; OsVersion = '14'
            Model = 'Pixel 8'; Manufacturer = 'Google'; SerialNumber = 'SN003'
            LastSyncDateTime = (Get-Date).AddDays(-10); EnrolledDateTime = (Get-Date).AddDays(-100)
            ManagementAgent = 'mdm'; IsEncrypted = $true; IsSupervised = $false; JailBroken = $false
        }
    )
}
function Get-MgDeviceManagementDeviceConfiguration {
    param([switch]$All, $Filter, $ErrorAction)
    @(
        [pscustomobject]@{ Id = 'cfg-1'; DisplayName = 'Windows Güvenlik Temeli'; Description = 'Defender ve güncelleme ayarları'; CreatedDateTime = (Get-Date).AddDays(-300); LastModifiedDateTime = (Get-Date).AddDays(-15); Version = 3; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.windows10GeneralConfiguration' } },
        [pscustomobject]@{ Id = 'cfg-2'; DisplayName = 'iOS Kısıtlamaları'; Description = 'Kamera ve AirDrop kısıtları'; CreatedDateTime = (Get-Date).AddDays(-200); LastModifiedDateTime = (Get-Date).AddDays(-40); Version = 2; AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.iosGeneralDeviceConfiguration' } }
    )
}
function Get-MgDeviceManagementDeviceConfigurationAssignment {
    param($DeviceConfigurationId, [switch]$All, $ErrorAction)
    Assert-MockItemRead 'Get-MgDeviceManagementDeviceConfigurationAssignment'
    if ($DeviceConfigurationId -eq 'cfg-1') {
        return @([pscustomobject]@{ Target = [pscustomobject]@{ AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget' } } })
    }
    return @([pscustomobject]@{ Target = [pscustomobject]@{ AdditionalProperties = @{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'grp-mobil' } } })
}
# v1.0 userRegistrationDetails (Learn): devre disi ve gecici silinmis kullanicilar listelenmez
# (mock: Mehmet '2' devre disi, listede yok). systemPreferredAuthenticationMethods degerleri
# push/oath/voiceMobile/... (Learn enum). M365_MOCK_REGDETAILS_FAIL=1 : rapor okunamaz (403).
function Get-MgReportAuthenticationMethodUserRegistrationDetail {
    param([switch]$All, $Filter, $ErrorAction)
    if ($env:M365_MOCK_REGDETAILS_FAIL -eq '1') { throw 'Forbidden: insufficient privileges or license to read user registration details.' }
    @(
        [pscustomobject]@{
            Id = '1'; UserPrincipalName = 'ayse@contoso.com'; UserDisplayName = 'Ayşe Yılmaz'; UserType = 'member'; IsAdmin = $false
            IsSsprRegistered = $true; IsSsprEnabled = $true; IsSsprCapable = $true
            IsMfaRegistered = $true; IsMfaCapable = $true; IsPasswordlessCapable = $true
            MethodsRegistered = @('microsoftAuthenticatorPush', 'mobilePhone')
            IsSystemPreferredAuthenticationMethodEnabled = $true
            SystemPreferredAuthenticationMethods = @('push')
            UserPreferredMethodForSecondaryAuthentication = 'push'
            LastUpdatedDateTime = (Get-Date).AddHours(-2)
        },
        [pscustomobject]@{
            Id = '3'; UserPrincipalName = 'zeynep@contoso.com'; UserDisplayName = 'Zeynep Kaya'; UserType = 'member'; IsAdmin = $false
            IsSsprRegistered = $false; IsSsprEnabled = $true; IsSsprCapable = $false
            IsMfaRegistered = $false; IsMfaCapable = $false; IsPasswordlessCapable = $false
            MethodsRegistered = @('email')
            IsSystemPreferredAuthenticationMethodEnabled = $true
            SystemPreferredAuthenticationMethods = @()
            UserPreferredMethodForSecondaryAuthentication = 'none'
            LastUpdatedDateTime = (Get-Date).AddHours(-2)
        },
        [pscustomobject]@{
            Id = 'g1'; UserPrincipalName = 'partner_example.com#EXT#@contoso.onmicrosoft.com'; UserDisplayName = 'Partner Kullanıcı'; UserType = 'guest'; IsAdmin = $true
            IsSsprRegistered = $false; IsSsprEnabled = $false; IsSsprCapable = $false
            IsMfaRegistered = $true; IsMfaCapable = $true; IsPasswordlessCapable = $false
            MethodsRegistered = @('softwareOneTimePasscode')
            IsSystemPreferredAuthenticationMethodEnabled = $true
            SystemPreferredAuthenticationMethods = @('oath')
            UserPreferredMethodForSecondaryAuthentication = 'oath'
            LastUpdatedDateTime = (Get-Date).AddHours(-30)
        },
        [pscustomobject]@{
            Id = 'adm-1'; UserPrincipalName = 'admin@contoso.com'; UserDisplayName = 'Admin'; UserType = 'member'; IsAdmin = $true
            IsSsprRegistered = $false; IsSsprEnabled = $true; IsSsprCapable = $false
            IsMfaRegistered = $false; IsMfaCapable = $false; IsPasswordlessCapable = $false
            MethodsRegistered = @()
            IsSystemPreferredAuthenticationMethodEnabled = $false
            SystemPreferredAuthenticationMethods = @()
            UserPreferredMethodForSecondaryAuthentication = $null
            LastUpdatedDateTime = (Get-Date).AddHours(-3)
        }
    )
}
function Get-MgDeviceManagementManagedDeviceWindowsProtectionStateDetectedMalwareState {
    param($ManagedDeviceId, [switch]$All, $ErrorAction)
    Assert-MockItemRead 'Get-MgDeviceManagementManagedDeviceWindowsProtectionStateDetectedMalwareState'
    if ($ManagedDeviceId -eq 'dev-1') {
        return @([pscustomobject]@{ ThreatName = 'Trojan:Win32/Örnek'; Severity = 'high'; Status = 'active' })
    }
    return @()
}
function Invoke-MgGraphRequest {
    param($Method, $Uri, $OutputType, $ErrorAction, $Headers)
    function Wrap($items) { [pscustomobject]@{ value = @($items) } }
    # Graph evolvable enum davranisi: sentinel (unknownFutureValue) sonrasi uyeler yalnizca
    # 'Prefer: include-unknown-enum-members' basligiyla adiyla doner (Learn: best-practices-concept).
    $preferUnknownEnums = ($null -ne $Headers) -and ([string]$Headers['Prefer'] -match 'include-unknown-enum-members')

    # v1.0 unifiedRoleAssignment (Learn: List unifiedRoleAssignments). 'principal' yalnizca
    # $expand=principal ile gelir. Buyuk/kucuk harf duyarli eslesme: roleAssignmentScheduleInstances'i yakalamasin.
    #   M365_MOCK_ROLEASSIGN_FAIL=1 : atamalar okunamaz (403)
    if ($Uri -cmatch 'roleManagement/directory/roleAssignments(\?|$)') {
        if ($env:M365_MOCK_ROLEASSIGN_FAIL -eq '1') { throw 'Forbidden: Insufficient privileges to complete the operation.' }
        $expandPrincipal = $Uri -like '*$expand=principal*'
        $ra = @(
            @{ id = 'ra-u1'; principalId = '1'; roleDefinitionId = '62e90394-69f5-4237-9190-012177145e10'; principal = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.user'; id = '1'; displayName = 'Ayşe Yılmaz' } },
            @{ id = 'ra-g1'; principalId = 'g1'; roleDefinitionId = 'f2ef992c-3afb-46b9-b7cf-a126ee74c451'; principal = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.user'; id = 'g1'; displayName = 'Partner Kullanıcı' } },
            @{ id = 'ra-grp'; principalId = 'grp-roleadmins'; roleDefinitionId = 'fe930be7-5e62-47db-91af-98c3a49a38b1'; principal = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.group'; id = 'grp-roleadmins'; displayName = 'Rol Yöneticileri' } },
            @{ id = 'ra-sp'; principalId = 'sp-1'; roleDefinitionId = '62e90394-69f5-4237-9190-012177145e10'; principal = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.servicePrincipal'; id = 'sp-1'; displayName = 'Otomasyon Uygulaması' } }
        )
        return Wrap(@($ra | ForEach-Object {
            $o = [ordered]@{ id = $_.id; principalId = $_.principalId; roleDefinitionId = $_.roleDefinitionId; directoryScopeId = '/' }
            if ($expandPrincipal) { $o['principal'] = $_.principal }
            [pscustomobject]$o
        }))
    }
    # v1.0 group transitiveMembers (Learn): directoryObject koleksiyonu, '@odata.type' ile.
    # Rol atanabilir gruplar baska grup iceremez (Learn); burada yalnizca kullanici uye var.
    #   M365_MOCK_ROLEGROUP_FAIL=1 : grup uyeleri okunamaz
    if ($Uri -like '*groups/grp-roleadmins/transitiveMembers*') {
        if ($env:M365_MOCK_ROLEGROUP_FAIL -eq '1') { throw 'Forbidden: Insufficient privileges to read group members.' }
        return Wrap(@(
            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.user'; id = '3'; displayName = 'Zeynep Kaya'; userPrincipalName = 'zeynep@contoso.com' }
        ))
    }

    if ($Uri -like '*identityGovernance/accessReviews/definitions*') {
        # v1.0 accessReviewScheduleDefinition: List yaniti 'instances' iliskisini icermez;
        # 'description' yok, descriptionForAdmins / descriptionForReviewers var (Learn).
        return Wrap(@(
            [pscustomobject]@{
                id = 'ar-1'; displayName = 'Konuk erişim incelemesi'; status = 'InProgress'
                scope = [pscustomobject]@{ query = '/groups/grp-guest/transitiveMembers'; queryType = 'MicrosoftGraph'; '@odata.type' = '#microsoft.graph.accessReviewQueryScope' }
                reviewers = @([pscustomobject]@{ query = '/users/ayse@contoso.com'; queryType = 'MicrosoftGraph' })
                createdDateTime = (Get-Date).AddDays(-30); lastModifiedDateTime = (Get-Date).AddDays(-2)
                descriptionForAdmins = 'Aylık konuk erişim gözden geçirmesi'; descriptionForReviewers = 'Konukların erişimini onaylayın'
            },
            [pscustomobject]@{
                id = 'ar-2'; displayName = 'Yönetici rolü incelemesi'; status = 'Completed'
                scope = [pscustomobject]@{ query = '/roleManagement/directory/roleAssignmentScheduleInstances'; queryType = 'MicrosoftGraph'; '@odata.type' = '#microsoft.graph.accessReviewQueryScope' }
                reviewers = @([pscustomobject]@{ query = '/users/admin@contoso.com'; queryType = 'MicrosoftGraph' })
                createdDateTime = (Get-Date).AddDays(-90); lastModifiedDateTime = (Get-Date).AddDays(-60)
                descriptionForAdmins = 'Çeyreklik yönetici erişim incelemesi'; descriptionForReviewers = $null
            }
        ))
    }
    if ($Uri -like '*identityGovernance/entitlementManagement/accessPackages*') {
        # v1.0 accessPackage: 'catalogId' yok; 'catalog' iliskisi yalnizca $expand=catalog ile gelir (Learn).
        $expandCatalog = $Uri -like '*$expand=catalog*'
        $pk = @(
            [pscustomobject]@{ id = 'ap-1'; displayName = 'Satış Ekibi Erişim Paketi'; description = 'CRM ve SharePoint erişimi'; createdDateTime = (Get-Date).AddDays(-120); modifiedDateTime = (Get-Date).AddDays(-10); isHidden = $false },
            [pscustomobject]@{ id = 'ap-2'; displayName = 'Danışman Erişimi'; description = 'Sınırlı proje erişimi'; createdDateTime = (Get-Date).AddDays(-60); modifiedDateTime = (Get-Date).AddDays(-5); isHidden = $true }
        )
        if ($expandCatalog) {
            $pk[0] | Add-Member -NotePropertyName catalog -NotePropertyValue ([pscustomobject]@{ id = 'cat-1'; displayName = 'Satış Kataloğu' })
            $pk[1] | Add-Member -NotePropertyName catalog -NotePropertyValue ([pscustomobject]@{ id = 'cat-2'; displayName = 'Dış Danışmanlar' })
        }
        return Wrap($pk)
    }
    if ($Uri -like '*servicePrincipals/*/appRoleAssignments*') {
        return Wrap(@([pscustomobject]@{ id = 'role-1'; appRoleId = 'a1'; resourceId = 'res-1'; principalId = 'sp-2' }))
    }
    if ($Uri -like '*oauth2PermissionGrants*') {
        return Wrap(@(
            [pscustomobject]@{ id = 'grant-1'; clientId = 'sp-2'; consentType = 'AllPrincipals'; scope = 'User.Read Mail.Read'; resourceId = 'res-1' },
            [pscustomobject]@{ id = 'grant-2'; clientId = 'sp-2'; consentType = 'Principal'; scope = 'Calendars.Read'; resourceId = 'res-1' }
        ))
    }
    if ($Uri -like '*servicePrincipals*') {
        return Wrap(@(
            [pscustomobject]@{ id = 'sp-1'; appId = '00000003-0000-0000-c000-000000000000'; displayName = 'Microsoft Graph'; servicePrincipalType = 'Application'; accountEnabled = $true; appOwnerOrganizationId = 'f8cdef31-a31e-4b4a-93e4-5f571e91255a' },
            [pscustomobject]@{ id = 'sp-2'; appId = 'appid-1'; displayName = 'Satış API'; servicePrincipalType = 'Application'; accountEnabled = $true; appOwnerOrganizationId = '11111111-2222-3333-4444-555555555555' },
            [pscustomobject]@{ id = 'sp-3'; appId = 'appid-2'; displayName = 'Eski Entegrasyon'; servicePrincipalType = 'Application'; accountEnabled = $false; appOwnerOrganizationId = '11111111-2222-3333-4444-555555555555' },
            [pscustomobject]@{ id = 'sp-4'; appId = 'appid-3'; displayName = 'Harici CRM Bağlayıcısı'; servicePrincipalType = 'Application'; accountEnabled = $true; appOwnerOrganizationId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' },
            [pscustomobject]@{ id = 'sp-5'; appId = 'appid-4'; displayName = 'vm-otomasyon (yönetilen kimlik)'; servicePrincipalType = 'ManagedIdentity'; accountEnabled = $true; appOwnerOrganizationId = $null }
        ))
    }
    if ($Uri -like '*security/secureScores*') {
        return Wrap(@([pscustomobject]@{
            currentScore = 85; maxScore = 120
            activeUserCount = 15; licensedUserCount = 18
            createdDateTime = (Get-Date).AddHours(-3)
            controlScores = @(
                [pscustomobject]@{ controlName = 'Çok faktörlü kimlik doğrulama'; controlCategory = 'Identity'; score = 10; maxScore = 10; description = 'Tüm kullanıcılar için MFA' },
                [pscustomobject]@{ controlName = 'Yönetici rolleri'; controlCategory = 'Identity'; score = 4; maxScore = 8; description = 'Yönetici rolü sayısını azaltın' },
                [pscustomobject]@{ controlName = 'Denetim günlüğü'; controlCategory = 'Data'; score = 6; maxScore = 10; description = 'Denetimi etkinleştirin' }
            )
        }))
    }
    if ($Uri -like '*security/complianceScore*') {
        return [pscustomobject]@{
            currentScore = 72; maxScore = 100
            activeRecommendations = 15; achievedRecommendations = 40
            notAssessedRecommendations = 5; ignoredRecommendations = 1
            lastModifiedDateTime = (Get-Date).AddHours(-6)
        }
    }
    if ($Uri -like '*getOffice365ActiveUserDetail*') {
        return "Report Date,User Principal Name,Display Name,Has Exchange License,Has OneDrive License,Has SharePoint License,Has Teams License,Exchange Send Count,Teams Chat Message Count,Teams Meeting Count,Last Activity Date`n2026-12-07,ayse@contoso.com,Ayşe Yılmaz,Yes,Yes,Yes,Yes,120,300,20,2026-12-07`n2026-12-07,mehmet@contoso.com,Mehmet Demir,Yes,No,No,Yes,50,100,10,2026-12-06"
    }
    if ($Uri -like '*getOffice365ServicesUserCounts*') {
        return "Report Date,Exchange Active,OneDrive Active,SharePoint Active,Teams Active,Yammer Active,Office 365 Active`n2026-12-07,10,8,9,11,2,15`n2026-12-06,9,7,8,10,2,14`n2026-12-05,8,7,7,9,2,13"
    }
    if ($Uri -like '*getOneDriveUsageStorage*') {
        return "Report Date,Site Type,Storage Used (Byte),Report Period,Report Refresh Date`n2026-12-07,OneDrive,107374182400,D30,2026-12-08"
    }

    if ($Uri -like '*iosManagedAppProtections/*/assignments*') {
        return Wrap(@([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'grp-mobil' } }))
    }
    if ($Uri -like '*androidManagedAppProtections/*/assignments*') {
        return Wrap(@([pscustomobject]@{ target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allDevicesAssignmentTarget'; groupId = $null } }))
    }
    if ($Uri -like '*v1.0/deviceAppManagement/windowsManagedAppProtections*') {
        throw "Resource not found for the segment 'windowsManagedAppProtections'."   # yalnizca beta'da (Learn)
    }
    if ($Uri -like '*iosManagedAppProtections*') {
        return Wrap(@(
            [pscustomobject]@{
                id = 'ios-1'; displayName = 'iOS Kurumsal MAM'; createdDateTime = (Get-Date).AddDays(-200)
                lastModifiedDateTime = (Get-Date).AddDays(-30); dataBackupBlocked = $true
                deviceComplianceRequired = $true; pinRequired = $true
                managedBrowserToOpenLinksRequired = $false; saveAsBlocked = $true
            }
        ))
    }
    if ($Uri -like '*androidManagedAppProtections*') {
        return Wrap(@(
            [pscustomobject]@{
                id = 'and-1'; displayName = 'Android Kurumsal MAM'; createdDateTime = (Get-Date).AddDays(-180)
                lastModifiedDateTime = (Get-Date).AddDays(-20); dataBackupBlocked = $false
                deviceComplianceRequired = $true; pinRequired = $true
                managedBrowserToOpenLinksRequired = $true; saveAsBlocked = $true
            }
        ))
    }
    if ($Uri -like '*serviceAnnouncement/issues*') {
        return Wrap(@(
            [pscustomobject]@{
                id = 'svc-1'; title = 'Exchange Online posta akışı gecikmesi'; classification = 'Incident'
                status = 'serviceDegradation'; service = 'Exchange Online'; feature = 'Mail flow'
                startDateTime = (Get-Date).AddDays(-3).ToString('o'); endDateTime = $null
                lastModifiedDateTime = (Get-Date).AddHours(-5).ToString('o')
                isResolved = $false; impactDescription = 'Bazı kullanıcılar e-posta tesliminde gecikme yaşayabilir.'; origin = 'Microsoft'
            },
            [pscustomobject]@{
                id = 'svc-2'; title = 'Eski Teams olayı'; classification = 'Incident'
                status = 'serviceRestored'; service = 'Microsoft Teams'; feature = 'Messaging'
                startDateTime = (Get-Date).AddDays(-40).ToString('o'); endDateTime = (Get-Date).AddDays(-39).ToString('o')
                lastModifiedDateTime = (Get-Date).AddDays(-39).ToString('o')
                impactDescription = 'Sohbet iletileri gecikti.'; origin = 'Microsoft'
            },
            [pscustomobject]@{
                id = 'svc-3'; title = 'Planlı bakım bildirimi'; classification = 'Advisory'; isResolved = $true
                status = 'postIncidentReviewPublished'; service = 'SharePoint Online'; feature = 'Site collections'
                startDateTime = (Get-Date).AddDays(-5).ToString('o'); endDateTime = (Get-Date).AddDays(-4).ToString('o')
                lastModifiedDateTime = (Get-Date).AddDays(-4).ToString('o')
                impactDescription = 'Bakım sırasında kısa kesintiler olabilir.'; origin = 'Microsoft'
            }
        ))
    }
    if ($Uri -like '*security/alerts_v2*') {
        # v1.0 enum degerleri (Learn: enums-security serviceSource/alertStatus, security-detectionsource).
        # serviceSource'ta Insider Risk uyesi yok; IRM uyarilarinin serviceSource degeri belgelenmemis,
        # mock 'unknown' kullanir (dogrulanamadi). detectionSource 'microsoftInsiderRiskManagement'
        # sentinel sonrasidir: Prefer basligi yoksa 'unknownFutureValue' doner.
        $alerts = @(
            [pscustomobject]@{
                id = 'alert-1'; title = 'Riskli insider davranışı'; severity = 'high'; status = 'new'
                category = 'Exfiltration'; categories = @('Exfiltration'); serviceSource = 'unknown'
                detectionSource = 'microsoftInsiderRiskManagement'; createdDateTime = (Get-Date).AddDays(-2).ToString('o')
                lastUpdateDateTime = (Get-Date).AddHours(-5).ToString('o'); description = 'Kullanıcı hassas dosyaları dışa aktardı.'
            },
            [pscustomobject]@{
                id = 'alert-2'; title = 'Riskli bulut uygulaması kullanımı'; severity = 'medium'; status = 'inProgress'
                category = 'InitialAccess'; categories = @('InitialAccess'); serviceSource = 'microsoftDefenderForCloudApps'
                detectionSource = 'cloudAppSecurity'; createdDateTime = (Get-Date).AddDays(-5).ToString('o')
                lastUpdateDateTime = (Get-Date).AddDays(-4).ToString('o'); description = 'Onaysız bir SaaS uygulamasına veri yüklendi.'
            },
            [pscustomobject]@{
                id = 'alert-3'; title = 'Çözümlenmiş eski insider uyarısı'; severity = 'low'; status = 'resolved'
                category = 'Exfiltration'; categories = @('Exfiltration'); serviceSource = 'unknown'
                detectionSource = 'microsoftInsiderRiskManagement'; createdDateTime = (Get-Date).AddDays(-20).ToString('o')
                lastUpdateDateTime = (Get-Date).AddDays(-19).ToString('o'); description = 'Yanlış pozitif olarak kapatıldı.'
            },
            [pscustomobject]@{
                id = 'alert-4'; title = 'DLP ilke eşleşmesi'; severity = 'medium'; status = 'new'
                category = 'Exfiltration'; categories = @('Exfiltration'); serviceSource = 'dataLossPrevention'
                detectionSource = 'microsoftDataLossPrevention'; createdDateTime = (Get-Date).AddDays(-1).ToString('o')
                lastUpdateDateTime = (Get-Date).AddHours(-2).ToString('o'); description = 'Kredi kartı numarası içeren e-posta dışarı gönderildi.'
            },
            [pscustomobject]@{
                id = 'alert-5'; title = 'Defender for Endpoint: şüpheli işlem'; severity = 'high'; status = 'new'
                category = 'Execution'; categories = @('Execution'); serviceSource = 'microsoftDefenderForEndpoint'
                detectionSource = 'antivirus'; createdDateTime = (Get-Date).AddDays(-3).ToString('o')
                lastUpdateDateTime = (Get-Date).AddDays(-3).ToString('o'); description = 'Gizli dosya çalıştırıldı.'
            }
        )
        if (-not $preferUnknownEnums) {
            $afterSentinel = @('microsoftInsiderRiskManagement','microsoftSentinel','microsoftThreatIntelligence','microsoftDefenderForCloud')
            foreach ($a in $alerts) { if ($afterSentinel -contains $a.detectionSource) { $a.detectionSource = 'unknownFutureValue' } }
        }
        if ($Uri -match "serviceSource eq '([^']+)'") {
            $src = $Matches[1]
            $alerts = @($alerts | Where-Object { $_.serviceSource -eq $src })
        }
        return Wrap($alerts)
    }
    if ($Uri -like '*roleManagement/directory/roleDefinitions*') {
        return Wrap(@(
            [pscustomobject]@{ id = 'role-ga'; displayName = 'Global Administrator'; isBuiltIn = $true },
            [pscustomobject]@{ id = 'role-ex'; displayName = 'Exchange Administrator'; isBuiltIn = $true },
            [pscustomobject]@{ id = 'role-ur'; displayName = 'User Administrator'; isBuiltIn = $true }
        ))
    }
    if ($Uri -like '*roleManagement/directory/roleAssignmentScheduleInstances*') {
        # v1.0 unifiedRoleAssignmentScheduleInstance: 'status' yok; 'assignmentType' (Assigned/Activated) var;
        # 'principal' yalnizca $expand=principal ile gelir (Learn).
        $expandPrincipal = $Uri -like '*$expand=principal*'
        $items = @(
            [pscustomobject]@{
                id = 'ras-1'; principalId = 'u-admin'; roleDefinitionId = 'role-ga'; memberType = 'Direct'; assignmentType = 'Assigned'
                startDateTime = $null; endDateTime = $null; directoryScopeId = '/'; appScopeId = $null
                roleAssignmentOriginId = 'ras-1'; roleAssignmentScheduleId = 'ras-1'
            },
            [pscustomobject]@{
                id = 'ras-2'; principalId = 'u-ayse'; roleDefinitionId = 'role-ex'; memberType = 'Direct'; assignmentType = 'Activated'
                startDateTime = (Get-Date).AddHours(-2).ToString('o'); endDateTime = (Get-Date).AddHours(6).ToString('o'); directoryScopeId = '/'; appScopeId = $null
                roleAssignmentOriginId = 'res-2'; roleAssignmentScheduleId = 'ras-2'
            }
        )
        if ($expandPrincipal) {
            $items[0] | Add-Member -NotePropertyName principal -NotePropertyValue ([pscustomobject]@{ '@odata.type' = '#microsoft.graph.user'; id = 'u-admin'; displayName = 'Admin'; userPrincipalName = 'admin@contoso.com' })
            $items[1] | Add-Member -NotePropertyName principal -NotePropertyValue ([pscustomobject]@{ '@odata.type' = '#microsoft.graph.user'; id = 'u-ayse'; displayName = 'Ayşe Yılmaz'; userPrincipalName = 'ayse@contoso.com' })
        }
        return Wrap($items)
    }
    if ($Uri -like '*roleManagement/directory/roleEligibilityScheduleInstances*') {
        # v1.0 unifiedRoleEligibilityScheduleInstance: 'status' ve 'assignmentType' yok (Learn).
        $expandPrincipal = $Uri -like '*$expand=principal*'
        $items = @(
            [pscustomobject]@{
                id = 'res-1'; principalId = 'grp-helpdesk'; roleDefinitionId = 'role-ur'; memberType = 'Direct'
                startDateTime = (Get-Date).AddDays(-60).ToString('o'); endDateTime = (Get-Date).AddDays(90).ToString('o'); directoryScopeId = '/'; appScopeId = $null
                roleEligibilityScheduleId = 'res-1'
            }
        )
        if ($expandPrincipal) {
            $items[0] | Add-Member -NotePropertyName principal -NotePropertyValue ([pscustomobject]@{ '@odata.type' = '#microsoft.graph.group'; id = 'grp-helpdesk'; displayName = 'Yardım Masası' })
        }
        return Wrap($items)
    }
    if ($Uri -like '*solutions/backupRestore/protectionPolicies*') {
        # v1.0 List protectionPolicyBase: tum is yukleri tek koleksiyonda, @odata.type ile ayrilir;
        # saklama 'retentionSettings' (interval + period) koleksiyonudur (Learn).
        return Wrap(@(
            [pscustomobject]@{
                '@odata.type' = '#microsoft.graph.exchangeProtectionPolicy'; id = 'bp-ex-1'; displayName = 'Exchange Kritik Posta Kutuları'; status = 'active'
                retentionSettings = @([pscustomobject]@{ interval = 'R/PT10M'; period = 'P2W' }, [pscustomobject]@{ interval = 'R/P1W'; period = 'P1Y' })
                createdDateTime = (Get-Date).AddDays(-120).ToString('o'); lastModifiedDateTime = (Get-Date).AddDays(-20).ToString('o')
                createdBy = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' } }
                lastModifiedBy = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' } }
            },
            [pscustomobject]@{
                '@odata.type' = '#microsoft.graph.sharePointProtectionPolicy'; id = 'bp-sp-1'; displayName = 'SharePoint Kurumsal Siteler'; status = 'activeWithErrors'
                retentionSettings = @([pscustomobject]@{ interval = 'R/PT10M'; period = 'P2W' }, [pscustomobject]@{ interval = 'R/P1W'; period = 'P1Y' })
                createdDateTime = (Get-Date).AddDays(-90).ToString('o'); lastModifiedDateTime = (Get-Date).AddDays(-10).ToString('o')
                createdBy = [pscustomobject]@{ application = [pscustomobject]@{ id = 'app-mer'; displayName = 'Microsoft Enhanced Restore' }; user = $null }
                lastModifiedBy = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' } }
            },
            [pscustomobject]@{
                '@odata.type' = '#microsoft.graph.oneDriveForBusinessProtectionPolicy'; id = 'bp-od-1'; displayName = 'OneDrive Yöneticiler'; status = 'inactive'
                retentionSettings = @([pscustomobject]@{ interval = 'R/P1W'; period = 'P90D' })
                createdDateTime = (Get-Date).AddDays(-30).ToString('o'); lastModifiedDateTime = (Get-Date).AddDays(-30).ToString('o')
                createdBy = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' } }
                lastModifiedBy = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' } }
            }
        ))
    }
    if ($Uri -like '*security/attackSimulation/simulations*') {
        # v1.0 simulation: attackType social/cloud/endpoint; createdBy bir emailIdentity (displayName/email/id);
        # status 'canceled'; attackTechnique 'oAuthConsentGrant' sentinel sonrasi (Prefer basligi) (Learn).
        $sims = @(
            [pscustomobject]@{
                id = 'sim-1'; displayName = 'Kimlik Avı Farkındalığı - Q4'; status = 'succeeded'; attackType = 'social'
                attackTechnique = 'credentialHarvesting'; launchDateTime = (Get-Date).AddDays(-30).ToString('o')
                completionDateTime = (Get-Date).AddDays(-25).ToString('o'); createdDateTime = (Get-Date).AddDays(-35).ToString('o')
                lastModifiedDateTime = (Get-Date).AddDays(-25).ToString('o'); isAutomated = $false
                createdBy = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; email = 'admin@contoso.com' }
            },
            [pscustomobject]@{
                id = 'sim-2'; displayName = 'Ekim Otomatik Simülasyonu'; status = 'running'; attackType = 'social'
                attackTechnique = 'linkToMalwareFile'; launchDateTime = (Get-Date).AddDays(-1).ToString('o')
                completionDateTime = $null; createdDateTime = (Get-Date).AddDays(-3).ToString('o')
                lastModifiedDateTime = (Get-Date).AddHours(-6).ToString('o'); isAutomated = $true
                createdBy = [pscustomobject]@{ id = 'u-sec'; displayName = 'Güvenlik Ekibi'; email = 'guvenlik@contoso.com' }
            },
            [pscustomobject]@{
                id = 'sim-3'; displayName = 'OAuth Onay Denemesi'; status = 'canceled'; attackType = 'social'
                attackTechnique = 'oAuthConsentGrant'; launchDateTime = $null
                completionDateTime = $null; createdDateTime = (Get-Date).AddDays(-8).ToString('o')
                lastModifiedDateTime = (Get-Date).AddDays(-7).ToString('o'); isAutomated = $false
                createdBy = [pscustomobject]@{ id = 'u-admin'; displayName = $null; email = 'admin@contoso.com' }
            }
        )
        if (-not $preferUnknownEnums) {
            foreach ($s in $sims) { if ($s.attackTechnique -eq 'oAuthConsentGrant') { $s.attackTechnique = 'unknownFutureValue' } }
        }
        return Wrap($sims)
    }
    if ($Uri -like '*communications/callRecords/*/participants_v2*') {
        # v1.0 List participants_v2: kayit basina ayri cagri (Learn: callrecords-callrecord-list-participants_v2).
        # M365_MOCK_CALL_PARTICIPANTS_FAIL=1: call-2 icin okuma hatasi (403 benzeri).
        $callId = if ($Uri -match 'callRecords/([^/]+)/participants_v2') { $Matches[1] } else { '' }
        if ($env:M365_MOCK_CALL_PARTICIPANTS_FAIL -eq '1' -and $callId -eq 'call-2') {
            throw "Mock: participants_v2 okunamadi ($callId): Forbidden"
        }
        function NewParticipant($kind, $id, $name) {
            $ident = [pscustomobject]@{ user = $null; guest = $null; phone = $null; acsUser = $null; spoolUser = $null; applicationInstance = $null; application = $null; device = $null; encrypted = $null; onPremises = $null; acsApplicationInstance = $null; spoolApplicationInstance = $null }
            $ident.$kind = [pscustomobject]@{ id = $id; displayName = $name; tenantId = $(if ($kind -eq 'user') { 'tenant-contoso' } else { $null }) }
            [pscustomobject]@{ id = $id; identity = $ident }
        }
        switch ($callId) {
            'call-1' { return Wrap(@(
                (NewParticipant 'user' 'u-ayse' 'Ayşe Yılmaz'),
                (NewParticipant 'user' 'u-mehmet' 'Mehmet Demir'),
                (NewParticipant 'guest' 'g-danisman' 'Partner Danışman')
            )) }
            'call-2' { return Wrap(@(
                (NewParticipant 'user' 'u-admin' 'Admin'),
                (NewParticipant 'user' 'u-mehmet' 'Mehmet Demir')
            )) }
            default { return Wrap(@()) }
        }
    }
    if ($Uri -like '*communications/callRecords*') {
        # v1.0 callRecord: 'organizer' ve 'participants' 30 Haziran 2026'dan beri veri dondurmuyor (Learn: deprecated);
        # organizer_v2 varsayilan olarak genisletilir; participants_v2 listede yer almaz.
        return Wrap(@(
            [pscustomobject]@{
                id = 'call-1'; version = 2; type = 'groupCall'; modalities = @('audio','video')
                startDateTime = (Get-Date).AddHours(-6).ToString('o'); endDateTime = (Get-Date).AddHours(-5).ToString('o')
                lastModifiedDateTime = (Get-Date).AddHours(-5).ToString('o')
                organizer = $null
                participants = @()
                organizer_v2 = [pscustomobject]@{ id = 'u-ayse'; identity = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-ayse'; displayName = 'Ayşe Yılmaz'; tenantId = 'tenant-contoso' } } }
                joinWebUrl = 'https://teams.microsoft.com/l/meetup-join/19%3ameeting_ornek'
            },
            [pscustomobject]@{
                id = 'call-2'; version = 2; type = 'peerToPeer'; modalities = @('audio')
                startDateTime = (Get-Date).AddDays(-1).ToString('o'); endDateTime = (Get-Date).AddDays(-1).AddMinutes(20).ToString('o')
                lastModifiedDateTime = (Get-Date).AddDays(-1).AddMinutes(20).ToString('o')
                organizer = $null
                participants = @()
                organizer_v2 = [pscustomobject]@{ id = 'u-admin'; identity = [pscustomobject]@{ user = [pscustomobject]@{ id = 'u-admin'; displayName = 'Admin'; tenantId = 'tenant-contoso' } } }
                joinWebUrl = $null
            }
        ))
    }
    if ($Uri -like '*mobileApps/*/assignments*') {
        Assert-MockItemRead 'mobileApps/assignments'
        if ($Uri -like '*app-3*') { return Wrap(@()) }
        return Wrap(@([pscustomobject]@{ id = 'as-1'; intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' } }))
    }
    if ($Uri -like '*mobileApps*') {
        return Wrap(@(
            [pscustomobject]@{ id = 'app-1'; displayName = 'Kurumsal VPN'; publisher = 'Contoso'; createdDateTime = (Get-Date).AddDays(-150); lastModifiedDateTime = (Get-Date).AddDays(-5); '@odata.type' = '#microsoft.graph.win32LobApp' },
            [pscustomobject]@{ id = 'app-2'; displayName = 'Teams'; publisher = 'Microsoft'; createdDateTime = (Get-Date).AddDays(-300); lastModifiedDateTime = (Get-Date).AddDays(-60); '@odata.type' = '#microsoft.graph.iosStoreApp' },
            [pscustomobject]@{ id = 'app-3'; displayName = 'Eski CRM'; publisher = 'Contoso'; createdDateTime = (Get-Date).AddDays(-500); lastModifiedDateTime = (Get-Date).AddDays(-400); '@odata.type' = '#microsoft.graph.androidStoreApp' }
        ))
    }
    return Wrap(@())
}
