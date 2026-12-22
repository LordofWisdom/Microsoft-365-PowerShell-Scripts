function Get-M365ExternalCollaboration {
    <#
    .SYNOPSIS
        B2B isbirligi, kiracilar arasi erisim ve konuk hesap ayarlarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "Policy.Read.All", "User.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: GuestUserCount, ActiveGuestCount, GuestReadFailed.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeGuestUsers,
        [switch]$ShowCrossTenantAccess,
        [switch]$DetailedOutput
    )
    Clear-M365ReadError
    # Initialize results
    $rows = New-Object System.Collections.Generic.List[object]
    $guestUserCount = 0
    $activeGuestCount = 0

    # Retrieve B2B authorization policy
    Write-Host "Retrieving Azure AD B2B collaboration policies..." -ForegroundColor Cyan

    try {
        $authPolicy = Get-MgPolicyAuthorizationPolicy -ErrorAction Stop

        if ($authPolicy) {
            Write-Host "Retrieved B2B authorization policy.`n" -ForegroundColor Green

            # Parse guest user role permissions
            $guestUserRole = $authPolicy.GuestUserRoleId
            # Learn: users-restrict-guest-permissions (10dae51f = varsayilan sinirli erisim, 2af84b1e = en kisitli)
            $guestUserRoleName = switch ($guestUserRole) {
                "10dae51f-b6af-4016-8d66-8c2a99b929b3" { "Guest User Access (Limited, default)" }
                "2af84b1e-32c8-42b7-82bc-daa82404023b" { "Restricted Guest User Access (Most Restrictive)" }
                "a0b1b346-4d3e-4e8b-98f8-753987be4970" { "Guest User Access (Same as Member Users)" }
                default { "Custom Role" }
            }

            # Parse external collaboration settings
            $allowInvites = $authPolicy.AllowInvitesFrom
            $allowedToInviteGuests = $authPolicy.AllowedToSignUpEmailBasedSubscriptions

            # Create policy summary object
            $obj = [PSCustomObject]@{
                Category = "B2B Authorization Policy"
                Setting = "Guest User Role"
                Value = $guestUserRoleName
                Description = "Defines what guest users can see and do"
                Enabled = "N/A"
                Details = $guestUserRole
            }
            $rows.Add($obj)

            $obj = [PSCustomObject]@{
                Category = "B2B Authorization Policy"
                Setting = "Who Can Invite Guests"
                Value = $allowInvites
                Description = "Controls who can invite external users"
                Enabled = "N/A"
                Details = "AllowInvitesFrom property"
            }
            $rows.Add($obj)

            $obj = [PSCustomObject]@{
                Category = "B2B Authorization Policy"
                Setting = "Email Subscriptions"
                Value = $allowedToInviteGuests
                Description = "Allow email-based subscriptions"
                Enabled = "N/A"
                Details = "Email subscription setting"
            }
            $rows.Add($obj)
        }
    }
    catch {
        Add-M365ReadError -Source 'B2B yetkilendirme ilkesi (authorizationPolicy)' -Message $_.Exception.Message
    }

    # External identities policy (dis kullanicilarin kiracidan ayrilmasi)
    # Faz 5.2b: externalIdentitiesPolicy yalnizca Graph beta'da var (Learn; SDK'da yalnizca
    # Get-MgBetaPolicyExternalIdentityPolicy). Eski kod SDK'da olmayan bir cmdlet cagiriyordu.
    # Beta yalnizca 55'te serbest (D-018); ayar okunmaz, raporda "okunamadi" olarak gorunur.
    Write-Host "External identities policy (leave settings) is beta-only in Microsoft Graph; not read." -ForegroundColor Yellow
    $rows.Add([PSCustomObject]@{
        Category = "External Identities Policy"
        Setting = "Dış kullanıcıların kiracıdan ayrılması"
        Value = "Okunamadı (yalnızca Graph beta)"
        Description = "Dış kullanıcıların kiracıdan kendi kendine ayrılıp ayrılamayacağı"
        Enabled = "Bilinmiyor"
        Details = "Entra yönetim merkezi > Dış Kimlikler > Dış işbirliği ayarları bölümünden denetleyin"
    })

    # Retrieve cross-tenant access settings
    if ($ShowCrossTenantAccess) {
        Write-Host "Retrieving cross-tenant access settings..." -ForegroundColor Cyan

        try {
            $crossTenantAccess = Invoke-M365Read -Source 'Kiracılar arası erişim varsayılan ilkesi' -ScriptBlock { Get-MgPolicyCrossTenantAccessPolicyDefault }

            if ($crossTenantAccess) {
                # Inbound settings
                $inboundAllowed = $false
                if ($crossTenantAccess.InboundTrust) {
                    $inboundAllowed = $crossTenantAccess.InboundTrust.IsCompliantDeviceAccepted
                }
                $obj = [PSCustomObject]@{
                    Category = "Cross-Tenant Access"
                    Setting = "Inbound - Accept Compliant Devices"
                    Value = $inboundAllowed
                    Description = "Accept compliant devices from other tenants"
                    Enabled = $inboundAllowed
                    Details = "Inbound trust configuration"
                }
                $rows.Add($obj)

                # Outbound settings
                $outboundAllowed = $null
                if ($crossTenantAccess.B2BCollaborationOutbound -and $crossTenantAccess.B2BCollaborationOutbound.Applications) {
                    $outboundAllowed = $crossTenantAccess.B2BCollaborationOutbound.Applications.AccessType
                }
                $obj = [PSCustomObject]@{
                    Category = "Cross-Tenant Access"
                    Setting = "Outbound Collaboration"
                    Value = $outboundAllowed
                    Description = "Outbound B2B collaboration access type"
                    Enabled = "N/A"
                    Details = "Outbound B2B settings"
                }
                $rows.Add($obj)
            }
        }
        catch {
            Add-M365ReadError -Source 'Kiracılar arası erişim varsayılan ilkesi' -Message $_.Exception.Message
        }
    }

    # Get guest users if requested
    $guestReadFailed = $false
    if ($IncludeGuestUsers) {
        Write-Host "Retrieving guest user accounts..." -ForegroundColor Cyan

        try {
            # Graph $select verilmezse yalnizca temel alanlari dondurur (Learn: user-list); AccountEnabled,
            # CreatedDateTime ve ExternalUserState acikca istenir. SignInActivity ek izin (AuditLog.Read.All)
            # ve P1 ister; istenmez, yerine 13 raporuna yonlendirilir.
            $guestUsers = Get-MgUser -Filter "userType eq 'Guest'" -All -Property Id, DisplayName, UserPrincipalName, AccountEnabled, CreatedDateTime, ExternalUserState -ErrorAction Stop
            $guestUserCount = @($guestUsers).Count
            $activeGuestCount = @($guestUsers | Where-Object { $_.AccountEnabled -eq $true }).Count

            Write-Host "Found $guestUserCount guest user(s).`n" -ForegroundColor Green

            if ($DetailedOutput) {
                $progressCounter = 0

                foreach ($guest in $guestUsers) {
                    $progressCounter++
                    Write-Progress -Activity "Processing Guest Users" -Status "Guest $progressCounter of $guestUserCount" -PercentComplete (($progressCounter / $guestUserCount) * 100)

                    $obj = [PSCustomObject]@{
                        Category = "Guest User"
                        Setting = $guest.DisplayName
                        Value = $guest.UserPrincipalName
                        Description = "External guest user account"
                        Enabled = $guest.AccountEnabled
                        Details = "Son oturum bilgisi bu raporda okunmaz; 13 numaralı raporu kullanın"
                        CreatedDateTime = Get-M365PropValue $guest 'CreatedDateTime'
                        ExternalUserState = Get-M365PropValue $guest 'ExternalUserState'
                    }
                    $rows.Add($obj)
                }

                Write-Progress -Activity "Processing Guest Users" -Completed
            }
            else {
                $obj = [PSCustomObject]@{
                    Category = "Guest Users Summary"
                    Setting = "Total Guest Users"
                    Value = $guestUserCount
                    Description = "Total number of guest users in directory"
                    Enabled = "N/A"
                    Details = "Use -DetailedOutput to see individual guests"
                }
                $rows.Add($obj)
            }
        }
        catch {
            $guestReadFailed = $true
            Add-M365ReadError -Source 'Konuk kullanıcılar (Get-MgUser)' -Message $_.Exception.Message
        }
    }

    $notes = @(
        'B2B işbirliği ayarlarını güvenlik uyumu için düzenli olarak gözden geçirin.',
        'Dış kullanıcıların kiracıdan ayrılma ayarı (externalIdentitiesPolicy) yalnızca Graph beta sürümünde sunulduğu için okunmadı; Entra yönetim merkezinden denetleyin.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ GuestUserCount = $guestUserCount; ActiveGuestCount = $activeGuestCount; GuestReadFailed = $guestReadFailed }) `
        -Notes $notes
}
