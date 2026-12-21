<#
====================================================================================
Script Name: 40-Get-AzureADB2BCollaborationReport.ps1
Description: Azure AD B2B external collaboration settings and guest governance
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
    [switch]$IncludeGuestUsers,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowCrossTenantAccess,
    
    [Parameter(Mandatory=$false)]
    [switch]$DetailedOutput,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Azure AD B2B Collaboration Settings Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns", "Microsoft.Graph.Users")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("Policy.Read.All", "User.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# Initialize results
$script:Results = @()
$guestUserCount = 0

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
        $script:Results += $obj
        
        $obj = [PSCustomObject]@{
            Category = "B2B Authorization Policy"
            Setting = "Who Can Invite Guests"
            Value = $allowInvites
            Description = "Controls who can invite external users"
            Enabled = "N/A"
            Details = "AllowInvitesFrom property"
        }
        $script:Results += $obj
        
        $obj = [PSCustomObject]@{
            Category = "B2B Authorization Policy"
            Setting = "Email Subscriptions"
            Value = $allowedToInviteGuests
            Description = "Allow email-based subscriptions"
            Enabled = "N/A"
            Details = "Email subscription setting"
        }
        $script:Results += $obj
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
$script:Results += [PSCustomObject]@{
    Category = "External Identities Policy"
    Setting = "Dış kullanıcıların kiracıdan ayrılması"
    Value = "Okunamadı (yalnızca Graph beta)"
    Description = "Dış kullanıcıların kiracıdan kendi kendine ayrılıp ayrılamayacağı"
    Enabled = "Bilinmiyor"
    Details = "Entra yönetim merkezi > Dış Kimlikler > Dış işbirliği ayarları bölümünden denetleyin"
}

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
            $script:Results += $obj
            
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
            $script:Results += $obj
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
                $script:Results += $obj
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
            $script:Results += $obj
        }
    }
    catch {
        $guestReadFailed = $true
        Add-M365ReadError -Source 'Konuk kullanıcılar (Get-MgUser)' -Message $_.Exception.Message
    }
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "B2B Collaboration Summary:" -ForegroundColor Green
    Write-Host "  Total Settings Retrieved: $($script:Results.Count)" -ForegroundColor White
    
    if ($IncludeGuestUsers -and -not $guestReadFailed) {
        Write-Host "  Total Guest Users: $guestUserCount" -ForegroundColor Yellow
        Write-Host "  Active Guest Users: $(@($guestUsers | Where-Object { $_.AccountEnabled -eq $true }).Count)" -ForegroundColor Green
    }
    
    # Export to CSV
    $b2bCols = @(
        @{ Name='Category'; Label='Kategori' },
        @{ Name='Setting'; Label='Ayar' },
        @{ Name='Value'; Label='Değer' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Details'; Label='Ayrıntı' },
        @{ Name='ExternalUserState'; Label='Dış kullanıcı durumu' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' }
    )
    $b2bSummary = @(
        @{ Label='Bulunan ayar'; Value=$script:Results.Count }
    )
    if ($IncludeGuestUsers) {
        $b2bSummary += @{ Label='Konuk kullanıcı'; Value=$(if ($guestReadFailed) { 'Okunamadı' } else { $guestUserCount }); Tone=$(if ($guestReadFailed -or $guestUserCount -gt 0) { 'warn' } else { 'ok' }) }
    }
    $b2bNotes = @(
        'B2B işbirliği ayarlarını güvenlik uyumu için düzenli olarak gözden geçirin.',
        'Dış kullanıcıların kiracıdan ayrılma ayarı (externalIdentitiesPolicy) yalnızca Graph beta sürümünde sunulduğu için okunmadı; Entra yönetim merkezinden denetleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Azure AD B2B İşbirliği Ayarları Raporu' `
        -Subtitle 'Dış işbirliği (B2B) yapılandırması ve konuk erişimi' `
        -BaseName 'AzureAD_B2B_Isbirligi' `
        -Columns $b2bCols -Summary $b2bSummary -Notes $b2bNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No B2B collaboration settings found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
