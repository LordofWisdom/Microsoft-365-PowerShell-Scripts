<#
====================================================================================
Script Name: 14-Get-M365PrivilegedRoleAssignmentsReport.ps1
Description: M365 reporting script (pre-release)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (will be validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [string]$RoleName,
    
    [Parameter(Mandatory=$false)]
    [switch]$GlobalAdminsOnly,
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludePIMEligible,
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
$ErrorActionPreference = "Stop"

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Privileged Role Assignments Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    $requiredModules = @("Microsoft.Graph.Identity.DirectoryManagement", "Microsoft.Graph.Users", "Microsoft.Graph.Groups")
    if ($IncludePIMEligible) { $requiredModules += "Microsoft.Graph.Identity.Governance" }
    Assert-M365Modules -Modules $requiredModules
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("RoleManagement.Read.Directory", "Directory.Read.All", "User.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}


# Retrieve directory roles
Write-Host "Retrieving Azure AD directory roles..." -ForegroundColor Cyan
$results = @()
$globalAdminCount = 0
$eligibleFailed = $false

try {
    # Get all directory roles
    if ($RoleName) {
        $roles = @(Get-MgDirectoryRole -Filter "displayName eq $(ConvertTo-M365ODataLiteral $RoleName)" -All)
    }
    elseif ($GlobalAdminsOnly) {
        $roles = @(Get-MgDirectoryRole -Filter "displayName eq 'Global Administrator'" -All)
    }
    else {
        $roles = @(Get-MgDirectoryRole -All)
    }
    
    Write-Host "Found $($roles.Count) active directory role(s). Retrieving assignments...`n" -ForegroundColor Green
    
    $progressCounter = 0
    
    foreach ($role in $roles) {
        $progressCounter++
        Write-Progress -Activity "Processing Directory Roles" -Status "Role $progressCounter of $($roles.Count): $($role.DisplayName)" -PercentComplete (($progressCounter / $roles.Count) * 100)
        
        try {
            # Get role members
            $roleMembers = @(Get-MgDirectoryRoleMember -DirectoryRoleId $role.Id -All)
            
            foreach ($member in $roleMembers) {
                try {
                    $memberType = $member.AdditionalProperties.'@odata.type'
                    $memberDetails = $null
                    $assignmentType = "Direct"
                    
                    if ($memberType -eq '#microsoft.graph.user') {
                        # User assignment
                        try {
                            $memberDetails = Get-MgUser -UserId $member.Id -Property DisplayName, UserPrincipalName, AccountEnabled, UserType -ErrorAction Stop
                            
                            # Filter if specified
                            if ($UserPrincipalName -and $memberDetails.UserPrincipalName -ne $UserPrincipalName) {
                                continue
                            }
                            
                            if ($role.DisplayName -eq 'Global Administrator') {
                                $globalAdminCount++
                            }
                            
                            $obj = [PSCustomObject]@{
                                RoleName = $role.DisplayName
                                RoleId = $role.Id
                                MemberType = "User"
                                DisplayName = $memberDetails.DisplayName
                                UserPrincipalName = $memberDetails.UserPrincipalName
                                UserType = $memberDetails.UserType
                                AccountEnabled = $memberDetails.AccountEnabled
                                AssignmentType = $assignmentType
                                MemberId = $member.Id
                                IsPrivileged = if ($role.DisplayName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
                                RiskLevel = if ($role.DisplayName -eq 'Global Administrator') { "Critical" } 
                                           elseif ($role.DisplayName -match "Security|Compliance") { "High" } 
                                           else { "Medium" }
                            }
                            
                            $results += $obj
                        }
                        catch {
                            # Ayrintisi okunamayan yonetici rapordan dusmez.
                            if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                            $results += [PSCustomObject]@{
                                RoleName = $role.DisplayName
                                RoleId = $role.Id
                                MemberType = "User"
                                DisplayName = "Okunamadı ($($member.Id))"
                                UserPrincipalName = 'Okunamadı'
                                UserType = 'Okunamadı'
                                AccountEnabled = 'Okunamadı'
                                AssignmentType = "Direct"
                                MemberId = $member.Id
                                IsPrivileged = if ($role.DisplayName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
                                RiskLevel = if ($role.DisplayName -eq 'Global Administrator') { "Critical" } 
                                           elseif ($role.DisplayName -match "Security|Compliance") { "High" } 
                                           else { "Medium" }
                            }
                            Add-M365ReadError -Source 'Yönetici rolü üyesi ayrıntıları (Get-MgUser)' -Message $_.Exception.Message
                        }
                    }
                    elseif ($memberType -eq '#microsoft.graph.group') {
                        # Group assignment
                        try {
                            $groupDetails = Get-MgGroup -GroupId $member.Id -Property DisplayName, Mail -ErrorAction Stop
                            $assignmentType = "Group-Based"
                            if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                            
                            $obj = [PSCustomObject]@{
                                RoleName = $role.DisplayName
                                RoleId = $role.Id
                                MemberType = "Group"
                                DisplayName = $groupDetails.DisplayName
                                UserPrincipalName = $groupDetails.Mail
                                UserType = "Group"
                                AccountEnabled = "N/A"
                                AssignmentType = $assignmentType
                                MemberId = $member.Id
                                IsPrivileged = if ($role.DisplayName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
                                RiskLevel = if ($role.DisplayName -eq 'Global Administrator') { "Critical" } 
                                           elseif ($role.DisplayName -match "Security|Compliance") { "High" } 
                                           else { "Medium" }
                            }
                            
                            $results += $obj
                        }
                        catch {
                            # Ayrintisi okunamayan yonetici rapordan dusmez.
                            if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                            $results += [PSCustomObject]@{
                                RoleName = $role.DisplayName
                                RoleId = $role.Id
                                MemberType = "Group"
                                DisplayName = "Okunamadı ($($member.Id))"
                                UserPrincipalName = 'Okunamadı'
                                UserType = 'Okunamadı'
                                AccountEnabled = 'Okunamadı'
                                AssignmentType = "Group-Based"
                                MemberId = $member.Id
                                IsPrivileged = if ($role.DisplayName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
                                RiskLevel = if ($role.DisplayName -eq 'Global Administrator') { "Critical" } 
                                           elseif ($role.DisplayName -match "Security|Compliance") { "High" } 
                                           else { "Medium" }
                            }
                            Add-M365ReadError -Source 'Yönetici rolü grubu ayrıntıları (Get-MgGroup)' -Message $_.Exception.Message
                        }
                    }
                    elseif ($memberType -eq '#microsoft.graph.servicePrincipal') {
                        # Service Principal assignment
                        $spName = [string](Get-M365PropValue ([pscustomobject]$member.AdditionalProperties) 'displayName')
                        if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                        $obj = [PSCustomObject]@{
                            RoleName = $role.DisplayName
                            RoleId = $role.Id
                            MemberType = "ServicePrincipal"
                            DisplayName = if ($spName) { $spName } else { "Service Principal" }
                            UserPrincipalName = "N/A"
                            UserType = "ServicePrincipal"
                            AccountEnabled = "N/A"
                            AssignmentType = "Direct"
                            MemberId = $member.Id
                            IsPrivileged = if ($role.DisplayName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
                            RiskLevel = if ($role.DisplayName -eq 'Global Administrator') { "Critical" } 
                                       elseif ($role.DisplayName -match "Security|Compliance") { "High" } 
                                       else { "Medium" }
                        }
                        
                        $results += $obj
                    }
                }
                catch {
                    Add-M365ReadError -Source 'Yönetici rolü üyesi (rapora eklenemedi)' -Message "$($role.DisplayName): $($_.Exception.Message)"
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rol üyeleri (Get-MgDirectoryRoleMember; bu roller raporda eksik)' -Message "$($role.DisplayName): $($_.Exception.Message)"
        }
    }
    
    Write-Progress -Activity "Processing Directory Roles" -Completed
}
catch {
    Write-Host "Error retrieving directory roles: $_" -ForegroundColor Red
    Disconnect-MgGraph | Out-Null
    Stop-M365Script -Message "Error retrieving directory roles: $_" -Quiet -ErrorRecord $_
}

# PIM-eligible assignments (-IncludePIMEligible)
# Get-MgDirectoryRole only returns activated roles and their active members; eligible (not yet
# activated) assignments come from roleEligibilityScheduleInstances (v1.0). RoleManagement.Read.Directory
# (already requested) is sufficient. Learn: rbacapplication-list-roleeligibilityscheduleinstances
$eligibleCount = 0
$eligibleGlobalAdminCount = 0
function Get-PrincipalField {
    param($Principal, [string]$Name)
    if ($null -eq $Principal) { return $null }
    $v = Get-M365PropValue $Principal $Name
    if ($null -ne $v -and "$v" -ne '') { return $v }
    $ap = Get-M365PropValue $Principal 'AdditionalProperties'
    $key = $Name.Substring(0,1).ToLowerInvariant() + $Name.Substring(1)
    if ($ap -is [System.Collections.IDictionary] -and $ap.Contains($key)) { return $ap[$key] }
    return $null
}
if ($IncludePIMEligible) {
    Write-Host "Retrieving PIM-eligible role assignments..." -ForegroundColor Cyan
    $eligibleInstances = @(Invoke-M365Read -Source 'PIM uygun rol atamaları (roleEligibilityScheduleInstances)' -Failed ([ref]$eligibleFailed) -ScriptBlock {
        Get-MgRoleManagementDirectoryRoleEligibilityScheduleInstance -All -ExpandProperty 'principal','roleDefinition'
    })
    foreach ($inst in $eligibleInstances) {
        $roleDef = Get-M365PropValue $inst 'RoleDefinition'
        $eligibleRoleName = [string](Get-M365PropValue $roleDef 'DisplayName')
        if (-not $eligibleRoleName) { $eligibleRoleName = [string](Get-M365PropValue $inst 'RoleDefinitionId') }
        if ($RoleName -and $eligibleRoleName -ne $RoleName) { continue }
        if ($GlobalAdminsOnly -and $eligibleRoleName -ne 'Global Administrator') { continue }

        $principal = Get-M365PropValue $inst 'Principal'
        $odataType = [string](Get-PrincipalField $principal '@odata.type')
        $memberType = switch ($odataType) {
            '#microsoft.graph.user'             { 'User' }
            '#microsoft.graph.group'            { 'Group' }
            '#microsoft.graph.servicePrincipal' { 'ServicePrincipal' }
            default                             { 'Unknown' }
        }
        $upn = [string](Get-PrincipalField $principal 'UserPrincipalName')
        if (-not $upn -and $memberType -eq 'Group') { $upn = [string](Get-PrincipalField $principal 'Mail') }
        if ($UserPrincipalName -and $upn -ne $UserPrincipalName) { continue }

        $scope = [string](Get-M365PropValue $inst 'DirectoryScopeId')
        $endRaw = Get-M365PropValue $inst 'EndDateTime'
        $assignmentLabel = 'Eligible (PIM)'
        if ($scope -and $scope -ne '/') { $assignmentLabel += " · kapsam: $scope" }
        if ($endRaw) { $assignmentLabel += " · bitiş: $(([datetime]$endRaw).ToString('yyyy-MM-dd'))" }

        $eligibleCount++
        if ($eligibleRoleName -eq 'Global Administrator') { $eligibleGlobalAdminCount++ }

        $results += [PSCustomObject]@{
            RoleName = $eligibleRoleName
            RoleId = Get-M365PropValue $inst 'RoleDefinitionId'
            MemberType = $memberType
            DisplayName = Get-PrincipalField $principal 'DisplayName'
            UserPrincipalName = if ($upn) { $upn } else { 'N/A' }
            UserType = if ($memberType -eq 'User') { Get-PrincipalField $principal 'UserType' } else { $memberType }
            AccountEnabled = if ($memberType -eq 'User') { Get-PrincipalField $principal 'AccountEnabled' } else { 'N/A' }
            AssignmentType = $assignmentLabel
            MemberId = Get-M365PropValue $inst 'PrincipalId'
            IsPrivileged = if ($eligibleRoleName -match "Global|Security|Compliance|Application|Cloud|Exchange|SharePoint|Teams") { $true } else { $false }
            RiskLevel = if ($eligibleRoleName -eq 'Global Administrator') { "Critical" }
                        elseif ($eligibleRoleName -match "Security|Compliance") { "High" }
                        else { "Medium" }
        }
    }
    Write-Host "Found $eligibleCount PIM-eligible assignment(s).`n" -ForegroundColor Green
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Privileged Role Assignment Summary:" -ForegroundColor Green
    Write-Host "  Total Role Assignments: $($results.Count)" -ForegroundColor White
    Write-Host "  Global Administrators: $globalAdminCount" -ForegroundColor Red
    if ($IncludePIMEligible) {
        Write-Host "  PIM-eligible assignments: $(if ($eligibleFailed) { 'okunamadı' } else { "$eligibleCount (Global Administrator: $eligibleGlobalAdminCount)" })" -ForegroundColor Yellow
    }
    Write-Host "  User Assignments: $(@($results | Where-Object { $_.MemberType -eq 'User' }).Count)" -ForegroundColor White
    Write-Host "  Group-Based Assignments: $(@($results | Where-Object { $_.AssignmentType -eq 'Group-Based' }).Count)" -ForegroundColor White
    Write-Host "  Critical Risk Assignments: $(@($results | Where-Object { $_.RiskLevel -eq 'Critical' }).Count)" -ForegroundColor Red
    
    # Role distribution
    Write-Host "`n  Top 5 Most Assigned Roles:" -ForegroundColor Cyan
    $results | Group-Object RoleName | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    Write-Host "SECURITY RECOMMENDATION:" -ForegroundColor Red
    Write-Host "Review all privileged role assignments regularly and follow least privilege principles.`n" -ForegroundColor Yellow
    
    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $results | Select-Object -First 10 | Format-Table RoleName, DisplayName, UserPrincipalName, MemberType, RiskLevel -AutoSize
    
    $roleCols = @(
        @{ Name = 'RoleName';          Label = 'Rol' },
        @{ Name = 'DisplayName';       Label = 'Ad Soyad / Grup' },
        @{ Name = 'UserPrincipalName'; Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'MemberType';        Label = 'Üye türü' },
        @{ Name = 'UserType';          Label = 'Kullanıcı türü' },
        @{ Name = 'AccountEnabled';    Label = 'Hesap aktif' },
        @{ Name = 'AssignmentType';    Label = 'Atama türü' },
        @{ Name = 'IsPrivileged';      Label = 'Ayrıcalıklı' },
        @{ Name = 'RiskLevel';         Label = 'Risk' }
    )
    $criticalCount = @($results | Where-Object { $_.RiskLevel -eq 'Critical' }).Count
    $roleSummary = @(
        @{ Label = 'Toplam rol ataması';  Value = $results.Count },
        @{ Label = 'Global Yönetici';     Value = $globalAdminCount; Tone = $(if ($globalAdminCount -gt 5) { 'bad' } elseif ($globalAdminCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label = 'Kritik riskli atama'; Value = $criticalCount;    Tone = $(if ($criticalCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'Farklı rol sayısı';   Value = @($results | Select-Object -ExpandProperty RoleName -Unique).Count }
    )
    $roleNotes = @('Ayrıcalıklı rol atamaları düzenli olarak gözden geçirilmeli ve en az yetki ilkesi uygulanmalıdır.')
    if ($IncludePIMEligible) {
        $roleSummary += @{ Label = 'PIM uygun atama'; Value = $(if ($eligibleFailed) { 'Okunamadı' } else { $eligibleCount }); Tone = $(if ($eligibleFailed) { 'warn' } else { 'info' }) }
        $roleSummary += @{ Label = 'Global Yönetici (PIM uygun)'; Value = $(if ($eligibleFailed) { 'Okunamadı' } else { $eligibleGlobalAdminCount }); Tone = $(if ($eligibleFailed -or $eligibleGlobalAdminCount -gt 0) { 'warn' } else { 'ok' }) }
        $roleNotes += '"Eligible (PIM)" satırları henüz etkinleştirilmemiş uygun atamalardır (roleEligibilityScheduleInstances). "Global Yönetici" kartı yalnızca aktif atamaları sayar.'
    }
    else {
        $roleNotes += 'Bu rapor yalnızca aktif atamaları içerir. PIM ile uygun (eligible) atanmış yöneticileri de görmek için -IncludePIMEligible kullanın.'
    }
    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Ayrıcalıklı Rol Atamaları Raporu' `
        -Subtitle 'Yönetici rollerine atanmış kullanıcı ve gruplar' `
        -BaseName 'M365_Ayricalikli_Roller' `
        -Columns $roleCols -Summary $roleSummary `
        -Notes $roleNotes `
        -BadgeRules @{ RiskLevel = @{ 'Critical' = 'bad'; 'High' = 'warn'; 'Medium' = 'info' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No role assignments found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect

Write-Host "Script completed successfully.`n" -ForegroundColor Green
