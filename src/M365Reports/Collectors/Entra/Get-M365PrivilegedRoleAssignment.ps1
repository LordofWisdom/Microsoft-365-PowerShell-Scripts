function Get-M365PrivilegedRoleAssignment {
    <#
    .SYNOPSIS
        Etkin dizin rolu atamalarini ve istege bagli PIM uygun atamalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "RoleManagement.Read.Directory", "Directory.Read.All", "User.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: GlobalAdminCount, EligibleCount, EligibleGlobalAdminCount, EligibleFailed.
    #>
    [CmdletBinding()]
    param(
        [string]$RoleName,
        [switch]$GlobalAdminsOnly,
        [switch]$IncludePIMEligible,
        [string]$UserPrincipalName
    )
    Clear-M365ReadError
    # Retrieve directory roles
    Write-Host "Retrieving Azure AD directory roles..." -ForegroundColor Cyan
    $rows = New-Object System.Collections.Generic.List[object]
    $globalAdminCount = 0
    $eligibleFailed = $false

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

                            $rows.Add($obj)
                        }
                        catch {
                            # Ayrintisi okunamayan yonetici rapordan dusmez.
                            if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                            $rows.Add([PSCustomObject]@{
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
                            })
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

                            $rows.Add($obj)
                        }
                        catch {
                            # Ayrintisi okunamayan yonetici rapordan dusmez.
                            if ($role.DisplayName -eq 'Global Administrator') { $globalAdminCount++ }
                            $rows.Add([PSCustomObject]@{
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
                            })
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

                        $rows.Add($obj)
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
            if ($endRaw) { $assignmentLabel += " · bitiş: $(([datetime](ConvertFrom-M365ServiceTime $endRaw)).ToString('yyyy-MM-dd'))" }

            $eligibleCount++
            if ($eligibleRoleName -eq 'Global Administrator') { $eligibleGlobalAdminCount++ }

            $rows.Add([PSCustomObject]@{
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
            })
        }
        Write-Host "Found $eligibleCount PIM-eligible assignment(s).`n" -ForegroundColor Green
    }

    $notes = @('Ayrıcalıklı rol atamaları düzenli olarak gözden geçirilmeli ve en az yetki ilkesi uygulanmalıdır.')
    if ($IncludePIMEligible) { $notes += '"Eligible (PIM)" satırları henüz etkinleştirilmemiş uygun atamalardır (roleEligibilityScheduleInstances). "Global Yönetici" kartı yalnızca aktif atamaları sayar.' }
    if (-not $IncludePIMEligible) { $notes += 'Bu rapor yalnızca aktif atamaları içerir. PIM ile uygun (eligible) atanmış yöneticileri de görmek için -IncludePIMEligible kullanın.' }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ GlobalAdminCount = $globalAdminCount; EligibleCount = $eligibleCount; EligibleGlobalAdminCount = $eligibleGlobalAdminCount; EligibleFailed = $eligibleFailed }) `
        -Notes $notes
}
