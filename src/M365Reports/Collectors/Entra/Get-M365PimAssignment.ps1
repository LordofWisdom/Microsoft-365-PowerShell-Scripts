function Get-M365PimAssignment {
    <#
    .SYNOPSIS
        Aktif ve uygun (eligible) PIM rol atamalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'RoleManagement.Read.Directory','Directory.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: ActiveCount, EligibleCount, Permanent.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("All","Active","Eligible")]
        [string]$AssignmentType = "All"
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]

    $roles = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleDefinitions')
    $roleMap = @{}
    foreach ($r in $roles) {
        $roleId = [string](Get-M365PropValue $r 'id')
        if ($roleId) { $roleMap[$roleId] = [string](Get-M365PropValue $r 'displayName') }
    }

    # v1.0 schedule instance'lari 'principal' iliskisini ancak $expand ile dondurur (Learn: $expand destekli).
    $active = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignmentScheduleInstances?$expand=principal')
    $eligible = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?$expand=principal')

    Write-Host "Found $($active.Count) active, $($eligible.Count) eligible assignment(s).`n" -ForegroundColor Green

    $all = @()
    foreach ($a in $active) {
        $all += [PSCustomObject]@{ Item = $a; Type = 'Active' }
    }
    foreach ($e in $eligible) {
        $all += [PSCustomObject]@{ Item = $e; Type = 'Eligible' }
    }

    $progressCounter = 0
    foreach ($entry in $all) {
        $progressCounter++
        if ($all.Count -gt 0) {
            Write-Progress -Activity "Processing Assignments" -Status "Assignment $progressCounter of $($all.Count)" -PercentComplete (($progressCounter / $all.Count) * 100)
        }

        if ($AssignmentType -ne "All" -and $entry.Type -ne $AssignmentType) { continue }

        $item = $entry.Item
        $roleDefId = [string](Get-M365PropValue $item 'roleDefinitionId')
        $roleName = if ($roleDefId -and $roleMap.ContainsKey($roleDefId)) { $roleMap[$roleDefId] } else { $roleDefId }

        $principal = Get-M365PropValue $item 'principal'
        $principalName = [string](Get-M365PropValue $principal 'displayName')
        if (-not $principalName) { $principalName = [string](Get-M365PropValue $item 'principalId') }
        $principalType = [string](Get-M365PropValue $principal '@odata.type')

        $rows.Add([PSCustomObject]@{
            PrincipalName = $principalName
            PrincipalUPN = Get-M365PropValue $principal 'userPrincipalName'
            PrincipalType = ($principalType -replace '^#microsoft\.graph\.', '')
            RoleName = $roleName
            AssignmentType = $entry.Type
            MemberType = Get-M365PropValue $item 'memberType'
            # Yalnizca aktif atamalarda: Assigned (dogrudan) / Activated (uygunluktan etkinlestirilmis).
            # v1.0 schedule instance'larinda 'status' alani yoktur (Learn: unifiedRoleAssignmentScheduleInstance).
            ActivationType = Get-M365PropValue $item 'assignmentType'
            StartDateTime = Get-M365PropValue $item 'startDateTime'
            EndDateTime = Get-M365PropValue $item 'endDateTime'
            DirectoryScopeId = Get-M365PropValue $item 'directoryScopeId'
            AssignmentId = Get-M365PropValue $item 'id'
        })
    }

    Write-Progress -Activity "Processing Assignments" -Completed

    $activeCount = @($rows | Where-Object { $_.AssignmentType -eq 'Active' }).Count
    $eligibleCount = @($rows | Where-Object { $_.AssignmentType -eq 'Eligible' }).Count
    $permanent = @($rows | Where-Object { -not $_.EndDateTime }).Count

    $notes = @(
        'Ayrıcalıklı roller için kalıcı (bitişsiz) atamalar yerine onaylı, süreli PIM atamalarını tercih edin.',
        'Eligible atamaları düzenli gözden geçirin; kullanılmayan uygunlukları kaldırın.',
        '"Aktif atama türü": Assigned = doğrudan atanmış, Activated = uygun atamadan PIM ile etkinleştirilmiş (yalnızca aktif atamalarda dolu). Veri Graph v1.0 roleAssignmentScheduleInstances / roleEligibilityScheduleInstances kaynağındandır.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ ActiveCount = $activeCount; EligibleCount = $eligibleCount; Permanent = $permanent }) `
        -Notes $notes
}
