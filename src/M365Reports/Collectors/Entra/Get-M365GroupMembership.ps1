function Get-M365GroupMembership {
    <#
    .SYNOPSIS
        Gruplari uye, sahip ve konuk dagilimiyla toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "Group.Read.All", "GroupMember.Read.All", "User.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: OrphanedCount.
    #>
    [CmdletBinding()]
    param(
        [string]$GroupDisplayName,
        [switch]$IncludeSecurityGroups,
        [switch]$ShowGuestMembersOnly,
        [switch]$OrphanedGroupsOnly,
        [int]$MinimumMemberCount
    )
    Clear-M365ReadError
    # Build filter
    # Learn (groups-overview): Microsoft 365 grubu groupTypes'ta 'Unified' tasir. Onceki filtre
    # (mailEnabled, securityEnabled degil) dagitim listelerini de aliyor, guvenlik ozellikli
    # Microsoft 365 gruplarini atliyordu (D-034). -IncludeSecurityGroups tum gruplari getirir.
    $filter = "groupTypes/any(c:c eq 'Unified')"
    if ($IncludeSecurityGroups) {
        $filter = $null
    }

    # Retrieve groups
    Write-Host "Retrieving Microsoft 365 Groups..." -ForegroundColor Cyan
    $rows = New-Object System.Collections.Generic.List[object]
    $orphanedCount = 0
    $guestMemberCount = 0

    if ($GroupDisplayName) {
        $groups = Get-MgGroup -Filter "displayName eq $(ConvertTo-M365ODataLiteral $GroupDisplayName)" -All
    }
    elseif ($filter) {
        $groups = Get-MgGroup -Filter $filter -All
    }
    else {
        $groups = Get-MgGroup -All
    }

    Write-Host "Found $(@($groups).Count) group(s). Retrieving membership details...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($group in $groups) {
        $progressCounter++
        Write-Progress -Activity "Processing Groups" -Status "Group $progressCounter of $(@($groups).Count): $($group.DisplayName)" -PercentComplete (($progressCounter / @($groups).Count) * 100)

        try {
            # Get members
            $members = Get-MgGroupMember -GroupId $group.Id -All
            $memberCount = @($members).Count

            # Get owners
            $owners = Get-MgGroupOwner -GroupId $group.Id -All
            $ownerCount = @($owners).Count

            # Check for orphaned groups
            $isOrphaned = ($ownerCount -eq 0)
            if ($isOrphaned) {
                $orphanedCount++
            }

            # Skip if filters don't match
            if ($OrphanedGroupsOnly -and -not $isOrphaned) {
                continue
            }

            if ($MinimumMemberCount -and $memberCount -lt $MinimumMemberCount) {
                continue
            }

            # Process members
            $guestMembers = @()
            $memberDetails = @()
            $unreadMembers = 0

            foreach ($member in @($members | Where-Object { $_ })) {
                # Ic ice grup, cihaz veya hizmet sorumlusu kullanici olarak okunmaz (404); adi uye kaydindan gelir.
                $otherName = Get-M365NonUserMemberName $member
                if ($otherName) { $memberDetails += $otherName; continue }
                $readFailed = $false
                $memberUser = Invoke-M365Read -Source 'Grup üyesi/sahibi kullanıcı ayrıntıları (Get-MgUser)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgUser -UserId $member.Id -Property DisplayName, UserPrincipalName, UserType }
                if ($readFailed) { $unreadMembers++; $memberDetails += "$($member.Id) (Okunamadı)" }

                if ($memberUser) {
                    $memberDetails += "$($memberUser.DisplayName) ($($memberUser.UserPrincipalName))"

                    if ($memberUser.UserType -eq "Guest") {
                        $guestMembers += $memberUser.UserPrincipalName
                        $guestMemberCount++
                    }
                }
            }

            # Skip if showing guest members only
            if ($ShowGuestMembersOnly -and $guestMembers.Count -eq 0 -and $unreadMembers -eq 0) {
                continue
            }

            # Process owners
            $ownerDetails = @()
            foreach ($owner in @($owners | Where-Object { $_ })) {
                $otherName = Get-M365NonUserMemberName $owner
                if ($otherName) { $ownerDetails += $otherName; continue }
                $readFailed = $false
                $ownerUser = Invoke-M365Read -Source 'Grup üyesi/sahibi kullanıcı ayrıntıları (Get-MgUser)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgUser -UserId $owner.Id -Property DisplayName, UserPrincipalName }
                if ($readFailed) { $ownerDetails += "$($owner.Id) (Okunamadı)" }
                if ($ownerUser) {
                    $ownerDetails += "$($ownerUser.DisplayName) ($($ownerUser.UserPrincipalName))"
                }
            }

            $obj = [PSCustomObject]@{
                GroupName = $group.DisplayName
                GroupEmail = $group.Mail
                GroupType = Get-M365GroupKind $group
                Description = $group.Description
                MemberCount = $memberCount
                OwnerCount = $ownerCount
                GuestMemberCount = if ($unreadMembers -gt 0) { $null } else { $guestMembers.Count }
                IsOrphaned = $isOrphaned
                Owners = ($ownerDetails -join "; ")
                Members = ($memberDetails -join "; ")
                GuestMembers = (@($guestMembers) + @(if ($unreadMembers -gt 0) { "Okunamadı: $unreadMembers üye" }) -join "; ")
                CreatedDateTime = $group.CreatedDateTime
                Visibility = $group.Visibility
                GroupId = $group.Id
            }

            $rows.Add($obj)
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen grup' -Message "$($group.DisplayName): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Processing Groups" -Completed

    $notes = @()
    if ($orphanedCount -gt 0) { $notes += "Sahibi olmayan $orphanedCount grup var; en az bir sahip atanmalı." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ OrphanedCount = $orphanedCount }) `
        -Notes $notes
}
