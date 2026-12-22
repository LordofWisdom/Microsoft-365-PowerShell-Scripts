function Get-M365TeamLifecycle {
    <#
    .SYNOPSIS
        Ekiplerin sahiplik, uyelik ve arsiv durumunu toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: ArchivedCount, OrphanedCount, ActiveCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$ArchivedOnly,
        [switch]$OrphanedOnly,
        [int]$MinimumMembers
    )
    Clear-M365ReadError
    # Retrieve Teams
    Write-Host "Retrieving Microsoft Teams..." -ForegroundColor Cyan
    $rows = @()
    $archivedCount = 0
    $orphanedCount = 0
    $activeCount = 0

    $teams = @(Get-Team)
    $teamTotal = $teams.Count

    Write-Host "Found $teamTotal team(s). Analyzing lifecycle data...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($team in $teams) {
        $progressCounter++
        if ($teamTotal -gt 0) {
            Write-Progress -Activity "Processing Teams" -Status "Team $progressCounter of $teamTotal`: $(Get-M365PropValue $team 'DisplayName')" -PercentComplete (($progressCounter / $teamTotal) * 100)
        }

        try {
            $groupId = [string](Get-M365PropValue $team 'GroupId')

            # Get team details
            $channelsFailed = $false
            $usersFailed = $false
            $teamChannels = @(Invoke-M365Read -Source 'Ekip kanalları (Get-TeamChannel)' -Failed ([ref]$channelsFailed) -ScriptBlock { Get-TeamChannel -GroupId $groupId })
            $teamUsers = @(Invoke-M365Read -Source 'Ekip üyeleri (Get-TeamUser)' -Failed ([ref]$usersFailed) -ScriptBlock { Get-TeamUser -GroupId $groupId })

            $ownerCount = @($teamUsers | Where-Object { (Get-M365PropValue $_ 'Role') -eq "Owner" }).Count
            $memberCount = @($teamUsers | Where-Object { (Get-M365PropValue $_ 'Role') -eq "Member" }).Count
            $guestCount = @($teamUsers | Where-Object { (Get-M365PropValue $_ 'Role') -eq "Guest" }).Count
            $totalUsers = $teamUsers.Count

            # Check if orphaned (uyeler okunamadiysa bilinmiyor; "sahipsiz" sayilmaz)
            $isOrphaned = ($ownerCount -eq 0)
            if ($usersFailed) {
                $ownerCount = $memberCount = $guestCount = $totalUsers = $null
                $isOrphaned = 'Okunamadı'
            }
            elseif ($isOrphaned) { $orphanedCount++ }

            # Check if archived
            $isArchived = [bool](Get-M365PropValue $team 'Archived')
            if ($isArchived) { $archivedCount++ } else { $activeCount++ }

            # Apply filters
            if ($ArchivedOnly -and -not $isArchived) { continue }
            if ($OrphanedOnly -and -not $isOrphaned) { continue }
            if ($MinimumMembers -and -not $usersFailed -and $totalUsers -lt $MinimumMembers) { continue }

            # Get channel count
            $channelCount = if ($channelsFailed) { $null } else { $teamChannels.Count }

            $rows += [PSCustomObject]@{
                TeamName = Get-M365PropValue $team 'DisplayName'
                Description = Get-M365PropValue $team 'Description'
                Visibility = Get-M365PropValue $team 'Visibility'
                Archived = $isArchived
                IsOrphaned = $isOrphaned
                OwnerCount = $ownerCount
                MemberCount = $memberCount
                GuestCount = $guestCount
                TotalUsers = $totalUsers
                ChannelCount = $channelCount
                MailNickName = Get-M365PropValue $team 'MailNickName'
                Classification = Get-M365PropValue $team 'Classification'
                GroupId = $groupId
                Status = if ($isArchived) { "Archived" } elseif ($usersFailed) { "Okunamadı" } elseif ($isOrphaned) { "Orphaned" } else { "Active" }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen ekip' -Message "$(Get-M365PropValue $team 'DisplayName'): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Processing Teams" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ ArchivedCount = $archivedCount; OrphanedCount = $orphanedCount; ActiveCount = $activeCount })
}
