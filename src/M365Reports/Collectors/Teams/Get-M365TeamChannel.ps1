function Get-M365TeamChannel {
    <#
    .SYNOPSIS
        Ekip kanallarini turleri ve istege bagli uye sayilariyla toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TeamCount, TotalChannels, PrivateChannels.
    #>
    [CmdletBinding()]
    param(
        [string]$TeamName,
        [switch]$PrivateChannelsOnly,
        [switch]$IncludeMemberCounts,
        [int]$MinimumMembers
    )
    Clear-M365ReadError
    # Retrieve teams and channels
    Write-Host "Retrieving Teams channels..." -ForegroundColor Cyan
    $rows = @()
    $totalChannels = 0
    $privateChannels = 0
    $teamCount = 0

    if ($TeamName) {
        $teams = @(Get-Team -DisplayName $TeamName)
    }
    else {
        $teams = @(Get-Team)
    }
    $teamCount = $teams.Count

    Write-Host "Found $teamCount team(s). Analyzing channels...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($team in $teams) {
        $progressCounter++
        if ($teamCount -gt 0) {
            Write-Progress -Activity "Processing Teams" -Status "Team $progressCounter of $teamCount`: $(Get-M365PropValue $team 'DisplayName')" -PercentComplete (($progressCounter / $teamCount) * 100)
        }

        try {
            $groupId = [string](Get-M365PropValue $team 'GroupId')
            $channelsFailed = $false
            $channels = @(Invoke-M365Read -Source 'Ekip kanalları (Get-TeamChannel)' -Failed ([ref]$channelsFailed) -ScriptBlock { Get-TeamChannel -GroupId $groupId })
            if ($channelsFailed) {
                # Kanallari okunamayan ekip rapordan dusmez; kanal sayilarina katilmaz.
                $rows += [PSCustomObject]@{
                    TeamName = Get-M365PropValue $team 'DisplayName'
                    TeamId = $groupId
                    ChannelName = 'Okunamadı'
                    ChannelType = 'Okunamadı'
                    Description = $null
                    MemberCount = $null
                    IsPrivate = 'Okunamadı'
                    ChannelId = $null
                }
                continue
            }

            foreach ($channel in $channels) {
                $totalChannels++

                $membershipType = [string](Get-M365PropValue $channel 'MembershipType')
                if (-not $membershipType) { $membershipType = "Standard" }
                $isPrivate = ($membershipType -eq "Private")
                if ($isPrivate) { $privateChannels++ }

                if ($PrivateChannelsOnly -and -not $isPrivate) { continue }

                # Get member count if requested (private/shared channels only)
                $memberCount = $null
                $membersFailed = $false
                if ($IncludeMemberCounts -and $isPrivate) {
                    try {
                        $members = @(Invoke-M365Read -Source 'Kanal üyeleri (Get-TeamChannelUser)' -Failed ([ref]$membersFailed) -ScriptBlock { Get-TeamChannelUser -GroupId $groupId -DisplayName ([string](Get-M365PropValue $channel 'DisplayName')) })
                        if (-not $membersFailed) { $memberCount = $members.Count }
                    }
                    catch {
                        $membersFailed = $true
                        Add-M365ReadError -Source 'Kanal üyeleri (Get-TeamChannelUser)' -Message $_.Exception.Message
                    }
                }

                if ($MinimumMembers -and -not $membersFailed -and ($null -eq $memberCount -or $memberCount -lt $MinimumMembers)) { continue }

                $rows += [PSCustomObject]@{
                    TeamName = Get-M365PropValue $team 'DisplayName'
                    TeamId = $groupId
                    ChannelName = Get-M365PropValue $channel 'DisplayName'
                    ChannelType = $membershipType
                    Description = Get-M365PropValue $channel 'Description'
                    MemberCount = $memberCount
                    IsPrivate = $isPrivate
                    ChannelId = Get-M365PropValue $channel 'Id'
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen ekip' -Message "$(Get-M365PropValue $team 'DisplayName'): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Processing Teams" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TeamCount = $teamCount; TotalChannels = $totalChannels; PrivateChannels = $privateChannels })
}
