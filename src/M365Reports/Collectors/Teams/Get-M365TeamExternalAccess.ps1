function Get-M365TeamExternalAccess {
    <#
    .SYNOPSIS
        Ekiplerin konuklarini ve kiraci duzeyindeki dis erisim ayarlarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TeamsWithGuests, ExternalAccessEnabled, GuestMessagingEnabled, GuestCallingEnabled, ExtFailed.
    #>
    [CmdletBinding()]
    param(
        [switch]$TeamsWithGuestsOnly
    )
    Clear-M365ReadError
    Write-Host "Retrieving Teams external access configuration..." -ForegroundColor Cyan
    $rows = @()
    $teamsWithGuests = 0
    $externalAccessEnabled = $false
    $guestMessagingEnabled = $null
    $guestCallingEnabled = $null

    function Get-M365DomainList {
        param($Container, [string]$PropertyName)
        $items = @(Get-M365PropValue $Container $PropertyName | Where-Object { $null -ne $_ })
        if ($items.Count -eq 0) { return $null }
        $domains = @()
        foreach ($item in $items) {
            $domain = Get-M365PropPath $item 'Domain'
            if ($domain) { $domains += $domain }
        }
        if ($domains.Count -gt 0) { return ($domains -join "; ") }
        return $null
    }

    # Get tenant-level policies
    $extFailed = $msgFailed = $callFailed = $meetFailed = $false
    $externalAccessConfig = Invoke-M365Read -Source 'Teams dış erişim (federasyon) yapılandırması' -Failed ([ref]$extFailed) -ScriptBlock { Get-CsTenantFederationConfiguration }
    $guestConfig = Invoke-M365Read -Source 'Teams konuk mesajlaşma yapılandırması' -Failed ([ref]$msgFailed) -ScriptBlock { Get-CsTeamsGuestMessagingConfiguration }
    $guestCallingConfig = Invoke-M365Read -Source 'Teams konuk arama yapılandırması' -Failed ([ref]$callFailed) -ScriptBlock { Get-CsTeamsGuestCallingConfiguration }
    $guestMeetingConfig = Invoke-M365Read -Source 'Teams konuk toplantı yapılandırması' -Failed ([ref]$meetFailed) -ScriptBlock { Get-CsTeamsGuestMeetingConfiguration }

    $externalAccessEnabled = [bool](Get-M365PropValue $externalAccessConfig 'AllowFederatedUsers')
    $allowedDomains = Get-M365DomainList $externalAccessConfig 'AllowedDomains'
    $blockedDomains = Get-M365DomainList $externalAccessConfig 'BlockedDomains'
    $guestMessagingEnabled = Get-M365PropValue $guestConfig 'AllowUserChat'
    $guestCallingEnabled = Get-M365PropValue $guestCallingConfig 'AllowPrivateCalling'
    $guestMeetingEnabled = Get-M365PropValue $guestMeetingConfig 'AllowMeetNow'
    # Okunamayan ayar "kapali" / "tum alan adlari" / "engel yok" gibi gorunmemeli.
    if ($extFailed) { $externalAccessEnabled = $allowedDomains = $blockedDomains = 'Okunamadı' }
    if ($msgFailed) { $guestMessagingEnabled = 'Okunamadı' }
    if ($callFailed) { $guestCallingEnabled = 'Okunamadı' }
    if ($meetFailed) { $guestMeetingEnabled = 'Okunamadı' }

    Write-Host "Retrieved tenant-level policies.`n" -ForegroundColor Green

    # Get all teams
    $teams = @(Get-Team)
    $teamTotal = $teams.Count

    Write-Host "Found $teamTotal team(s). Checking for guest members...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($team in $teams) {
        $progressCounter++
        if ($teamTotal -gt 0) {
            Write-Progress -Activity "Analyzing Teams" -Status "Team $progressCounter of $teamTotal`: $(Get-M365PropValue $team 'DisplayName')" -PercentComplete (($progressCounter / $teamTotal) * 100)
        }

        try {
            $groupId = [string](Get-M365PropValue $team 'GroupId')
            $usersFailed = $false
            $teamUsers = @(Invoke-M365Read -Source 'Ekip üyeleri (Get-TeamUser)' -Failed ([ref]$usersFailed) -ScriptBlock { Get-TeamUser -GroupId $groupId })
            $guestUsers = @($teamUsers | Where-Object { (Get-M365PropValue $_ 'Role') -eq "Guest" })
            $guestCount = $guestUsers.Count

            if ($guestCount -gt 0) { $teamsWithGuests++ }

            # Filter if only showing teams with guests
            if ($TeamsWithGuestsOnly -and $guestCount -eq 0 -and -not $usersFailed) { continue }

            $guestEmails = if ($usersFailed) {
                'Okunamadı'
            } elseif ($guestCount -gt 0) {
                (@($guestUsers | ForEach-Object { Get-M365PropValue $_ 'User' }) | Where-Object { $_ }) -join "; "
            } else {
                "None"
            }

            $rows += [PSCustomObject]@{
                TeamName = Get-M365PropValue $team 'DisplayName'
                TeamVisibility = Get-M365PropValue $team 'Visibility'
                GuestCount = if ($usersFailed) { $null } else { $guestCount }
                HasGuests = if ($usersFailed) { 'Okunamadı' } else { $guestCount -gt 0 }
                GuestUsers = $guestEmails
                TotalMembers = if ($usersFailed) { $null } else { $teamUsers.Count }
                ExternalAccessEnabled = $externalAccessEnabled
                AllowedDomains = if ($allowedDomains) { $allowedDomains } else { "All" }
                BlockedDomains = if ($blockedDomains) { $blockedDomains } else { "None" }
                GuestMessagingEnabled = $guestMessagingEnabled
                GuestCallingEnabled = $guestCallingEnabled
                GuestMeetingEnabled = $guestMeetingEnabled
                GroupId = $groupId
            }
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen ekip' -Message "$(Get-M365PropValue $team 'DisplayName'): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Analyzing Teams" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TeamsWithGuests = $teamsWithGuests; ExternalAccessEnabled = $externalAccessEnabled; GuestMessagingEnabled = $guestMessagingEnabled; GuestCallingEnabled = $guestCallingEnabled; ExtFailed = $extFailed })
}
