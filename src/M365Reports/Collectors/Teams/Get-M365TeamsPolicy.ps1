function Get-M365TeamsPolicy {
    <#
    .SYNOPSIS
        Teams toplanti, mesajlasma ve arama ilkelerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Okunamayan ilke turleri ReadErrors alanindadir; sayisi 'Okunamadi' olur.
    .OUTPUTS
        M365Reports.ReportResult. Summary: MeetingCount, MessagingCount, CallingCount.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    function New-M365TeamsPolicyRow {
        param([string]$PolicyType, $Policy, [string[]]$Properties)
        $settings = @()
        foreach ($prop in $Properties) {
            $value = Get-M365PropValue $Policy $prop
            if ($null -eq $value -or "$value" -eq '') { continue }
            if ($value -is [array]) { $value = ($value -join ', ') }
            $settings += "$prop=$value"
        }

        [PSCustomObject]@{
            PolicyType = $PolicyType
            Identity = Get-M365PropValue $Policy 'Identity'
            Description = Get-M365PropValue $Policy 'Description'
            KeySettings = if ($settings.Count -gt 0) { $settings -join '; ' } else { '' }
        }
    }

    $rows = @()
    $meetingCount = 0
    $messagingCount = 0
    $callingCount = 0

    Write-Host "Retrieving Teams policies..." -ForegroundColor Cyan

    $meetFailed = $msgFailed = $callFailed = $false
    $meetingPolicies = @(Invoke-M365Read -Source 'Teams toplantı ilkeleri' -Failed ([ref]$meetFailed) -ScriptBlock { Get-CsTeamsMeetingPolicy })
    $meetingCount = if ($meetFailed) { 'Okunamadı' } else { $meetingPolicies.Count }
    foreach ($p in $meetingPolicies) {
        $rows += New-M365TeamsPolicyRow -PolicyType 'Toplantı' -Policy $p -Properties @('AllowAnonymousUsersToJoinMeeting', 'AutoAdmittedUsers', 'AllowCloudRecording', 'AllowExternalParticipantGiveRequestControl', 'AllowTranscription')
    }

    $messagingPolicies = @(Invoke-M365Read -Source 'Teams mesajlaşma ilkeleri' -Failed ([ref]$msgFailed) -ScriptBlock { Get-CsTeamsMessagingPolicy })
    $messagingCount = if ($msgFailed) { 'Okunamadı' } else { $messagingPolicies.Count }
    foreach ($p in $messagingPolicies) {
        $rows += New-M365TeamsPolicyRow -PolicyType 'Mesajlaşma' -Policy $p -Properties @('AllowUserChat', 'AllowUserEditMessage', 'AllowUserDeleteMessage', 'AllowGiphy', 'AllowMemes')
    }

    $callingPolicies = @(Invoke-M365Read -Source 'Teams arama ilkeleri' -Failed ([ref]$callFailed) -ScriptBlock { Get-CsTeamsCallingPolicy })
    $callingCount = if ($callFailed) { 'Okunamadı' } else { $callingPolicies.Count }
    foreach ($p in $callingPolicies) {
        $rows += New-M365TeamsPolicyRow -PolicyType 'Arama' -Policy $p -Properties @('AllowPrivateCalling', 'AllowVoicemail', 'AllowCallGroups', 'AllowDelegation')
    }

    Write-Host "Found $($rows.Count) policy record(s).`n" -ForegroundColor Green

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ MeetingCount = $meetingCount; MessagingCount = $messagingCount; CallingCount = $callingCount })
}
