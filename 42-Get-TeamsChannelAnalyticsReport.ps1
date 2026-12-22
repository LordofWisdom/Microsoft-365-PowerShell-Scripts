<#
====================================================================================
Script Name: 42-Get-TeamsChannelAnalyticsReport.ps1
Description: Microsoft Teams channel inventory and engagement analytics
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
    [string]$TeamName,

    [Parameter(Mandatory=$false)]
    [switch]$PrivateChannelsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeMemberCounts,

    [Parameter(Mandatory=$false)]
    [int]$MinimumMembers,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Teams Channel Analytics Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve teams and channels
Write-Host "Retrieving Teams channels..." -ForegroundColor Cyan
$script:Results = @()
$totalChannels = 0
$privateChannels = 0
$teamCount = 0

try {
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
                $script:Results += [PSCustomObject]@{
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

                $script:Results += [PSCustomObject]@{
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
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Channel Summary:" -ForegroundColor Green
    Write-Host "  Total Teams: $teamCount" -ForegroundColor White
    Write-Host "  Total Channels: $totalChannels" -ForegroundColor White
    Write-Host "  Private Channels: $privateChannels" -ForegroundColor Yellow
    Write-Host "  Standard Channels: $($totalChannels - $privateChannels)" -ForegroundColor Green

    $chCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='TeamId'; Label='Ekip kimliği' },
        @{ Name='ChannelName'; Label='Kanal adı' },
        @{ Name='ChannelType'; Label='Kanal türü' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='IsPrivate'; Label='Özel kanal' },
        @{ Name='ChannelId'; Label='Kanal kimliği' }
    )
    $chSummary = @(
        @{ Label='Ekip'; Value=$teamCount },
        @{ Label='Kanal'; Value=$totalChannels; Tone='info' },
        @{ Label='Özel kanal'; Value=$privateChannels; Tone=$(if ($privateChannels -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Standart kanal'; Value=($totalChannels - $privateChannels); Tone='ok' }
    )
    $chNotes = @(
        'Özel kanalların üyeliklerini düzenli gözden geçirin; gereksiz özel kanallar erişim karmaşası yaratır.',
        'Üye sayısı yalnızca -IncludeMemberCounts ile ve özel/ paylaşılan kanallar için toplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Kanal Analizi Raporu' `
        -Subtitle 'Ekip kanalları, türleri ve üye sayıları' `
        -BaseName 'Teams_Kanal_Analizi' `
        -Columns $chCols -Summary $chSummary -Notes $chNotes `
        -BadgeRules @{ ChannelType = @{ 'Standard' = 'info'; 'Private' = 'warn'; 'Shared' = 'warn' }; IsPrivate = @{ 'True' = 'warn'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No channels found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
