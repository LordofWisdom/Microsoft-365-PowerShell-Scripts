<#
====================================================================================
Script Name: 19-Get-M365TeamsExternalAccessReport.ps1
Description: Microsoft Teams external access and guest configuration report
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
    [switch]$TeamsWithGuestsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$ShowPolicyDetails,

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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Teams External Access Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Teams
Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving Teams external access configuration..." -ForegroundColor Cyan
$results = @()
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

try {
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

            $results += [PSCustomObject]@{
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
}
catch {
    Write-Host "Error retrieving Teams data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Teams data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    $totalGuests = ($results | Measure-Object -Property GuestCount -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams External Access Summary:" -ForegroundColor Green
    Write-Host "  Total Teams Analyzed: $($results.Count)" -ForegroundColor White
    Write-Host "  Teams with Guest Members: $teamsWithGuests" -ForegroundColor Yellow
    Write-Host "  Total Guest Users: $totalGuests" -ForegroundColor White

    if ($ShowPolicyDetails) {
        Write-Host "`n  Tenant-Level External Access Settings:" -ForegroundColor Cyan
        Write-Host "    External Access Enabled: $externalAccessEnabled" -ForegroundColor White
        Write-Host "    Guest Messaging Enabled: $guestMessagingEnabled" -ForegroundColor White
        Write-Host "    Guest Calling Enabled: $guestCallingEnabled" -ForegroundColor White
    }

    $extCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='TeamVisibility'; Label='Görünürlük' },
        @{ Name='GuestCount'; Label='Konuk sayısı' },
        @{ Name='HasGuests'; Label='Konuk var' },
        @{ Name='GuestUsers'; Label='Konuk kullanıcılar' },
        @{ Name='TotalMembers'; Label='Toplam üye' },
        @{ Name='ExternalAccessEnabled'; Label='Harici erişim etkin' },
        @{ Name='AllowedDomains'; Label='İzinli alan adları' },
        @{ Name='BlockedDomains'; Label='Engelli alan adları' },
        @{ Name='GuestMessagingEnabled'; Label='Konuk mesajlaşma' },
        @{ Name='GuestCallingEnabled'; Label='Konuk arama' },
        @{ Name='GuestMeetingEnabled'; Label='Konuk toplantı' },
        @{ Name='GroupId'; Label='Grup kimliği' }
    )
    $extSummary = @(
        @{ Label='Ekip'; Value=$results.Count },
        @{ Label='Konuklu ekip'; Value=$teamsWithGuests; Tone=$(if ($teamsWithGuests -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Toplam konuk'; Value=$totalGuests; Tone='info' },
        @{ Label='Harici erişim'; Value=$externalAccessEnabled; Tone=$(if ($extFailed) { 'warn' } elseif ($externalAccessEnabled) { 'ok' } else { 'info' }) }
    )
    $extNotes = @(
        'Konuk erişimini ve harici federasyon ayarlarını kurumsal güvenlik politikasına göre düzenli gözden geçirin.',
        'İzinli/engelli alan adı listeleri kiracı genelindedir ve her satırda aynı değeri gösterir.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft Teams Harici Erişim Raporu' `
        -Subtitle 'Konuk erişimi ve kiracı düzeyinde federasyon ayarları' `
        -BaseName 'Teams_Harici_Erisim' `
        -Columns $extCols -Summary $extSummary -Notes $extNotes `
        -BadgeRules @{ HasGuests = @{ 'True' = 'warn'; 'False' = 'ok' }; ExternalAccessEnabled = @{ 'True' = 'ok'; 'False' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No teams found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
