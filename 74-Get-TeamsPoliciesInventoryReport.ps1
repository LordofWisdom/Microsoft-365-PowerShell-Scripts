<#
====================================================================================
Script Name: 74-Get-TeamsPoliciesInventoryReport.ps1
Description: Microsoft Teams meeting, messaging and calling policy inventory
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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Teams Policies Inventory" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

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

$script:Results = @()
$meetingCount = 0
$messagingCount = 0
$callingCount = 0

Write-Host "Retrieving Teams policies..." -ForegroundColor Cyan

try {
    $meetFailed = $msgFailed = $callFailed = $false
    $meetingPolicies = @(Invoke-M365Read -Source 'Teams toplantı ilkeleri' -Failed ([ref]$meetFailed) -ScriptBlock { Get-CsTeamsMeetingPolicy })
    $meetingCount = if ($meetFailed) { 'Okunamadı' } else { $meetingPolicies.Count }
    foreach ($p in $meetingPolicies) {
        $script:Results += New-M365TeamsPolicyRow -PolicyType 'Toplantı' -Policy $p -Properties @('AllowAnonymousUsersToJoinMeeting', 'AutoAdmittedUsers', 'AllowCloudRecording', 'AllowExternalParticipantGiveRequestControl', 'AllowTranscription')
    }

    $messagingPolicies = @(Invoke-M365Read -Source 'Teams mesajlaşma ilkeleri' -Failed ([ref]$msgFailed) -ScriptBlock { Get-CsTeamsMessagingPolicy })
    $messagingCount = if ($msgFailed) { 'Okunamadı' } else { $messagingPolicies.Count }
    foreach ($p in $messagingPolicies) {
        $script:Results += New-M365TeamsPolicyRow -PolicyType 'Mesajlaşma' -Policy $p -Properties @('AllowUserChat', 'AllowUserEditMessage', 'AllowUserDeleteMessage', 'AllowGiphy', 'AllowMemes')
    }

    $callingPolicies = @(Invoke-M365Read -Source 'Teams arama ilkeleri' -Failed ([ref]$callFailed) -ScriptBlock { Get-CsTeamsCallingPolicy })
    $callingCount = if ($callFailed) { 'Okunamadı' } else { $callingPolicies.Count }
    foreach ($p in $callingPolicies) {
        $script:Results += New-M365TeamsPolicyRow -PolicyType 'Arama' -Policy $p -Properties @('AllowPrivateCalling', 'AllowVoicemail', 'AllowCallGroups', 'AllowDelegation')
    }

    Write-Host "Found $($script:Results.Count) policy record(s).`n" -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving Teams policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Teams policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Policies Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Meeting: $meetingCount" -ForegroundColor White
    Write-Host "  Messaging: $messagingCount" -ForegroundColor White
    Write-Host "  Calling: $callingCount" -ForegroundColor White

    $teamPolCols = @(
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='Identity'; Label='Kimlik' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='KeySettings'; Label='Önemli ayarlar' }
    )
    $teamPolSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Toplantı'; Value=$meetingCount; Tone='info' },
        @{ Label='Mesajlaşma'; Value=$messagingCount; Tone='info' },
        @{ Label='Arama'; Value=$callingCount; Tone='info' }
    )
    $teamPolNotes = @(
        'Teams ilkeleri kullanıcı/gruplara atanır; atanmamış kullanıcılar Global (Org-wide default) ilkeyi kullanır.',
        'Anonim katılım, dış katılımcı kontrolü ve kayıt gibi ayarları kurumsal politikaya göre gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams İlkeleri Envanteri' `
        -Subtitle 'Toplantı, mesajlaşma ve arama ilkeleri' `
        -BaseName 'Teams_Ilkeleri' `
        -Columns $teamPolCols -Summary $teamPolSummary -Notes $teamPolNotes `
        -BadgeRules @{ PolicyType = @{ 'Toplantı' = 'info'; 'Mesajlaşma' = 'info'; 'Arama' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Teams policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
