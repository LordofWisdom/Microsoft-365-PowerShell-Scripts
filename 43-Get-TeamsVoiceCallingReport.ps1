<#
====================================================================================
Script Name: 43-Get-TeamsVoiceCallingReport.ps1
Description: Teams sesli arama yetenekli kullanıcılar ve arama yapılandırması
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• MicrosoftTeams modülü
• Uygun Teams yönetici izinleri (Get-CsOnlineUser)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca kurumsal ses (Enterprise Voice) etkin kullanıcılar")]
    [switch]$EnterpriseVoiceOnly,

    [Parameter(Mandatory=$false, HelpMessage="Belirli bir departman (contains)")]
    [string]$Department,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Microsoft Teams oturumunu kapat")]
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
Write-Host "Microsoft Teams Voice Calling Report" -ForegroundColor Green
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

Write-Host "Retrieving voice-enabled users..." -ForegroundColor Cyan
$script:Results = @()

try {
    $users = @(Get-CsOnlineUser)
    Write-Host "Found $($users.Count) Teams user(s). Filtering voice data...`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($u in $users) {
        $progressCounter++
        if ($users.Count -gt 0) {
            Write-Progress -Activity "Processing Users" -Status "User $progressCounter of $($users.Count)" -PercentComplete (($progressCounter / $users.Count) * 100)
        }

        $voiceEnabled = [bool](Get-M365PropValue $u 'EnterpriseVoiceEnabled')
        $lineUri = [string](Get-M365PropValue $u 'LineURI')
        $hostedVoiceMail = [bool](Get-M365PropValue $u 'HostedVoiceMail')

        if ($EnterpriseVoiceOnly -and -not $voiceEnabled) { continue }
        # Varsayılan: sesle ilgili en az bir alan dolu olanları getir
        if (-not $EnterpriseVoiceOnly -and -not $voiceEnabled -and -not $lineUri -and -not $hostedVoiceMail) { continue }

        $dept = [string](Get-M365PropValue $u 'Department')
        if ($Department -and $dept -notlike "*$Department*") { continue }

        $script:Results += [PSCustomObject]@{
            UserPrincipalName = Get-M365PropValue $u 'UserPrincipalName'
            DisplayName = Get-M365PropValue $u 'DisplayName'
            Department = $dept
            EnterpriseVoiceEnabled = $voiceEnabled
            HostedVoiceMail = $hostedVoiceMail
            LineURI = $lineUri
            PhoneNumber = Get-M365PropValue $u 'TelephoneNumber'
            OnlineVoiceRoutingPolicy = Get-M365PropValue $u 'OnlineVoiceRoutingPolicy'
            TeamsCallingPolicy = Get-M365PropValue $u 'TeamsCallingPolicy'
            DialPlan = Get-M365PropValue $u 'DialPlan'
            TenantDialPlan = Get-M365PropValue $u 'TenantDialPlan'
            ObjectId = Get-M365PropValue $u 'ObjectId'
        }
    }

    Write-Progress -Activity "Processing Users" -Completed
}
catch {
    Write-Host "Error retrieving voice users: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving voice users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $evCount = @($script:Results | Where-Object { $_.EnterpriseVoiceEnabled }).Count
    $vmCount = @($script:Results | Where-Object { $_.HostedVoiceMail }).Count
    $lineCount = @($script:Results | Where-Object { $_.LineURI }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Voice Calling Summary:" -ForegroundColor Green
    Write-Host "  Voice-enabled users: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enterprise Voice: $evCount" -ForegroundColor White
    Write-Host "  Hosted Voice Mail: $vmCount" -ForegroundColor White
    Write-Host "  With Line URI: $lineCount" -ForegroundColor White

    $vcCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı adı (UPN)' },
        @{ Name='Department'; Label='Departman' },
        @{ Name='EnterpriseVoiceEnabled'; Label='Kurumsal ses' },
        @{ Name='HostedVoiceMail'; Label='Sesli mesaj' },
        @{ Name='LineURI'; Label='Hat URI' },
        @{ Name='PhoneNumber'; Label='Telefon' },
        @{ Name='OnlineVoiceRoutingPolicy'; Label='Ses yönlendirme ilkesi' },
        @{ Name='TeamsCallingPolicy'; Label='Arama ilkesi' },
        @{ Name='DialPlan'; Label='Arama planı' },
        @{ Name='TenantDialPlan'; Label='Kiracı arama planı' },
        @{ Name='ObjectId'; Label='Nesne kimliği' }
    )
    $vcSummary = @(
        @{ Label='Sesli kullanıcı'; Value=$script:Results.Count },
        @{ Label='Kurumsal ses'; Value=$evCount; Tone='info' },
        @{ Label='Sesli mesaj'; Value=$vmCount; Tone='info' },
        @{ Label='Hat URI'; Value=$lineCount; Tone='ok' }
    )
    $vcNotes = @(
        'Enterprise Voice kullanıcıları için arama ilkesi, yönlendirme ilkesi ve arama planı atamalarını düzenli kontrol edin.',
        'Hat URI atanmamış kurumsal ses kullanıcıları arama yapamayabilir; atamaları gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Sesli Arama Raporu' `
        -Subtitle 'Kurumsal ses, hat ve arama ilkesi atamaları' `
        -BaseName 'Teams_Sesli_Arama' `
        -Columns $vcCols -Summary $vcSummary -Notes $vcNotes `
        -BadgeRules @{
            EnterpriseVoiceEnabled = @{ 'True' = 'ok'; 'False' = '' }
            HostedVoiceMail = @{ 'True' = 'info'; 'False' = '' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No voice-enabled users found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
if ($Disconnect -and (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue)) {
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
Write-Host "Completed.`n" -ForegroundColor Green
