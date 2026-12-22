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

# Ilke alanlari metin degil, Name / Authority tasiyan nesnedir. Bos deger = dogrudan atama yok.
function Get-TeamsPolicyName {
    param($Policy)
    if ($null -eq $Policy) { return '' }
    $name = [string](Get-M365PropValue $Policy 'Name')
    if ($name) { return $name }
    return [string]$Policy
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

        # TelephoneNumbers: numara ve atama kategorisi (Primary / Private / Alternate) nesneleri.
        $numbers = @(Get-M365PropValue $u 'TelephoneNumbers' | Where-Object { $null -ne $_ } | ForEach-Object {
            $number = [string](Get-M365PropValue $_ 'TelephoneNumber')
            $category = [string](Get-M365PropValue $_ 'AssignmentCategory')
            if ($number -and $category) { "$number ($category)" } elseif ($number) { $number }
        })

        if ($EnterpriseVoiceOnly -and -not $voiceEnabled) { continue }
        # Varsayılan: sesle ilgili en az bir alan dolu olanları getir
        if (-not $EnterpriseVoiceOnly -and -not $voiceEnabled -and -not $lineUri -and $numbers.Count -eq 0) { continue }

        $dept = [string](Get-M365PropValue $u 'Department')
        if ($Department -and $dept -notlike "*$Department*") { continue }

        $script:Results += [PSCustomObject]@{
            UserPrincipalName = Get-M365PropValue $u 'UserPrincipalName'
            DisplayName = Get-M365PropValue $u 'DisplayName'
            Department = $dept
            EnterpriseVoiceEnabled = $voiceEnabled
            LineURI = $lineUri
            PhoneNumber = $numbers -join '; '
            OnlineVoiceRoutingPolicy = Get-TeamsPolicyName (Get-M365PropValue $u 'OnlineVoiceRoutingPolicy')
            TeamsCallingPolicy = Get-TeamsPolicyName (Get-M365PropValue $u 'TeamsCallingPolicy')
            TenantDialPlan = Get-TeamsPolicyName (Get-M365PropValue $u 'TenantDialPlan')
            ObjectId = Get-M365PropValue $u 'Identity'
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
    $lineCount = @($script:Results | Where-Object { $_.LineURI }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Voice Calling Summary:" -ForegroundColor Green
    Write-Host "  Voice-enabled users: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enterprise Voice: $evCount" -ForegroundColor White
    Write-Host "  With Line URI: $lineCount" -ForegroundColor White

    $vcCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı adı (UPN)' },
        @{ Name='Department'; Label='Departman' },
        @{ Name='EnterpriseVoiceEnabled'; Label='Kurumsal ses' },
        @{ Name='LineURI'; Label='Hat URI' },
        @{ Name='PhoneNumber'; Label='Atanan numaralar' },
        @{ Name='OnlineVoiceRoutingPolicy'; Label='Ses yönlendirme ilkesi' },
        @{ Name='TeamsCallingPolicy'; Label='Arama ilkesi' },
        @{ Name='TenantDialPlan'; Label='Kiracı arama planı' },
        @{ Name='ObjectId'; Label='Nesne kimliği' }
    )
    $vcSummary = @(
        @{ Label='Sesli kullanıcı'; Value=$script:Results.Count },
        @{ Label='Kurumsal ses'; Value=$evCount; Tone='info' },
        @{ Label='Hat URI'; Value=$lineCount; Tone='ok' }
    )
    $vcNotes = @(
        'Enterprise Voice kullanıcıları için arama ilkesi, yönlendirme ilkesi ve arama planı atamalarını düzenli kontrol edin.',
        'Hat URI atanmamış kurumsal ses kullanıcıları arama yapamayabilir; atamaları gözden geçirin.',
        'Boş ilke alanı, kullanıcıya doğrudan ilke atanmadığını (kurum varsayılanının geçerli olduğunu) gösterir. Sesli mesaj durumu Get-CsOnlineUser çıktısından kaldırıldığı için raporda yoktur.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Sesli Arama Raporu' `
        -Subtitle 'Kurumsal ses, hat ve arama ilkesi atamaları' `
        -BaseName 'Teams_Sesli_Arama' `
        -Columns $vcCols -Summary $vcSummary -Notes $vcNotes `
        -BadgeRules @{
            EnterpriseVoiceEnabled = @{ 'True' = 'ok'; 'False' = '' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No voice-enabled users found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
if ($Disconnect -and (Get-Command Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue)) {
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
}
Write-Host "Completed.`n" -ForegroundColor Green
