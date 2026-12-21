<#
====================================================================================
Script Name: 18-Get-M365TeamsLifecycleReport.ps1
Description: Microsoft Teams lifecycle, ownership and membership report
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
    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ekip etkinlik verisi okunmaz (geriye uyumluluk için kabul edilir)")]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$ArchivedOnly,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    InactiveDays = 'Bu rapor ekip etkinlik verisi (son etkinlik tarihi) okumaz; hareketsiz ekipler belirlenmez. Durum yalnızca arşiv ve sahip bilgisinden gelir.'
})

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Teams Lifecycle Report" -ForegroundColor Green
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

# Retrieve Teams
Write-Host "Retrieving Microsoft Teams..." -ForegroundColor Cyan
$results = @()
$archivedCount = 0
$orphanedCount = 0
$activeCount = 0

try {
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

            # Calculate team age
            $createdRaw = Get-M365PropValue $team 'CreatedDateTime'
            $teamAgeDays = if ($createdRaw) {
                (New-TimeSpan -Start $createdRaw -End (Get-Date)).Days
            } else {
                "Unknown"
            }

            $results += [PSCustomObject]@{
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
                CreatedDateTime = $createdRaw
                TeamAgeDays = $teamAgeDays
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
}
catch {
    Write-Host "Error retrieving teams: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving teams: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    $avgSize = [math]::Round((($results | Measure-Object -Property TotalUsers -Average).Average), 2)
    $ageValues = @($results | Where-Object { $_.TeamAgeDays -ne 'Unknown' } | ForEach-Object { [double]$_.TeamAgeDays })
    $avgAge = if ($ageValues.Count -gt 0) { [math]::Round(($ageValues | Measure-Object -Average).Average, 0) } else { 0 }

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Lifecycle Summary:" -ForegroundColor Green
    Write-Host "  Total Teams: $($results.Count)" -ForegroundColor White
    Write-Host "  Active Teams: $activeCount" -ForegroundColor Green
    Write-Host "  Archived Teams: $archivedCount" -ForegroundColor Yellow
    Write-Host "  Orphaned Teams (No Owners): $orphanedCount" -ForegroundColor Red
    Write-Host "  Average Team Size: $avgSize users" -ForegroundColor White
    Write-Host "  Average Team Age: $avgAge days" -ForegroundColor White

    if ($orphanedCount -gt 0) {
        Write-Host "`nWARNING: $orphanedCount orphaned team(s) detected without owners!" -ForegroundColor Red
    }

    $teamCols = @(
        @{ Name='TeamName'; Label='Ekip adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='Visibility'; Label='Görünürlük' },
        @{ Name='Archived'; Label='Arşivli' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='OwnerCount'; Label='Sahip sayısı' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='GuestCount'; Label='Konuk sayısı' },
        @{ Name='TotalUsers'; Label='Toplam kullanıcı' },
        @{ Name='ChannelCount'; Label='Kanal sayısı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='TeamAgeDays'; Label='Ekip yaşı (gün)' },
        @{ Name='MailNickName'; Label='Posta takma adı' },
        @{ Name='Classification'; Label='Sınıflandırma' },
        @{ Name='GroupId'; Label='Grup kimliği' },
        @{ Name='Status'; Label='Durum' }
    )
    $teamSummary = @(
        @{ Label='Ekip'; Value=$results.Count },
        @{ Label='Etkin'; Value=$activeCount; Tone='ok' },
        @{ Label='Arşivli'; Value=$archivedCount; Tone='info' },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $teamNotes = @(
        'Sahipsiz ekiplere en kısa sürede sahip atayın; arşivlenmiş ekipleri kullanım durumuna göre gözden geçirin.',
        'Ekip yaşı yalnızca oluşturulma tarihi erişilebilen ekipler için hesaplanır.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft Teams Yaşam Döngüsü Raporu' `
        -Subtitle 'Ekipler, sahiplik, üyelik ve arşiv durumu' `
        -BaseName 'Teams_Yasam_Dongusu' `
        -Columns $teamCols -Summary $teamSummary -Notes $teamNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'ok'; 'Archived' = 'info'; 'Orphaned' = 'bad' }; IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; Archived = @{ 'True' = 'info'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No teams found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
