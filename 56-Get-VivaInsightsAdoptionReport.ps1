<#
====================================================================================
Script Name: 56-Get-VivaInsightsAdoptionReport.ps1
Description: Microsoft 365 collaboration and adoption analytics (Viva Insights style)
Version: 2.0 - Production Ready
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
    [int]$DaysBack = 30,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeWellbeingMetrics,

    [Parameter(Mandatory=$false)]
    [switch]$DetailedAnalytics,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1,100)]
    [int]$TopUsers = 10,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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
Write-Host "Microsoft Viva Insights Adoption Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Analytics.Read','Reports.Read.All','User.Read.All')
    Write-Host ""
}
catch {
    Write-Host "Failed: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

function ConvertTo-M365Number {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return [long]0 }
    $n = [long]0
    if ([long]::TryParse([string]$Value, [ref]$n)) { return $n }
    $d = [double]0
    if ([double]::TryParse([string]$Value, [ref]$d)) { return [long]$d }
    return [long]0
}

$script:Results = @()
$totalUsers = 0
$activeUsers = 0
$highCollaborators = 0

Write-Host "Retrieving collaboration and activity data..." -ForegroundColor Cyan

try {
    $period = if ($DaysBack -le 7) { "D7" } elseif ($DaysBack -le 30) { "D30" } elseif ($DaysBack -le 90) { "D90" } else { "D180" }
    $uri = "https://graph.microsoft.com/v1.0/reports/getOffice365ActiveUserDetail(period='$period')"

    Write-Host "Retrieving user activity data ($period)..." -ForegroundColor Cyan

    $response = Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
    $activityData = @($response | ConvertFrom-Csv)
    $totalUsers = $activityData.Count

    if ($totalUsers -gt 0) {
        Write-Host "Found $totalUsers user(s). Processing engagement metrics...`n" -ForegroundColor Green
    }

    $progressCounter = 0

    foreach ($user in $activityData) {
        $progressCounter++

        if ($progressCounter % 50 -eq 0 -and $totalUsers -gt 0) {
            Write-Progress -Activity "Processing User Engagement" -Status "User $progressCounter of $totalUsers" -PercentComplete (($progressCounter / $totalUsers) * 100)
        }

        # Determine active licenses
        $isActive = $false
        $activeLicenses = @()

        if ((Get-M365PropValue $user 'Has Exchange License') -eq 'Yes') { $activeLicenses += "Exchange"; $isActive = $true }
        if ((Get-M365PropValue $user 'Has OneDrive License') -eq 'Yes') { $activeLicenses += "OneDrive"; $isActive = $true }
        if ((Get-M365PropValue $user 'Has SharePoint License') -eq 'Yes') { $activeLicenses += "SharePoint"; $isActive = $true }
        if ((Get-M365PropValue $user 'Has Teams License') -eq 'Yes') { $activeLicenses += "Teams"; $isActive = $true }

        if ($isActive) { $activeUsers++ }

        # Engagement metrics
        $teamsMeetingCount = ConvertTo-M365Number (Get-M365PropValue $user 'Teams Meeting Count')
        $emailsSent = ConvertTo-M365Number (Get-M365PropValue $user 'Exchange Send Count')
        $teamsMessages = ConvertTo-M365Number (Get-M365PropValue $user 'Teams Chat Message Count')

        # Meeting hours estimation (avg 30 min per meeting)
        $meetingHours = [math]::Round($teamsMeetingCount * 0.5, 1)

        # Collaboration score (weighted formula)
        $collaborationScore = [math]::Round(
            ($meetingHours * 2) +
            ($emailsSent / 10) +
            ($teamsMessages / 20),
            1
        )

        if ($collaborationScore -gt 50) { $highCollaborators++ }

        # Optional wellbeing estimates (derived, not Viva Insights API data)
        $focusHours = 0
        $afterHoursWork = 0
        $wellbeingScore = 0
        $burnoutRisk = "Low"

        if ($IncludeWellbeingMetrics) {
            $focusHours = [math]::Round(40 - $meetingHours, 1)
            if ($focusHours -lt 0) { $focusHours = 0 }

            $afterHoursWork = [math]::Round($emailsSent * 0.15, 1)

            $wellbeingScore = [math]::Round(100 - ($afterHoursWork * 2) - (($meetingHours - 20) * 0.5), 0)
            if ($wellbeingScore -lt 0) { $wellbeingScore = 0 }
            if ($wellbeingScore -gt 100) { $wellbeingScore = 100 }

            if ($wellbeingScore -lt 50 -or $meetingHours -gt 30) { $burnoutRisk = "High" }
            elseif ($wellbeingScore -lt 70 -or $meetingHours -gt 25) { $burnoutRisk = "Medium" }
        }

        # Engagement level
        $engagementLevel = "Low"
        if ($collaborationScore -gt 50) { $engagementLevel = "High" }
        elseif ($collaborationScore -gt 25) { $engagementLevel = "Medium" }

        $script:Results += [PSCustomObject]@{
            UserPrincipalName = Get-M365PropValue $user 'User Principal Name'
            DisplayName = Get-M365PropValue $user 'Display Name'
            IsActive = $isActive
            ActiveLicenses = ($activeLicenses -join ", ")
            TeamsMeetingCount = $teamsMeetingCount
            MeetingHours = $meetingHours
            EmailsSent = $emailsSent
            TeamsMessages = $teamsMessages
            CollaborationScore = $collaborationScore
            EngagementLevel = $engagementLevel
            FocusHours = $focusHours
            AfterHoursWork = $afterHoursWork
            WellbeingScore = $wellbeingScore
            BurnoutRisk = $burnoutRisk
            LastActivityDate = Get-M365PropValue $user 'Last Activity Date'
            ReportPeriodDays = $DaysBack
        }
    }

    Write-Progress -Activity "Processing User Engagement" -Completed
}
catch {
    Write-Host "Error retrieving activity data: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Ensure you have appropriate licensing and permissions.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    exit 1
}

if ($script:Results.Count -gt 0) {
    $avgCollaboration = [math]::Round((($script:Results | Measure-Object -Property CollaborationScore -Average).Average), 1)
    $avgMeetingHours = [math]::Round((($script:Results | Measure-Object -Property MeetingHours -Average).Average), 1)

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Viva Insights Adoption Summary:" -ForegroundColor Green
    Write-Host "  Total Users Analyzed: $totalUsers" -ForegroundColor White
    Write-Host "  Active Users: $activeUsers" -ForegroundColor Green
    Write-Host "  High Collaborators: $highCollaborators" -ForegroundColor Cyan
    Write-Host "  Average Collaboration Score: $avgCollaboration" -ForegroundColor White
    Write-Host "  Average Meeting Hours: $avgMeetingHours" -ForegroundColor Yellow

    $vivaCols = @(
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='IsActive'; Label='Etkin' },
        @{ Name='ActiveLicenses'; Label='Etkin lisanslar' },
        @{ Name='TeamsMeetingCount'; Label='Teams toplantı sayısı' },
        @{ Name='MeetingHours'; Label='Toplantı saati' },
        @{ Name='EmailsSent'; Label='Gönderilen e-posta' },
        @{ Name='TeamsMessages'; Label='Teams mesajı' },
        @{ Name='CollaborationScore'; Label='İş birliği puanı' },
        @{ Name='EngagementLevel'; Label='Etkileşim düzeyi' },
        @{ Name='LastActivityDate'; Label='Son etkinlik' },
        @{ Name='ReportPeriodDays'; Label='Dönem (gün)' }
    )
    if ($IncludeWellbeingMetrics) {
        $vivaCols += @{ Name='FocusHours'; Label='Odak saati (tahmini)' }
        $vivaCols += @{ Name='AfterHoursWork'; Label='Mesai dışı (tahmini)' }
        $vivaCols += @{ Name='WellbeingScore'; Label='İyilik puanı (tahmini)' }
        $vivaCols += @{ Name='BurnoutRisk'; Label='Tükenmişlik riski (tahmini)' }
    }

    $vivaSummary = @(
        @{ Label='Kullanıcı'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeUsers; Tone='ok' },
        @{ Label='Yüksek etkileşim'; Value=$highCollaborators; Tone='info' },
        @{ Label='Ort. iş birliği'; Value=$avgCollaboration; Tone='info' }
    )
    $vivaNotes = @(
        'İş birliği puanı ve etkileşim düzeyi, Microsoft 365 kullanım raporlarındaki e-posta/toplantı/mesaj sayılarından türetilir.',
        'Odak saati, mesai dışı çalışma ve iyilik puanı tahmini değerlerdir; Viva Insights API verisi değildir ve karar için tek başına kullanılmamalıdır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Viva Insights Benimseme Raporu' `
        -Subtitle "İş birliği ve etkileşim analizi — $period dönemi" `
        -BaseName 'Viva_Benimseme' `
        -Columns $vivaCols -Summary $vivaSummary -Notes $vivaNotes `
        -BadgeRules @{ EngagementLevel = @{ 'High' = 'ok'; 'Medium' = 'info'; 'Low' = 'warn' }; IsActive = @{ 'True' = 'ok'; 'False' = 'warn' }; BurnoutRisk = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Low' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No activity data found for the specified period." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
