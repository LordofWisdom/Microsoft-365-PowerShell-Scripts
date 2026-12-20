<#
====================================================================================
Script Name: 56-Get-VivaInsightsAdoptionReport.ps1
Description: Microsoft 365 collaboration and adoption analytics (Viva Insights style)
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
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 30,

    [Parameter(Mandatory=$false, HelpMessage="KALDIRILDI: kişi bazlı iyilik/tükenmişlik tahmini artık üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$IncludeWellbeingMetrics,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ek analiz üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$DetailedAnalytics,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: kişi sıralaması üretilmez (gizlilik, D-006; geriye uyumluluk için kabul edilir)")]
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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    DetailedAnalytics = 'Ek analiz üretilmez; rapor her zaman aynı kullanım sütunlarını içerir.'
    TopUsers          = 'En etkin kişi sıralaması üretilmez (kişi bazlı değerlendirme, gizlilik kararı D-006).'
})

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft Viva Insights Adoption Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

if ($IncludeWellbeingMetrics) {
    # Eski surum her calisan icin sabit katsayilarla "iyilik puani" ve "tukenmislik riski"
    # TAHMIN ediyordu. Bu, bilimsel dayanagi olmayan kisi bazli saglik/performans cikarimidir
    # (KVKK/GDPR olculuk ilkesi). Microsoft Viva Insights da bireysel veriyi yalnizca
    # calisanin kendisine gosterir. Bu nedenle ozellik kaldirildi.
    Write-Host "WARNING: -IncludeWellbeingMetrics is no longer supported and is ignored." -ForegroundColor Yellow
    Write-Host "  Per-user wellbeing/burnout estimates were removed for privacy (KVKK/GDPR).`n" -ForegroundColor Yellow
}

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Analytics.Read','Reports.Read.All','User.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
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
    Stop-M365Script -Message "Error retrieving activity data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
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

    $vivaSummary = @(
        @{ Label='Kullanıcı'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeUsers; Tone='ok' },
        @{ Label='Yüksek etkileşim'; Value=$highCollaborators; Tone='info' },
        @{ Label='Ort. iş birliği'; Value=$avgCollaboration; Tone='info' }
    )
    $vivaNotes = @(
        'İş birliği puanı ve etkileşim düzeyi, Microsoft 365 kullanım raporlarındaki e-posta/toplantı/mesaj sayılarından türetilir.',
        'Bu rapor Viva Insights API verisi kullanmaz. Kişi bazında iyilik/tükenmişlik tahmini, kişisel veri ve ölçülülük (KVKK/GDPR) gereği raporlanmaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Viva Insights Benimseme Raporu' `
        -Subtitle "İş birliği ve etkileşim analizi — $period dönemi" `
        -BaseName 'Viva_Benimseme' `
        -Columns $vivaCols -Summary $vivaSummary -Notes $vivaNotes `
        -BadgeRules @{ EngagementLevel = @{ 'High' = 'ok'; 'Medium' = 'info'; 'Low' = 'warn' }; IsActive = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No activity data found for the specified period." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
