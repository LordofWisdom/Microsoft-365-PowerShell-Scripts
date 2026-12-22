function Get-M365VivaAdoption {
    <#
    .SYNOPSIS
        Kullanici etkinligi raporundan is birligi ve etkilesim olcutlerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Reports.Read.All'
        Kisi bazinda iyilik veya tukenmislik tahmini uretmez.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalUsers, ActiveUsers, HighCollaborators, Period.
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 3650)][int]$DaysBack = 30
    )
    Clear-M365ReadError
    function ConvertTo-M365Number {
        param($Value)
        if ($null -eq $Value -or "$Value" -eq '') { return [long]0 }
        $n = [long]0
        if ([long]::TryParse([string]$Value, [ref]$n)) { return $n }
        $d = [double]0
        if ([double]::TryParse([string]$Value, [ref]$d)) { return [long]$d }
        return [long]0
    }

    $rows = @()
    $totalUsers = 0
    $activeUsers = 0
    $highCollaborators = 0

    Write-Host "Retrieving collaboration and activity data..." -ForegroundColor Cyan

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

        $rows += [PSCustomObject]@{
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

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TotalUsers = $totalUsers; ActiveUsers = $activeUsers; HighCollaborators = $highCollaborators; Period = $period })
}
