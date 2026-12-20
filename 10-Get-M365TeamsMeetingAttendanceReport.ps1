<#
====================================================================================
Script Name: 10-Get-M365TeamsMeetingAttendanceReport.ps1
Description: Teams toplantı/çağrı kayıtları (callRecords) katılım raporu
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)
• Graph izni: CallRecords.Read.All (Microsoft 365 E5 / Teams Premium gerekir)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),

    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca bu düzenleyicinin toplantıları (e-posta veya görünen ad)")]
    [string]$OrganizerEmail,

    [Parameter(Mandatory=$false)]
    [switch]$ExternalParticipantsOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 1440)]
    [int]$MinimumDurationMinutes,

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

# Validate date range
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date cannot be after end date."
}

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Teams Meeting Attendance Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# GET /communications/callRecords YALNIZCA uygulama (application) izniyle calisir;
# delegated (kullanici) oturumu Microsoft tarafindan desteklenmez.
# Bu nedenle etkilesimli Connect-MgGraph -Scopes denenmez; once app-only oturum aranir.
# https://learn.microsoft.com/graph/api/callrecords-cloudcommunications-list-callrecords
Write-Host "Checking Microsoft Graph session (application permission required)..." -ForegroundColor Cyan
$ctx = $null
try { $ctx = Get-MgContext -ErrorAction SilentlyContinue } catch { $ctx = $null }
$authType = [string](Get-M365PropValue $ctx 'AuthType')
if (-not $ctx -or $authType -ne 'AppOnly') {
    Write-Host "ERROR: This report needs an app-only Microsoft Graph session." -ForegroundColor Red
    Write-Host "  The callRecords API does not support delegated (user) sign-in." -ForegroundColor Yellow
    Write-Host "  Connect first with an app registration that has the CallRecords.Read.All" -ForegroundColor Yellow
    Write-Host "  application permission (admin consent), then run this script again, e.g.:" -ForegroundColor Yellow
    Write-Host "    Connect-MgGraph -ClientId <appId> -TenantId <tenantId> -CertificateThumbprint <thumbprint>" -ForegroundColor White
    Stop-M365Script -Message "ERROR: This report needs an app-only Microsoft Graph session." -Quiet
}
$appRoles = @(Get-M365PropValue $ctx 'Scopes')
if ($appRoles.Count -gt 0 -and -not ($appRoles -icontains 'CallRecords.Read.All')) {
    Stop-M365Script -Message "ERROR: The app-only session does not have the CallRecords.Read.All application permission."
}
Write-Host "  Using app-only session (AppId: $(Get-M365PropValue $ctx 'ClientId')).`n" -ForegroundColor Green

# Call records are kept for 30 days only; older start dates return nothing.
$retentionStart = (Get-Date).AddDays(-30)
if ($StartDate -lt $retentionStart) {
    Write-Host "WARNING: Call records are kept for 30 days. StartDate moved to $($retentionStart.ToString('yyyy-MM-dd HH:mm'))." -ForegroundColor Yellow
    $StartDate = $retentionStart
    if ($StartDate -ge $EndDate) {
        Stop-M365Script -Message "ERROR: The whole date range is older than 30 days; no call records can exist."
    }
}

Write-Host "Search Parameters:" -ForegroundColor Cyan
Write-Host "  Start Date: $($StartDate.ToString('yyyy-MM-dd HH:mm'))" -ForegroundColor White
Write-Host "  End Date: $($EndDate.ToString('yyyy-MM-dd HH:mm'))`n" -ForegroundColor White

Write-Host "Retrieving Teams call records..." -ForegroundColor Cyan
Write-Host "Note: Call records require Microsoft 365 E5 / Teams Premium licensing.`n" -ForegroundColor Yellow

$script:Results = @()
$skipped = 0

try {
    $from = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $to = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $uri = "https://graph.microsoft.com/v1.0/communications/callRecords?`$filter=startDateTime ge $from and startDateTime le $to"

    $records = @(Get-M365GraphAll -Uri $uri)
    Write-Host "Found $($records.Count) call record(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($rec in $records) {
        $progressCounter++
        if ($records.Count -gt 0) {
            Write-Progress -Activity "Processing Call Records" -Status "Record $progressCounter of $($records.Count)" -PercentComplete (($progressCounter / $records.Count) * 100)
        }

        $startRaw = Get-M365PropValue $rec 'startDateTime'
        $endRaw = Get-M365PropValue $rec 'endDateTime'
        $durationMinutes = 0
        if ($startRaw -and $endRaw) {
            try {
                $durationMinutes = [math]::Round((([datetime]$endRaw) - ([datetime]$startRaw)).TotalMinutes, 1)
            }
            catch {
                $durationMinutes = 0
            }
        }

        if ($MinimumDurationMinutes -and $durationMinutes -lt $MinimumDurationMinutes) {
            $skipped++
            continue
        }

        $organizerName = [string](Get-M365PropPath $rec 'organizer.user.displayName')
        if (-not $organizerName) { $organizerName = [string](Get-M365PropPath $rec 'organizer.user.id') }

        if ($OrganizerEmail) {
            $orgId = [string](Get-M365PropPath $rec 'organizer.user.id')
            $match = ($organizerName -like "*$OrganizerEmail*") -or ($orgId -like "*$OrganizerEmail*")
            if (-not $match) { continue }
        }

        $participants = @((Get-M365PropValue $rec 'participants') | Where-Object { $null -ne $_ })
        $externalCount = 0
        foreach ($p in $participants) {
            if ($null -ne (Get-M365PropPath $p 'identity.guest')) { $externalCount++ }
        }
        if ($ExternalParticipantsOnly -and $externalCount -eq 0) { continue }

        $script:Results += [PSCustomObject]@{
            CallId = Get-M365PropValue $rec 'id'
            CallType = Get-M365PropValue $rec 'type'
            Organizer = $organizerName
            StartTime = $startRaw
            EndTime = $endRaw
            DurationMinutes = $durationMinutes
            TotalParticipants = $participants.Count
            ExternalParticipants = $externalCount
            JoinWebUrl = Get-M365PropValue $rec 'joinWebUrl'
        }
    }

    Write-Progress -Activity "Processing Call Records" -Completed
    if ($skipped -gt 0) {
        Write-Host "Filtered out $skipped record(s) shorter than $MinimumDurationMinutes minute(s)." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "Error retrieving call records: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving call records: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $totalParticipants = ($script:Results | Measure-Object -Property TotalParticipants -Sum).Sum
    $avgDuration = [math]::Round(($script:Results | Measure-Object -Property DurationMinutes -Average).Average, 1)
    $withExternal = @($script:Results | Where-Object { $_.ExternalParticipants -gt 0 }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Meeting Attendance Summary:" -ForegroundColor Green
    Write-Host "  Total Meetings Analyzed: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Total Participants: $totalParticipants" -ForegroundColor White
    Write-Host "  Average Meeting Duration: $avgDuration minutes" -ForegroundColor White
    Write-Host "  Meetings with External Participants: $withExternal" -ForegroundColor White

    $mtCols = @(
        @{ Name='CallId'; Label='Çağrı kimliği' },
        @{ Name='CallType'; Label='Çağrı türü' },
        @{ Name='Organizer'; Label='Düzenleyici' },
        @{ Name='StartTime'; Label='Başlangıç' },
        @{ Name='EndTime'; Label='Bitiş' },
        @{ Name='DurationMinutes'; Label='Süre (dk)' },
        @{ Name='TotalParticipants'; Label='Katılımcı sayısı' },
        @{ Name='ExternalParticipants'; Label='Harici katılımcı' },
        @{ Name='JoinWebUrl'; Label='Katılım bağlantısı' }
    )
    $mtSummary = @(
        @{ Label='Toplantı'; Value=$script:Results.Count },
        @{ Label='Ortalama süre (dk)'; Value=$avgDuration; Tone='info' },
        @{ Label='Harici katılımlı'; Value=$withExternal; Tone=$(if ($withExternal -gt 0) { 'warn' } else { 'ok' }) }
    )
    $mtNotes = @(
        'Katılım verisi Graph callRecords üzerinden okunur; E5/Teams Premium ve CallRecords.Read.All izni gerekir.',
        'Harici katılımcılar guest kimliğiyle işaretlenmiştir; düzenli toplantılarda gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams Toplantı Katılım Raporu' `
        -Subtitle 'Çağrı kayıtları, katılımcı sayıları ve süreler' `
        -BaseName 'Teams_Toplanti_Katilimi' `
        -Columns $mtCols -Summary $mtSummary -Notes $mtNotes `
        -BadgeRules @{ CallType = @{ 'groupCall' = 'info'; 'peerToPeer' = 'ok' }; ExternalParticipants = @{ '0' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No meeting data found for the specified date range." -ForegroundColor Yellow
    Write-Host "`nNOTE: Teams meeting attendance reporting requires:" -ForegroundColor Cyan
    Write-Host "  - Microsoft Teams Premium or Microsoft 365 E5 licensing" -ForegroundColor White
    Write-Host "  - Teams admin center meeting reports enabled" -ForegroundColor White
    Write-Host "  - Appropriate Graph API permissions`n" -ForegroundColor White
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
