<#
====================================================================================
Script Name: 57-Get-M365UsageAnalyticsReport.ps1
Description: Microsoft 365 usage analytics and adoption metrics across workloads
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
    [ValidateSet("7","30","90","180")]
    [string]$Period = "30",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeStorageMetrics,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeTrendAnalysis,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ek kırılım üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$DetailedBreakdown,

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
    DetailedBreakdown = 'Ek kırılım üretilmez; rapor her zaman hizmet bazında kullanıcı sayılarını içerir.'
})

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Usage Analytics Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Reports.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$totalActiveUsers = 0
$exchangeUsers = 0
$teamsUsers = 0
$sharePointUsers = 0
$oneDriveUsers = 0
$growthRate = $null
$storageGB = $null

Write-Host "Retrieving M365 usage data for period: D$Period..." -ForegroundColor Cyan
Write-Host "This may take a few moments...`n" -ForegroundColor Yellow

function ConvertTo-M365Int {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return [long]0 }
    $n = [long]0
    if ([long]::TryParse([string]$Value, [ref]$n)) { return $n }
    $d = [double]0
    if ([double]::TryParse([string]$Value, [ref]$d)) { return [long]$d }
    return [long]0
}

try {
    # Get services user counts (CSV)
    $servicesUri = "https://graph.microsoft.com/v1.0/reports/getOffice365ServicesUserCounts(period='D$Period')"
    $servicesCsv = Invoke-MgGraphRequest -Method GET -Uri $servicesUri -ErrorAction Stop
    $serviceData = @($servicesCsv | ConvertFrom-Csv)
    $recordTotal = $serviceData.Count

    Write-Host "Found $recordTotal usage record(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($record in $serviceData) {
        $progressCounter++

        if ($progressCounter % 10 -eq 0 -and $recordTotal -gt 0) {
            Write-Progress -Activity "Processing Usage Data" -Status "Record $progressCounter of $recordTotal" -PercentComplete (($progressCounter / $recordTotal) * 100)
        }

        $exchangeActive = ConvertTo-M365Int (Get-M365PropValue $record 'Exchange Active')
        $oneDriveActive = ConvertTo-M365Int (Get-M365PropValue $record 'OneDrive Active')
        $sharePointActive = ConvertTo-M365Int (Get-M365PropValue $record 'SharePoint Active')
        $teamsActive = ConvertTo-M365Int (Get-M365PropValue $record 'Teams Active')
        $yammerActive = ConvertTo-M365Int (Get-M365PropValue $record 'Yammer Active')
        $office365Active = ConvertTo-M365Int (Get-M365PropValue $record 'Office 365 Active')

        # Use the first (latest) record for headline numbers
        if ($progressCounter -eq 1) {
            $totalActiveUsers = $office365Active
            $exchangeUsers = $exchangeActive
            $teamsUsers = $teamsActive
            $sharePointUsers = $sharePointActive
            $oneDriveUsers = $oneDriveActive
        }

        # Calculate adoption percentages
        $exchangeAdoption = if ($office365Active -gt 0) { [math]::Round(($exchangeActive / $office365Active) * 100, 1) } else { 0 }
        $teamsAdoption = if ($office365Active -gt 0) { [math]::Round(($teamsActive / $office365Active) * 100, 1) } else { 0 }
        $sharePointAdoption = if ($office365Active -gt 0) { [math]::Round(($sharePointActive / $office365Active) * 100, 1) } else { 0 }
        $oneDriveAdoption = if ($office365Active -gt 0) { [math]::Round(($oneDriveActive / $office365Active) * 100, 1) } else { 0 }

        $script:Results += [PSCustomObject]@{
            ReportDate = Get-M365PropValue $record 'Report Date'
            ReportPeriod = "D$Period"
            Office365Active = $office365Active
            ExchangeActive = $exchangeActive
            ExchangeAdoption = "$exchangeAdoption%"
            TeamsActive = $teamsActive
            TeamsAdoption = "$teamsAdoption%"
            SharePointActive = $sharePointActive
            SharePointAdoption = "$sharePointAdoption%"
            OneDriveActive = $oneDriveActive
            OneDriveAdoption = "$oneDriveAdoption%"
            YammerActive = $yammerActive
        }
    }

    Write-Progress -Activity "Processing Usage Data" -Completed

    # Get storage metrics if requested
    if ($IncludeStorageMetrics) {
        Write-Host "Retrieving storage metrics..." -ForegroundColor Cyan

        try {
            $storageUri = "https://graph.microsoft.com/v1.0/reports/getOneDriveUsageStorage(period='D$Period')"
            $storageCsv = Invoke-M365Read -Source 'Depolama kullanım raporu (Graph reports)' -ScriptBlock { Invoke-MgGraphRequest -Method GET -Uri $storageUri }
            $storageData = @($storageCsv | ConvertFrom-Csv)
            if ($storageData.Count -gt 0) {
                $usedBytes = ConvertTo-M365Int (Get-M365PropValue $storageData[0] 'Storage Used (Byte)')
                $storageGB = [math]::Round($usedBytes / 1GB, 2)
                Write-Host "OneDrive storage used: $storageGB GB`n" -ForegroundColor Green
            }
        }
        catch {
            Add-M365ReadError -Source 'Depolama kullanım raporu (Graph reports)' -Message $_.Exception.Message
        }
    }

    # Trend analysis if requested
    if ($IncludeTrendAnalysis -and $script:Results.Count -gt 1) {
        Write-Host "Calculating trend analysis..." -ForegroundColor Cyan

        $firstRecord = $script:Results | Select-Object -Last 1
        $latestRecord = $script:Results | Select-Object -First 1

        $growthRate = if ($firstRecord.Office365Active -gt 0) {
            [math]::Round((($latestRecord.Office365Active - $firstRecord.Office365Active) / $firstRecord.Office365Active) * 100, 1)
        } else { 0 }

        Write-Host "User growth rate: $growthRate%`n" -ForegroundColor $(if ($growthRate -gt 0) { "Green" } else { "Yellow" })
    }
}
catch {
    Write-Host "Error retrieving usage data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving usage data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "M365 Usage Analytics Summary:" -ForegroundColor Green
    Write-Host "  Report Period: Last $Period days" -ForegroundColor White
    Write-Host "  Total Active Users: $totalActiveUsers" -ForegroundColor Green
    Write-Host "`n  Service Breakdown:" -ForegroundColor Cyan
    Write-Host "    Exchange Active Users: $exchangeUsers" -ForegroundColor White
    Write-Host "    Teams Active Users: $teamsUsers" -ForegroundColor White
    Write-Host "    SharePoint Active Users: $sharePointUsers" -ForegroundColor White
    Write-Host "    OneDrive Active Users: $oneDriveUsers" -ForegroundColor White

    $usageCols = @(
        @{ Name='ReportDate'; Label='Rapor tarihi' },
        @{ Name='ReportPeriod'; Label='Dönem' },
        @{ Name='Office365Active'; Label='Office 365 etkin' },
        @{ Name='ExchangeActive'; Label='Exchange etkin' },
        @{ Name='ExchangeAdoption'; Label='Exchange benimseme' },
        @{ Name='TeamsActive'; Label='Teams etkin' },
        @{ Name='TeamsAdoption'; Label='Teams benimseme' },
        @{ Name='SharePointActive'; Label='SharePoint etkin' },
        @{ Name='SharePointAdoption'; Label='SharePoint benimseme' },
        @{ Name='OneDriveActive'; Label='OneDrive etkin' },
        @{ Name='OneDriveAdoption'; Label='OneDrive benimseme' },
        @{ Name='YammerActive'; Label='Yammer etkin' }
    )
    $usageSummary = @(
        @{ Label='Dönem'; Value="Son $Period gün"; Tone='info' },
        @{ Label='Etkin kullanıcı'; Value=$totalActiveUsers; Tone='ok' },
        @{ Label='Exchange'; Value=$exchangeUsers; Tone='info' },
        @{ Label='Teams'; Value=$teamsUsers; Tone='info' },
        @{ Label='SharePoint'; Value=$sharePointUsers; Tone='info' },
        @{ Label='OneDrive'; Value=$oneDriveUsers; Tone='info' }
    )
    if ($null -ne $growthRate) {
        $usageSummary += @{ Label='Büyüme'; Value="$growthRate%"; Tone=$(if ($growthRate -ge 0) { 'ok' } else { 'warn' }) }
    }
    if ($null -ne $storageGB) {
        $usageSummary += @{ Label='OneDrive depolama (GB)'; Value=$storageGB; Tone='info' }
    }
    $usageNotes = @(
        'Etkin kullanıcı sayıları Microsoft 365 kullanım raporlarından alınır; veriler 24-48 saat gecikmeli olabilir.',
        'Benimseme oranları, ilgili hizmetin etkin kullanıcı sayısının Office 365 etkin kullanıcı sayısına oranıdır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Kullanım Analitiği Raporu' `
        -Subtitle "Hizmet bazında etkin kullanıcılar ve benimseme — son $Period gün" `
        -BaseName 'M365_Kullanim_Analitigi' `
        -Columns $usageCols -Summary $usageSummary -Notes $usageNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No usage data found for the specified period." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
