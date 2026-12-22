function Get-M365UsageAnalytics {
    <#
    .SYNOPSIS
        Hizmet bazinda etkin kullanici sayilarini ve benimseme oranlarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Reports.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalActiveUsers, ExchangeUsers, TeamsUsers, SharePointUsers, OneDriveUsers, GrowthRate, StorageGB.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("7","30","90","180")][string]$Period = "30",
        [switch]$IncludeStorageMetrics,
        [switch]$IncludeTrendAnalysis
    )
    Clear-M365ReadError
    $rows = @()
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

        $rows += [PSCustomObject]@{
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
    if ($IncludeTrendAnalysis -and $rows.Count -gt 1) {
        Write-Host "Calculating trend analysis..." -ForegroundColor Cyan

        $firstRecord = $rows | Select-Object -Last 1
        $latestRecord = $rows | Select-Object -First 1

        $growthRate = if ($firstRecord.Office365Active -gt 0) {
            [math]::Round((($latestRecord.Office365Active - $firstRecord.Office365Active) / $firstRecord.Office365Active) * 100, 1)
        } else { 0 }

        Write-Host "User growth rate: $growthRate%`n" -ForegroundColor $(if ($growthRate -gt 0) { "Green" } else { "Yellow" })
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TotalActiveUsers = $totalActiveUsers; ExchangeUsers = $exchangeUsers; TeamsUsers = $teamsUsers; SharePointUsers = $sharePointUsers; OneDriveUsers = $oneDriveUsers; GrowthRate = $growthRate; StorageGB = $storageGB })
}
