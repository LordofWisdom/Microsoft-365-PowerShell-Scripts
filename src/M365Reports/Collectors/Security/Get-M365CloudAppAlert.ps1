function Get-M365CloudAppAlert {
    <#
    .SYNOPSIS
        Defender for Cloud Apps uyarilarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'SecurityAlert.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("All","new","inProgress","resolved","dismissed")][string]$AlertStatus = "All",
        [ValidateRange(1, 365)][int]$Days = 30
    )
    Clear-M365ReadError
    Write-Host "Retrieving Cloud App Security alerts..." -ForegroundColor Cyan
    $rows = @()

    # v1.0 alertStatus degerleri: unknown, new, inProgress, resolved (Learn: enums-security).
    # 'dismissed' hicbir uyariyla eslesmez; parametre geriye uyumluluk icin kabul ediliyor.
    if ($AlertStatus -eq 'dismissed') {
        Write-Host "WARNING: Graph alerts_v2 has no 'dismissed' status (values: new, inProgress, resolved). The report will be empty." -ForegroundColor Yellow
    }

    $since = (Get-Date).AddDays(-$Days).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    # serviceSource $filter destekler; 'microsoftDefenderForCloudApps' bilinen (sentinel oncesi) uyedir.
    $uri = "https://graph.microsoft.com/v1.0/security/alerts_v2?`$filter=createdDateTime ge $since and serviceSource eq 'microsoftDefenderForCloudApps'"
    # Prefer basligi, sentinel sonrasi detectionSource degerlerinin adlariyla donmesi icin.
    $alerts = @(Get-M365GraphAll -Uri $uri -Headers @{ Prefer = 'include-unknown-enum-members' })

    $cloudAlerts = @($alerts | Where-Object {
        [string](Get-M365PropValue $_ 'serviceSource') -eq 'microsoftDefenderForCloudApps'
    })

    Write-Host "Found $($cloudAlerts.Count) Cloud App Security alert(s) in last $Days day(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($a in $cloudAlerts) {
        $progressCounter++
        if ($cloudAlerts.Count -gt 0) {
            Write-Progress -Activity "Processing Alerts" -Status "Alert $progressCounter of $($cloudAlerts.Count)" -PercentComplete (($progressCounter / $cloudAlerts.Count) * 100)
        }

        $status = [string](Get-M365PropValue $a 'status')
        if ($AlertStatus -ne "All" -and $status -ne $AlertStatus) { continue }

        $rows += [PSCustomObject]@{
            AlertId = Get-M365PropValue $a 'id'
            Title = Get-M365PropValue $a 'title'
            Severity = Get-M365PropValue $a 'severity'
            Status = $status
            Category = $(
                # 'category' v1.0'da kullanimdan kalkiyor; yerine 'categories' (Learn: security-alert)
                $cats = @(Get-M365PropValue $a 'categories' | Where-Object { $_ })
                if ($cats.Count -gt 0) { $cats -join ', ' } else { Get-M365PropValue $a 'category' }
            )
            ServiceSource = Get-M365PropValue $a 'serviceSource'
            DetectionSource = Get-M365PropValue $a 'detectionSource'
            CreatedDateTime = Get-M365PropValue $a 'createdDateTime'
            LastUpdatedDateTime = Get-M365PropValue $a 'lastUpdateDateTime'
            Description = Get-M365PropValue $a 'description'
        }
    }

    Write-Progress -Activity "Processing Alerts" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
