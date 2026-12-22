function Get-M365InsiderRiskAlert {
    <#
    .SYNOPSIS
        Insider Risk Management uyarilarini toplar.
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
    Write-Host "Retrieving insider risk alerts..." -ForegroundColor Cyan
    $rows = @()

    # v1.0 alertStatus degerleri: unknown, new, inProgress, resolved (Learn: enums-security).
    # 'dismissed' hicbir uyariyla eslesmez; parametre geriye uyumluluk icin kabul ediliyor.
    if ($AlertStatus -eq 'dismissed') {
        Write-Host "WARNING: Graph alerts_v2 has no 'dismissed' status (values: new, inProgress, resolved). The report will be empty." -ForegroundColor Yellow
    }

    $since = (Get-Date).AddDays(-$Days).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $uri = "https://graph.microsoft.com/v1.0/security/alerts_v2?`$filter=createdDateTime ge $since"
    # detectionSource 'microsoftInsiderRiskManagement' evolvable enum'da sentinel'den sonra gelir;
    # bu baslik olmadan servis 'unknownFutureValue' dondurur (Learn: security-detectionsource).
    $alerts = @(Get-M365GraphAll -Uri $uri -Headers @{ Prefer = 'include-unknown-enum-members' })

    # Insider risk uyarilari: v1.0'da serviceSource'ta Insider Risk uyesi yok; tespit kaynagi kullanilir.
    $insiderAlerts = @($alerts | Where-Object {
        [string](Get-M365PropValue $_ 'detectionSource') -eq 'microsoftInsiderRiskManagement'
    })

    Write-Host "Found $($insiderAlerts.Count) insider-risk alert(s) in last $Days day(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($a in $insiderAlerts) {
        $progressCounter++
        if ($insiderAlerts.Count -gt 0) {
            Write-Progress -Activity "Processing Alerts" -Status "Alert $progressCounter of $($insiderAlerts.Count)" -PercentComplete (($progressCounter / $insiderAlerts.Count) * 100)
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
