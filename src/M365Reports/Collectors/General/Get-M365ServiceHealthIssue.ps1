function Get-M365ServiceHealthIssue {
    <#
    .SYNOPSIS
        Microsoft 365 hizmet durumu olaylarini ve bildirimlerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'ServiceHealth.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: IncidentCount, AdvisoryCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Incident","Advisory","All")][string]$IssueType = "All",
        [ValidateSet("Active","Resolved","All")][string]$Status = "All",
        [ValidateRange(1, 3650)][int]$DaysBack = 30
    )
    Clear-M365ReadError
    $rows = @()
    $incidentCount = 0
    $advisoryCount = 0

    Write-Host "Retrieving service health data..." -ForegroundColor Cyan

    $uri = "https://graph.microsoft.com/v1.0/admin/serviceAnnouncement/issues"
    $issues = @(Get-M365GraphAll -Uri $uri)
    $issueTotal = $issues.Count

    Write-Host "Found $issueTotal service health issue(s). Processing...`n" -ForegroundColor Green

    $startDate = (Get-Date).AddDays(-$DaysBack)

    foreach ($issue in $issues) {
        $startRaw = Get-M365PropValue $issue 'startDateTime'
        $issueDate = $null
        if ($startRaw) {
            # Cozulemeyen tarih kaydi elemez; olay rapora girer.
            try { $issueDate = [DateTime](ConvertFrom-M365ServiceTime $startRaw) } catch { Write-Verbose "yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
        }
        if ($issueDate -and $issueDate -lt $startDate) { continue }

        $issueClassification = [string](Get-M365PropValue $issue 'classification')
        if ($IssueType -ne "All" -and $issueClassification -ne $IssueType) { continue }

        $issueStatus = [string](Get-M365PropValue $issue 'status')
        # Learn serviceHealthIssue: isResolved. Alan yoksa durumdan cikarilir.
        $resolvedRaw = Get-M365PropValue $issue 'isResolved'
        $isResolved = if ($null -ne $resolvedRaw) { [bool]$resolvedRaw } else { $issueStatus -in @('serviceRestored','postIncidentReviewPublished','resolved','falsePositive') }
        if ($Status -eq "Active" -and $isResolved) { continue }
        if ($Status -eq "Resolved" -and -not $isResolved) { continue }

        if ($issueClassification -eq "Incident") { $incidentCount++ }
        if ($issueClassification -eq "Advisory") { $advisoryCount++ }

        $rows += [PSCustomObject]@{
            IssueId = Get-M365PropValue $issue 'id'
            Title = Get-M365PropValue $issue 'title'
            Classification = $issueClassification
            Status = $issueStatus
            Service = Get-M365PropValue $issue 'service'
            Feature = Get-M365PropValue $issue 'feature'
            StartDateTime = Get-M365PropValue $issue 'startDateTime'
            EndDateTime = Get-M365PropValue $issue 'endDateTime'
            LastModifiedDateTime = Get-M365PropValue $issue 'lastModifiedDateTime'
            ImpactDescription = Get-M365PropValue $issue 'impactDescription'
            Origin = Get-M365PropValue $issue 'origin'
            IsResolved = $isResolved
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ IncidentCount = $incidentCount; AdvisoryCount = $advisoryCount })
}
