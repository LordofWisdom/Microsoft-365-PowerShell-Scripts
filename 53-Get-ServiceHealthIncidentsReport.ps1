<#
====================================================================================
Script Name: 53-Get-ServiceHealthIncidentsReport.ps1
Description: Microsoft 365 service health incidents and advisories report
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
    [ValidateSet("Incident","Advisory","All")]
    [string]$IssueType = "All",

    [Parameter(Mandatory=$false)]
    [ValidateSet("Active","Resolved","All")]
    [string]$Status = "All",

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 30,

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
Write-Host "Microsoft 365 Service Health Incidents Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('ServiceHealth.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$incidentCount = 0
$advisoryCount = 0

Write-Host "Retrieving service health data..." -ForegroundColor Cyan

try {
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

        $script:Results += [PSCustomObject]@{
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
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $activeCount = @($script:Results | Where-Object { -not $_.IsResolved }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Service Health Summary:" -ForegroundColor Green
    Write-Host "  Total Issues: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Incidents: $incidentCount" -ForegroundColor Red
    Write-Host "  Advisories: $advisoryCount" -ForegroundColor Yellow
    Write-Host "  Active Issues: $activeCount" -ForegroundColor Yellow

    $healthCols = @(
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Classification'; Label='Sınıflandırma' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='Service'; Label='Hizmet' },
        @{ Name='Feature'; Label='Özellik' },
        @{ Name='StartDateTime'; Label='Başlangıç' },
        @{ Name='EndDateTime'; Label='Bitiş' },
        @{ Name='LastModifiedDateTime'; Label='Son güncelleme' },
        @{ Name='ImpactDescription'; Label='Etki açıklaması' },
        @{ Name='Origin'; Label='Kaynak' },
        @{ Name='IsResolved'; Label='Çözüldü' },
        @{ Name='IssueId'; Label='Sorun kimliği' }
    )
    $healthSummary = @(
        @{ Label='Sorun'; Value=$script:Results.Count },
        @{ Label='Olay (Incident)'; Value=$incidentCount; Tone=$(if ($incidentCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Bildirim (Advisory)'; Value=$advisoryCount; Tone='info' },
        @{ Label='Aktif'; Value=$activeCount; Tone=$(if ($activeCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $healthNotes = @(
        "Son $DaysBack gün içindeki hizmet durumu olayları ve bildirimleri listelenmiştir.",
        'Aktif olayları Microsoft 365 admin center > Hizmet durumu üzerinden takip edin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Hizmet Durumu Raporu' `
        -Subtitle "Olaylar ve bildirimler — son $DaysBack gün" `
        -BaseName 'M365_Hizmet_Durumu' `
        -Columns $healthCols -Summary $healthSummary -Notes $healthNotes `
        -BadgeRules @{ Classification = @{ 'Incident' = 'bad'; 'Advisory' = 'info' }; IsResolved = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No service health issues found." -ForegroundColor Green
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
