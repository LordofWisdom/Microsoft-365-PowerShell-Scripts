<#
====================================================================================
Script Name: 47-Get-InsiderRiskManagementReport.ps1
Description: Purview Insider Risk Management uyarıları (Graph security/alerts_v2)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: SecurityAlert.Read.All (v1.0 security/alerts_v2, en az yetki)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Uyarı durumu filtresi")]
    [ValidateSet("All","new","inProgress","resolved","dismissed")]
    [string]$AlertStatus = "All",

    [Parameter(Mandatory=$false, HelpMessage="Bu günden eski uyarıları getir")]
    [ValidateRange(1, 365)]
    [int]$Days = 30,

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
Write-Host "Insider Risk Management Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('SecurityAlert.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving insider risk alerts..." -ForegroundColor Cyan
$script:Results = @()

# v1.0 alertStatus degerleri: unknown, new, inProgress, resolved (Learn: enums-security).
# 'dismissed' hicbir uyariyla eslesmez; parametre geriye uyumluluk icin kabul ediliyor.
if ($AlertStatus -eq 'dismissed') {
    Write-Host "WARNING: Graph alerts_v2 has no 'dismissed' status (values: new, inProgress, resolved). The report will be empty." -ForegroundColor Yellow
}

try {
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

        $script:Results += [PSCustomObject]@{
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
}
catch {
    Write-Host "Error retrieving alerts: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving alerts: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $high = @($script:Results | Where-Object { $_.Severity -in @('high','critical') }).Count
    $new = @($script:Results | Where-Object { $_.Status -eq 'new' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Insider Risk Summary:" -ForegroundColor Green
    Write-Host "  Total alerts: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  High/Critical: $high" -ForegroundColor Red
    Write-Host "  New: $new" -ForegroundColor Yellow

    $irCols = @(
        @{ Name='Title'; Label='Uyarı başlığı' },
        @{ Name='Severity'; Label='Önem' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='Category'; Label='Kategori' },
        @{ Name='DetectionSource'; Label='Tespit kaynağı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastUpdatedDateTime'; Label='Son güncelleme' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='AlertId'; Label='Uyarı kimliği' }
    )
    $irSummary = @(
        @{ Label='Uyarı'; Value=$script:Results.Count },
        @{ Label='Yüksek/Kritik'; Value=$high; Tone=$(if ($high -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yeni'; Value=$new; Tone=$(if ($new -gt 0) { 'warn' } else { 'ok' }) }
    )
    $irNotes = @(
        'Insider risk uyarıları Graph v1.0 security/alerts_v2 üzerinden, tespit kaynağı microsoftInsiderRiskManagement olan kayıtlardan okunur; politika ayrıntıları Purview portalındadır.',
        'Yüksek/kritik uyarıları önceliklendirin; kullanıcı gizliliği ve yasal gereklilikleri gözetin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Insider Risk Management Uyarı Raporu' `
        -Subtitle "Son $Days gün içindeki insider-risk uyarıları ve durumları" `
        -BaseName 'Insider_Risk_Uyarilari' `
        -Columns $irCols -Summary $irSummary -Notes $irNotes `
        -BadgeRules @{
            Severity = @{ 'high' = 'bad'; 'critical' = 'bad'; 'medium' = 'warn'; 'low' = 'info' }
            Status = @{ 'new' = 'warn'; 'inProgress' = 'info'; 'resolved' = 'ok'; 'dismissed' = '' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No insider risk alerts found in the selected period." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
