<#
====================================================================================
Script Name: 20-Get-M365SharePointInactiveSitesReport.ps1
Description: SharePoint inactive and orphaned sites report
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
    [int]$InactiveDays = 180,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

    [Parameter(Mandatory=$false)]
    [int]$MinimumStorageGB,

    [Parameter(Mandatory=$false, HelpMessage="SharePoint yönetici URL'si (or. https://contoso-admin.sharepoint.com). Boşsa otomatik bulunur.")]
    [string]$AdminUrl,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 SharePoint Inactive Sites Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell", "Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to SharePoint Online..." -ForegroundColor Cyan
try {
    Connect-M365SharePoint -AdminUrl $AdminUrl
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Connection failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$orphanedCount = 0

try {
    $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    $siteTotal = $sites.Count

    Write-Host "Found $siteTotal site(s). Analyzing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing Sites" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
        $storageUsedGB = [math]::Round($storageUsedMB / 1024, 2)

        $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
        $lastModified = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd') } else { "Never" }
        $daysSinceModified = if ($lastModifiedRaw) {
            (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days
        } else { $null }

        $isInactive = ($null -eq $daysSinceModified -or $daysSinceModified -gt $InactiveDays)
        $owner = [string](Get-M365PropValue $site 'Owner')
        $isOrphaned = [string]::IsNullOrWhiteSpace($owner)

        if ($isOrphaned) { $orphanedCount++ }

        if ($OrphanedOnly -and -not $isOrphaned) { continue }
        if ($MinimumStorageGB -and $storageUsedGB -lt $MinimumStorageGB) { continue }
        if (-not $isInactive -and -not $isOrphaned) { continue }

        $script:Results += [PSCustomObject]@{
            SiteUrl = Get-M365PropValue $site 'Url'
            Title = Get-M365PropValue $site 'Title'
            Owner = $owner
            LastModified = $lastModified
            DaysSinceModified = $daysSinceModified
            StorageUsedGB = $storageUsedGB
            IsInactive = $isInactive
            IsOrphaned = $isOrphaned
            Template = Get-M365PropValue $site 'Template'
            SharingCapability = Get-M365PropValue $site 'SharingCapability'
            LockState = Get-M365PropValue $site 'LockState'
            Status = if ($isOrphaned) { "Orphaned" } elseif ($isInactive) { "Inactive" } else { "Active" }
        }
    }

    Write-Progress -Activity "Analyzing Sites" -Completed
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $totalStorage = ($script:Results | Measure-Object -Property StorageUsedGB -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Inactive Sites Summary:" -ForegroundColor Green
    Write-Host "  Total Inactive/Orphaned Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Orphaned Sites: $orphanedCount" -ForegroundColor Red
    Write-Host "  Total Storage Used: $totalStorage GB" -ForegroundColor White

    $inactiveCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='LastModified'; Label='Son içerik değişikliği' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='StorageUsedGB'; Label='Kullanılan alan (GB)' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='Template'; Label='Şablon' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='LockState'; Label='Kilit durumu' },
        @{ Name='Status'; Label='Durum' }
    )
    $inactiveSummary = @(
        @{ Label='Site'; Value=$script:Results.Count },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Toplam alan (GB)'; Value=$totalStorage; Tone='info' }
    )
    $inactiveNotes = @(
        "Son $InactiveDays günden uzun süredir içeriği değişmeyen veya sahibi olmayan siteler listelenmiştir.",
        'Sahipsiz sitelere yeni sahip atayın; kullanılmayan siteleri arşivleyin veya kapatın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Hareketsiz Siteler Raporu' `
        -Subtitle "Hareketsiz (>$InactiveDays gün) ve sahipsiz site koleksiyonları" `
        -BaseName 'SharePoint_Hareketsiz_Siteler' `
        -Columns $inactiveCols -Summary $inactiveSummary -Notes $inactiveNotes `
        -BadgeRules @{ Status = @{ 'Orphaned' = 'bad'; 'Inactive' = 'warn'; 'Active' = 'ok' }; IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No inactive sites found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
