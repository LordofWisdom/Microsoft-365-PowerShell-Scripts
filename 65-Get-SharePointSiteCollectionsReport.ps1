<#
====================================================================================
Script Name: 65-Get-SharePointSiteCollectionsReport.ps1
Description: SharePoint Online site collections inventory report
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
    [switch]$IncludeOneDrive,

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

Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
Write-Host "SharePoint Site Collections Report" -ForegroundColor Green
Write-Host "==================================================================================`n" -ForegroundColor Cyan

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

Write-Host "Retrieving site collections..." -ForegroundColor Cyan
$script:Results = @()

try {
    if ($IncludeOneDrive) {
        $sites = @(Get-SPOSite -Limit All)
    }
    else {
        $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal site collection(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Processing Sites" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
        $storageQuotaMB = [double](Get-M365PropValue $site 'StorageQuota')
        $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
        $template = [string](Get-M365PropValue $site 'Template')

        $script:Results += [PSCustomObject]@{
            SiteUrl = Get-M365PropValue $site 'Url'
            Title = Get-M365PropValue $site 'Title'
            Owner = Get-M365PropValue $site 'Owner'
            Template = $template
            StorageUsedGB = [math]::Round($storageUsedMB / 1024, 2)
            StorageQuotaGB = [math]::Round($storageQuotaMB / 1024, 2)
            SharingCapability = Get-M365PropValue $site 'SharingCapability'
            LockState = Get-M365PropValue $site 'LockState'
            Status = Get-M365PropValue $site 'Status'
            LastModified = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd') } else { "Never" }
            DaysSinceModified = if ($lastModifiedRaw) { (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days } else { $null }
            IsOneDrive = ($template -eq 'SPSPERS#10')
        }
    }

    Write-Progress -Activity "Processing Sites" -Completed
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $totalStorage = [math]::Round((($script:Results | Measure-Object -Property StorageUsedGB -Sum).Sum), 2)
    $oneDriveCount = @($script:Results | Where-Object { $_.IsOneDrive -eq $true }).Count
    $externalSharingCount = @($script:Results | Where-Object { $_.SharingCapability -and $_.SharingCapability -ne 'Disabled' }).Count

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "Summary:" -ForegroundColor Green
    Write-Host "  Total Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  OneDrive Sites: $oneDriveCount" -ForegroundColor White
    Write-Host "  External Sharing Enabled: $externalSharingCount" -ForegroundColor Yellow
    Write-Host "  Total Storage Used: $totalStorage GB" -ForegroundColor White

    $siteCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='Title'; Label='Başlık' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='Template'; Label='Şablon' },
        @{ Name='StorageUsedGB'; Label='Kullanılan (GB)' },
        @{ Name='StorageQuotaGB'; Label='Kota (GB)' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='LockState'; Label='Kilit durumu' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='LastModified'; Label='Son değişiklik' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='IsOneDrive'; Label='OneDrive' }
    )
    $siteSummary = @(
        @{ Label='Site'; Value=$script:Results.Count },
        @{ Label='OneDrive'; Value=$oneDriveCount; Tone='info' },
        @{ Label='Harici paylaşım'; Value=$externalSharingCount; Tone=$(if ($externalSharingCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Toplam alan (GB)'; Value=$totalStorage; Tone='info' }
    )
    $siteNotes = @(
        'Kullanılmayan veya kota sınırına yaklaşan site koleksiyonlarını gözden geçirin.',
        'OneDrive alanlarını da listelemek için -IncludeOneDrive parametresini kullanın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Site Koleksiyonları Raporu' `
        -Subtitle 'Site envanteri, alan kullanımı ve paylaşım yapılandırması' `
        -BaseName 'SharePoint_Site_Koleksiyonlari' `
        -Columns $siteCols -Summary $siteSummary -Notes $siteNotes `
        -BadgeRules @{ SharingCapability = @{ 'Disabled' = 'ok'; 'ExistingExternalUserSharingOnly' = 'info'; 'ExternalUserSharingOnly' = 'warn'; 'ExternalUserAndGuestSharing' = 'bad' }; LockState = @{ 'Unlock' = 'ok'; 'ReadOnly' = 'warn'; 'NoAccess' = 'bad' }; IsOneDrive = @{ 'True' = 'info'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No site collections found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
