<#
====================================================================================
Script Name: 07-Get-M365SharePointExternalSharingReport.ps1
Description: SharePoint Online external sharing and external user report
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
    [string]$SiteUrl,

    [Parameter(Mandatory=$false)]
    [ValidateSet("AnonymousAccess","Direct","All")]
    [string]$SharingLinkType = "All",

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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 SharePoint External Sharing Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell", "Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to SharePoint Online
Write-Host "Connecting to SharePoint Online..." -ForegroundColor Cyan
try {
    Connect-M365SharePoint -AdminUrl $AdminUrl
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to SharePoint Online: $($_.Exception.Message)" -ErrorRecord $_
}

# Determine sites to check
Write-Host "Retrieving SharePoint sites..." -ForegroundColor Cyan
$results = @()
$anonymousLinksCount = 0
$unreadSites = 0
$firstReadError = ''

try {
    if ($SiteUrl) {
        $sites = @(Get-SPOSite -Identity $SiteUrl)
    }
    elseif ($IncludeOneDrive) {
        $sites = @(Get-SPOSite -Limit All)
    }
    else {
        $sites = @(Get-SPOSite -Limit All -Filter "Template -ne 'SPSPERS#10'")
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal site(s). Analyzing external sharing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing Site Sharing" -Status "Site $progressCounter of $siteTotal" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        $siteUrlValue = [string](Get-M365PropValue $site 'Url')
        $siteTitle = [string](Get-M365PropValue $site 'Title')
        $sharingCapability = [string](Get-M365PropValue $site 'SharingCapability')
        $allowsAnonymous = ($sharingCapability -eq "ExternalUserAndGuestSharing")

        try {
            # Direct external users on this site collection
            # Learn: -PageSize <= 50, -Position = sifir tabanli baslangic indeksi. Sayfa dolu geldikce devam.
            $externalUsers = New-Object System.Collections.Generic.List[object]
            $seenExternal = @{}
            $position = 0
            for ($pageNo = 0; $pageNo -lt 2000; $pageNo++) {
                $page = @(Get-SPOExternalUser -SiteUrl $siteUrlValue -Position $position -PageSize 50 -ErrorAction Stop)
                $added = 0
                foreach ($u in $page) {
                    $key = [string](Get-M365PropValue $u 'Email')
                    if (-not $key) { $key = "#$position-$added" }
                    if (-not $seenExternal.ContainsKey($key)) { $seenExternal[$key] = $true; $externalUsers.Add($u); $added++ }
                }
                if ($page.Count -lt 50 -or $added -eq 0) { break }
                $position += $page.Count
            }
            if ($SharingLinkType -eq "All" -or $SharingLinkType -eq "Direct") {
                foreach ($externalUser in $externalUsers) {
                    $results += [PSCustomObject]@{
                        SiteUrl = $siteUrlValue
                        SiteTitle = $siteTitle
                        ShareType = "Doğrudan harici kullanıcı"
                        ExternalUser = Get-M365PropValue $externalUser 'Email'
                        DisplayName = Get-M365PropValue $externalUser 'DisplayName'
                        InvitedBy = Get-M365PropValue $externalUser 'InvitedBy'
                        WhenCreated = Get-M365PropValue $externalUser 'WhenCreated'
                        SharingCapability = $sharingCapability
                        AllowsAnonymous = $allowsAnonymous
                        RiskLevel = if ($allowsAnonymous) { "High" } else { "Medium" }
                    }
                }
            }

            # Site-level anonymous sharing capability
            if ($allowsAnonymous) {
                $anonymousLinksCount++
                if ($SharingLinkType -eq "All" -or $SharingLinkType -eq "AnonymousAccess") {
                    $results += [PSCustomObject]@{
                        SiteUrl = $siteUrlValue
                        SiteTitle = $siteTitle
                        ShareType = "Anonim paylaşım açık"
                        ExternalUser = "N/A"
                        DisplayName = "N/A"
                        InvitedBy = "N/A"
                        WhenCreated = "N/A"
                        SharingCapability = $sharingCapability
                        AllowsAnonymous = $true
                        RiskLevel = "High"
                    }
                }
            }
        }
        catch {
            # Okunamayan site raporda gorunur (Faz 3.5): "harici paylasim yok" sanilmasin.
            Write-Warning "Error processing site $siteUrlValue`: $($_.Exception.Message)"
            $unreadSites++
            if (-not $firstReadError) { $firstReadError = $_.Exception.Message }
            $results += [PSCustomObject]@{
                SiteUrl = $siteUrlValue
                SiteTitle = $siteTitle
                ShareType = "Okunamadı"
                ExternalUser = "Okunamadı: $($_.Exception.Message)"
                DisplayName = ""
                InvitedBy = ""
                WhenCreated = $null
                SharingCapability = $sharingCapability
                AllowsAnonymous = $allowsAnonymous
                RiskLevel = "Unknown"
            }
        }
    }

    Write-Progress -Activity "Analyzing Site Sharing" -Completed
    if ($unreadSites -gt 0) {
        Add-M365ReadError -Source "Harici kullanıcı listesi ($unreadSites site)" -Message $firstReadError
    }
}
catch {
    Write-Host "Error retrieving sites or sharing information: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving sites or sharing information: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    $highRisk = @($results | Where-Object { $_.RiskLevel -eq 'High' }).Count
    $directUsers = @($results | Where-Object { $_.ShareType -eq 'Doğrudan harici kullanıcı' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "External Sharing Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Sharing Entries Found: $($results.Count)" -ForegroundColor White
    Write-Host "  Sites with Anonymous Sharing Enabled: $anonymousLinksCount" -ForegroundColor Yellow
    Write-Host "  High Risk Configurations: $highRisk" -ForegroundColor Red
    Write-Host "  Direct External Users: $directUsers" -ForegroundColor White

    $shareCols = @(
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SiteTitle'; Label='Site adı' },
        @{ Name='ShareType'; Label='Paylaşım türü' },
        @{ Name='ExternalUser'; Label='Harici kullanıcı' },
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='InvitedBy'; Label='Davet eden' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='AllowsAnonymous'; Label='Anonim izinli' },
        @{ Name='RiskLevel'; Label='Risk düzeyi' }
    )
    $shareSummary = @(
        @{ Label='Kayıt'; Value=$results.Count },
        @{ Label='Harici kullanıcı'; Value=$directUsers; Tone='info' },
        @{ Label='Anonim paylaşım açık site'; Value=$anonymousLinksCount; Tone=$(if ($anonymousLinksCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yüksek risk'; Value=$highRisk; Tone=$(if ($highRisk -gt 0) { 'bad' } else { 'ok' }) }
    )
    $shareNotes = @(
        'Anonim paylaşım bağlantılarını ve harici kullanıcı erişimlerini düzenli gözden geçirin.',
        'Not: Bağlantı bazında son kullanma tarihi SharePoint yönetim cmdlet''leriyle listelenemez; gerekiyorsa PnP PowerShell ile ayrıca denetleyin.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'SharePoint Harici Paylaşım Raporu' `
        -Subtitle 'Harici kullanıcılar ve anonim paylaşım yapılandırması' `
        -BaseName 'SharePoint_Harici_Paylasim' `
        -Columns $shareCols -Summary $shareSummary -Notes $shareNotes `
        -BadgeRules @{ ShareType = @{ 'Doğrudan harici kullanıcı' = 'warn'; 'Anonim paylaşım açık' = 'bad'; 'Okunamadı' = 'warn' }; RiskLevel = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Unknown' = 'warn' }; AllowsAnonymous = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No external sharing configurations found." -ForegroundColor Green
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
