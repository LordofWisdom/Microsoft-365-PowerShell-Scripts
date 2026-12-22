<#
====================================================================================
Script Name: 06-Get-M365OneDriveUsageReport.ps1
Description: OneDrive for Business storage and usage analysis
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
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false)]
    [int]$MinimumStorageGB,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$InactiveSitesOnly,

    [Parameter(Mandatory=$false)]
    [switch]$OverQuotaOnly,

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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 OneDrive Usage Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Online.SharePoint.PowerShell","Microsoft.Graph.Users","Microsoft.Graph.Authentication")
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

# Also connect to Microsoft Graph for user details
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('User.Read.All')
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Retrieve OneDrive sites
Write-Host "Retrieving OneDrive for Business sites..." -ForegroundColor Cyan
$results = @()
$totalStorageGB = 0
$totalUsedGB = 0
$inactiveCount = 0
$overQuotaCount = 0

try {
    # Learn (Get-SPOSite -Filter): Template yalnizca filtredeki tek ozellikse kullanilabilir ve
    # SharePoint filtresinde tirnak kacisi belgelenmemis. Bu yuzden sunucuya yalnizca Template
    # gider; sahip (Owner) eslesmesi istemcide yapilir (Faz 5.3, D-027).
    $sites = @(Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Template -eq 'SPSPERS#10'")
    if ($UserPrincipalName) {
        $sites = @($sites | Where-Object { [string]$_.Owner -eq $UserPrincipalName })
    }

    $siteTotal = $sites.Count
    Write-Host "Found $siteTotal OneDrive site(s). Analyzing storage usage...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($site in $sites) {
        $progressCounter++
        if ($siteTotal -gt 0) {
            Write-Progress -Activity "Analyzing OneDrive Sites" -Status "Site $progressCounter of $siteTotal`: $(Get-M365PropValue $site 'Owner')" -PercentComplete (($progressCounter / $siteTotal) * 100)
        }

        try {
            # Calculate storage metrics
            $storageUsedMB = [double](Get-M365PropValue $site 'StorageUsageCurrent')
            $storageQuotaMB = [double](Get-M365PropValue $site 'StorageQuota')
            $storageUsedGB = [math]::Round($storageUsedMB / 1024, 2)
            $storageQuotaGB = [math]::Round($storageQuotaMB / 1024, 2)
            $percentUsed = if ($storageQuotaGB -gt 0) { [math]::Round(($storageUsedGB / $storageQuotaGB) * 100, 2) } else { 0 }

            # Determine activity status
            $lastModifiedRaw = ConvertFrom-M365ServiceTime -KeepUnspecified (Get-M365PropValue $site 'LastContentModifiedDate')
            $daysSinceModified = if ($lastModifiedRaw) {
                (New-TimeSpan -Start $lastModifiedRaw -End (Get-Date)).Days
            } else {
                $null
            }

            $isInactive = ($null -eq $daysSinceModified -or $daysSinceModified -gt $InactiveDays)
            $isOverQuota = ($percentUsed -gt 100)

            if ($isInactive) { $inactiveCount++ }
            if ($isOverQuota) { $overQuotaCount++ }

            # Apply filters
            $includeSite = $true
            if ($InactiveSitesOnly -and -not $isInactive) { $includeSite = $false }
            if ($OverQuotaOnly -and -not $isOverQuota) { $includeSite = $false }
            if ($MinimumStorageGB -and $storageUsedGB -lt $MinimumStorageGB) { $includeSite = $false }

            if ($includeSite) {
                $totalStorageGB += $storageQuotaGB
                $totalUsedGB += $storageUsedGB

                # Get user details from Graph
                $userDisplayName = "Unknown"
                $userEnabled = "Unknown"

                try {
                    $owner = Get-M365PropValue $site 'Owner'
                    if ($owner) {
                        $mgUser = Invoke-M365Read -Source 'OneDrive sahibi kullanıcı ayrıntıları (Get-MgUser)' -ScriptBlock { Get-MgUser -UserId $owner -Property DisplayName, AccountEnabled }
                        if ($mgUser) {
                            $userDisplayName = Get-M365PropValue $mgUser 'DisplayName'
                            $userEnabled = Get-M365PropValue $mgUser 'AccountEnabled'
                        }
                    }
                }
                catch {
                    Add-M365ReadError -Source 'OneDrive sahibi kullanıcı ayrıntıları (Get-MgUser)' -Message $_.Exception.Message
                }

                $results += [PSCustomObject]@{
                    DisplayName = $userDisplayName
                    Owner = Get-M365PropValue $site 'Owner'
                    AccountEnabled = $userEnabled
                    SiteUrl = Get-M365PropValue $site 'Url'
                    StorageUsedGB = $storageUsedGB
                    StorageQuotaGB = $storageQuotaGB
                    PercentUsed = $percentUsed
                    LastModifiedDate = if ($lastModifiedRaw) { $lastModifiedRaw.ToString('yyyy-MM-dd HH:mm:ss') } else { "Never" }
                    DaysSinceModified = $daysSinceModified
                    IsInactive = $isInactive
                    IsOverQuota = $isOverQuota
                    Status = if ($isOverQuota) { "Over Quota" } elseif ($isInactive) { "Inactive" } else { "Active" }
                    SharingCapability = Get-M365PropValue $site 'SharingCapability'
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen OneDrive sitesi' -Message "$(Get-M365PropValue $site 'Url'): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Analyzing OneDrive Sites" -Completed
}
catch {
    Write-Host "Error retrieving OneDrive sites: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving OneDrive sites: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    $avgStorage = if ($results.Count -gt 0) { [math]::Round(($totalUsedGB / $results.Count), 2) } else { 0 }

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "OneDrive Usage Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total OneDrive Sites: $($results.Count)" -ForegroundColor White
    Write-Host "  Total Storage Allocated: $([math]::Round($totalStorageGB, 2)) GB" -ForegroundColor White
    Write-Host "  Total Storage Used: $([math]::Round($totalUsedGB, 2)) GB" -ForegroundColor White
    Write-Host "  Average Storage Per Site: $avgStorage GB" -ForegroundColor White
    Write-Host "  Inactive Sites (>$InactiveDays days): $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Sites Over Quota: $overQuotaCount" -ForegroundColor Red

    $odCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='Owner'; Label='Sahip (UPN)' },
        @{ Name='AccountEnabled'; Label='Hesap etkin' },
        @{ Name='SiteUrl'; Label='OneDrive URL' },
        @{ Name='StorageUsedGB'; Label='Kullanılan (GB)' },
        @{ Name='StorageQuotaGB'; Label='Kota (GB)' },
        @{ Name='PercentUsed'; Label='Kullanım %' },
        @{ Name='LastModifiedDate'; Label='Son değişiklik' },
        @{ Name='DaysSinceModified'; Label='Değişiklikten gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='IsOverQuota'; Label='Kota aşımı' },
        @{ Name='SharingCapability'; Label='Paylaşım yeteneği' },
        @{ Name='Status'; Label='Durum' }
    )
    $odSummary = @(
        @{ Label='OneDrive'; Value=$results.Count },
        @{ Label='Kullanılan (GB)'; Value=[math]::Round($totalUsedGB, 2); Tone='info' },
        @{ Label='Hareketsiz'; Value=$inactiveCount; Tone=$(if ($inactiveCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Kota aşımı'; Value=$overQuotaCount; Tone=$(if ($overQuotaCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $odNotes = @(
        "Son $InactiveDays günden uzun süredir değişmeyen OneDrive alanları hareketsiz sayılır.",
        'Kullanıcı ayrıldıysa OneDrive içeriğini yöneticiye devredin; kota aşımı olan alanları büyütün veya temizleyin.'
    )

    $null = Export-M365Report -Data $results `
        -Title 'OneDrive Kullanım ve Depolama Raporu' `
        -Subtitle "OneDrive alanları, kota kullanımı ve hareketsizlik (>$InactiveDays gün)" `
        -BaseName 'OneDrive_Kullanim' `
        -Columns $odCols -Summary $odSummary -Notes $odNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'ok'; 'Inactive' = 'warn'; 'Over Quota' = 'bad' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' }; IsOverQuota = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No OneDrive sites found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
