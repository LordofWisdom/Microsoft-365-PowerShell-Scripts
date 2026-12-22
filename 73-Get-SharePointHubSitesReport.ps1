<#
====================================================================================
Script Name: 73-Get-SharePointHubSitesReport.ps1
Description: SharePoint Online hub sites inventory report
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
Write-Host "SharePoint Hub Sites Report" -ForegroundColor Green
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

Write-Host "Retrieving hub sites..." -ForegroundColor Cyan
$script:Results = @()

try {
    $hubs = @(Get-SPOHubSite)
    $hubTotal = $hubs.Count

    Write-Host "Found $hubTotal hub site(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($hub in $hubs) {
        $progressCounter++
        if ($hubTotal -gt 0) {
            Write-Progress -Activity "Processing Hub Sites" -Status "Hub $progressCounter of $hubTotal" -PercentComplete (($progressCounter / $hubTotal) * 100)
        }

        $permissions = @(Get-M365PropValue $hub 'Permissions')
        $hubId = Get-M365PropValue $hub 'ID'
        if (-not $hubId) { $hubId = Get-M365PropValue $hub 'Id' }

        $script:Results += [PSCustomObject]@{
            HubTitle = Get-M365PropValue $hub 'Title'
            HubId = $hubId
            SiteId = Get-M365PropValue $hub 'SiteId'
            Description = Get-M365PropValue $hub 'Description'
            PermissionCount = $permissions.Count
            Permissions = if ($permissions.Count -gt 0) { $permissions -join "; " } else { "None" }
        }
    }

    Write-Progress -Activity "Processing Hub Sites" -Completed
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $withPermissions = @($script:Results | Where-Object { $_.PermissionCount -gt 0 }).Count
    $withoutPermissions = $script:Results.Count - $withPermissions

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "Summary:" -ForegroundColor Green
    Write-Host "  Total Hub Sites: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  With Additional Permissions: $withPermissions" -ForegroundColor White
    Write-Host "  Without Additional Permissions: $withoutPermissions" -ForegroundColor Yellow

    $hubCols = @(
        @{ Name='HubTitle'; Label='Hub sitesi adı' },
        @{ Name='HubId'; Label='Hub kimliği' },
        @{ Name='SiteId'; Label='Site kimliği' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='PermissionCount'; Label='İzin sayısı' },
        @{ Name='Permissions'; Label='İzinler' }
    )
    $hubSummary = @(
        @{ Label='Hub sitesi'; Value=$script:Results.Count },
        @{ Label='Ek izinli'; Value=$withPermissions; Tone='info' },
        @{ Label='İzinsiz'; Value=$withoutPermissions; Tone=$(if ($withoutPermissions -gt 0) { 'warn' } else { 'ok' }) }
    )
    $hubNotes = @(
        'Hub siteleri kurumsal gezinme ve arama kapsamını belirler; sayısını ve yapılandırmasını düzenli gözden geçirin.',
        'Hub sitesi izinleri, hub''a bağlanabilecek site sahiplerini belirler.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'SharePoint Hub Siteleri Raporu' `
        -Subtitle 'Hub sitesi envanteri ve izin yapılandırması' `
        -BaseName 'SharePoint_Hub_Siteleri' `
        -Columns $hubCols -Summary $hubSummary -Notes $hubNotes `
        -BadgeRules @{ PermissionCount = @{ '0' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No hub sites found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
