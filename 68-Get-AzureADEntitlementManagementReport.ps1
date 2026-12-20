<#
====================================================================================
Script Name: 68-Get-AzureADEntitlementManagementReport.ps1
Description: Entra ID Yetkilendirme Yönetimi (Entitlement Management) erişim paketleri
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: EntitlementManagement.Read.All

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Gizli (hidden) paketleri dahil et")]
    [switch]$IncludeHidden,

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
Write-Host "Entra ID Entitlement Management Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('EntitlementManagement.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving access packages..." -ForegroundColor Cyan
$script:Results = @()

try {
    # v1.0 accessPackage'ta 'catalogId' yok; katalog bir iliskidir ve $expand ile gelir (Learn: accessPackage).
    $packages = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/identityGovernance/entitlementManagement/accessPackages?$expand=catalog')
    Write-Host "Found $($packages.Count) access package(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($p in $packages) {
        $progressCounter++
        if ($packages.Count -gt 0) {
            Write-Progress -Activity "Processing Access Packages" -Status "Package $progressCounter of $($packages.Count)" -PercentComplete (($progressCounter / $packages.Count) * 100)
        }

        $hidden = [bool](Get-M365PropValue $p 'isHidden')
        if ($hidden -and -not $IncludeHidden) { continue }

        $script:Results += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $p 'displayName'
            Description = Get-M365PropValue $p 'description'
            IsHidden = $hidden
            CatalogName = Get-M365PropPath $p 'catalog.displayName'
            CatalogId = Get-M365PropPath $p 'catalog.id'
            CreatedDateTime = Get-M365PropValue $p 'createdDateTime'
            ModifiedDateTime = Get-M365PropValue $p 'modifiedDateTime'
            PackageId = Get-M365PropValue $p 'id'
        }
    }

    Write-Progress -Activity "Processing Access Packages" -Completed
}
catch {
    Write-Host "Error retrieving access packages: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving access packages: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $hiddenCount = @($script:Results | Where-Object { $_.IsHidden }).Count
    $visibleCount = $script:Results.Count - $hiddenCount
    $catalogCount = @($script:Results | Select-Object -ExpandProperty CatalogId -Unique).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Entitlement Management Summary:" -ForegroundColor Green
    Write-Host "  Total access packages: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Visible: $visibleCount" -ForegroundColor White
    Write-Host "  Hidden: $hiddenCount" -ForegroundColor Yellow
    Write-Host "  Catalogs used: $catalogCount" -ForegroundColor White

    $emCols = @(
        @{ Name='DisplayName'; Label='Paket adı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='IsHidden'; Label='Gizli' },
        @{ Name='CatalogName'; Label='Katalog' },
        @{ Name='CatalogId'; Label='Katalog kimliği' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='PackageId'; Label='Paket kimliği' }
    )
    $emSummary = @(
        @{ Label='Paket'; Value=$script:Results.Count },
        @{ Label='Görünür'; Value=$visibleCount; Tone='ok' },
        @{ Label='Gizli'; Value=$hiddenCount; Tone='warn' },
        @{ Label='Katalog'; Value=$catalogCount; Tone='info' }
    )
    $emNotes = @(
        'Erişim paketleri, onay akışları ve süre sınırlarıyla misafir/çalışan erişimini yönetir; paket sahiplerini güncel tutun.',
        'Gizli paketler yalnızca doğrudan bağlantıyla erişilebilir; kullanım amaçlarını belgeleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Entra ID Erişim Paketleri Raporu' `
        -Subtitle 'Yetkilendirme yönetimi paketleri, kataloglar ve görünürlük' `
        -BaseName 'Entra_Erisim_Paketleri' `
        -Columns $emCols -Summary $emSummary -Notes $emNotes `
        -BadgeRules @{ IsHidden = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No access packages found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
