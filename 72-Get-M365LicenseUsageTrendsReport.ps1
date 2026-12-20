<#
====================================================================================
Script Name: 72-Get-M365LicenseUsageTrendsReport.ps1
Description: License SKU utilization and capacity report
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
Write-Host "Microsoft 365 License Usage Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Organization.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

function Get-M365SkuFriendlyName {
    param([string]$PartNumber)
    switch ($PartNumber) {
        'SPB' { 'Microsoft 365 Business Premium' }
        'O365_BUSINESS_PREMIUM' { 'Microsoft 365 Business Standard' }
        'O365_BUSINESS_ESSENTIALS' { 'Microsoft 365 Business Basic' }
        'O365_BUSINESS' { 'Microsoft 365 Apps for Business' }
        'ENTERPRISEPACK' { 'Office 365 E3' }
        'ENTERPRISEPREMIUM' { 'Office 365 E5' }
        'SPE_E3' { 'Microsoft 365 E3' }
        'SPE_E5' { 'Microsoft 365 E5' }
        'EMSPREMIUM' { 'Enterprise Mobility + Security E5' }
        'ATP_ENTERPRISE' { 'Microsoft Defender for Office 365 P1' }
        'THREAT_INTELLIGENCE' { 'Microsoft Defender for Office 365 P2' }
        'POWER_BI_PRO' { 'Power BI Pro' }
        'POWER_BI_PREMIUM_PER_USER' { 'Power BI Premium Per User' }
        'TEAMS_EXPLORATORY' { 'Microsoft Teams Exploratory' }
        'FLOW_FREE' { 'Power Automate Free' }
        default { $PartNumber }
    }
}

$script:Results = @()
$totalAssigned = 0
$totalSeats = 0

Write-Host "Retrieving subscribed SKUs..." -ForegroundColor Cyan

try {
    $skus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
    Write-Host "Found $($skus.Count) SKU(s). Processing...`n" -ForegroundColor Green

    foreach ($sku in $skus) {
        $partNumber = [string](Get-M365PropValue $sku 'SkuPartNumber')
        $consumed = [int](Get-M365PropValue $sku 'ConsumedUnits')
        $prepaid = Get-M365PropValue $sku 'PrepaidUnits'
        $enabled = [int](Get-M365PropValue $prepaid 'Enabled')
        $available = $enabled - $consumed
        if ($available -lt 0) { $available = 0 }

        $totalAssigned += $consumed
        $totalSeats += $enabled

        $utilization = if ($enabled -gt 0) { [math]::Round(($consumed / $enabled) * 100, 1) } else { 0 }
        $servicePlans = @(Get-M365PropValue $sku 'ServicePlans' | Where-Object { $null -ne $_ })

        $script:Results += [PSCustomObject]@{
            SkuPartNumber = $partNumber
            FriendlyName = Get-M365SkuFriendlyName $partNumber
            SkuId = Get-M365PropValue $sku 'SkuId'
            Assigned = $consumed
            EnabledSeats = $enabled
            AvailableSeats = $available
            Utilization = "$utilization%"
            ServicePlanCount = $servicePlans.Count
            Suspended = [int](Get-M365PropValue $prepaid 'Suspended')
            Warning = [int](Get-M365PropValue $prepaid 'Warning')
        }
    }
}
catch {
    Write-Host "Error retrieving SKUs: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving SKUs: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $overallUtilization = if ($totalSeats -gt 0) { [math]::Round(($totalAssigned / $totalSeats) * 100, 1) } else { 0 }
    $freeSeats = $totalSeats - $totalAssigned

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Usage Summary:" -ForegroundColor Green
    Write-Host "  SKUs: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Assigned: $totalAssigned / $totalSeats" -ForegroundColor White
    Write-Host "  Free Seats: $freeSeats" -ForegroundColor Yellow
    Write-Host "  Overall Utilization: $overallUtilization%" -ForegroundColor Green

    $licCols = @(
        @{ Name='FriendlyName'; Label='Lisans' },
        @{ Name='SkuPartNumber'; Label='SKU kodu' },
        @{ Name='Assigned'; Label='Atanan' },
        @{ Name='EnabledSeats'; Label='Toplam koltuk' },
        @{ Name='AvailableSeats'; Label='Boş koltuk' },
        @{ Name='Utilization'; Label='Doluluk' },
        @{ Name='ServicePlanCount'; Label='Hizmet planı sayısı' },
        @{ Name='Suspended'; Label='Askıda' },
        @{ Name='Warning'; Label='Uyarı' },
        @{ Name='SkuId'; Label='SKU kimliği' }
    )
    $licSummary = @(
        @{ Label='SKU'; Value=$script:Results.Count },
        @{ Label='Atanan koltuk'; Value=$totalAssigned; Tone='ok' },
        @{ Label='Boş koltuk'; Value=$freeSeats; Tone=$(if ($freeSeats -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Doluluk'; Value="$overallUtilization%"; Tone='info' }
    )
    $licNotes = @(
        'Boş koltuklar maliyet israfıdır; kullanılmayan lisansları azaltmayı veya yeniden atamayı değerlendirin.',
        'Bu rapor anlık lisans doluluk görüntüsüdür; geçmişe dönük trend için Microsoft 365 kullanım raporlarını kullanın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Lisans Kullanım Raporu' `
        -Subtitle 'SKU bazında atanan, boş ve toplam koltuklar' `
        -BaseName 'M365_Lisans_Kullanim' `
        -Columns $licCols -Summary $licSummary -Notes $licNotes `
        -BadgeRules @{ AvailableSeats = @{ '0' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No license SKUs found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
