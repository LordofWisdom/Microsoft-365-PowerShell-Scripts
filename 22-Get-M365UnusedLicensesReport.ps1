<#
====================================================================================
Script Name: 22-Get-M365UnusedLicensesReport.ps1
Description: Unused and Available License Inventory Report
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
    [switch]$ShowCostEstimates,
    
    [Parameter(Mandatory=$false)]
    [int]$MinimumUnused = 1,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
$ErrorActionPreference = "Stop"
$script:StartTime = Get-Date
$script:Results = @()
$script:ErrorCount = 0

# Display script information
Write-Host "Script: $($MyInvocation.MyCommand.Name)" -ForegroundColor Cyan
Write-Host "Started: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")" -ForegroundColor Cyan
Write-Host "" -ForegroundColor Cyan


Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Unused Licenses Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("Organization.Read.All", "Directory.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}


# License cost estimates (approximate monthly USD, per user)
$licenseCosts = @{
    "O365_BUSINESS_ESSENTIALS" = 6
    "O365_BUSINESS_PREMIUM"    = 12.50
    "SPB"                      = 22
    "O365_BUSINESS"            = 8.25
    "SPE_E3"                   = 36
    "SPE_E5"                   = 57
    "ENTERPRISEPREMIUM"        = 57
    "ENTERPRISEPACK"           = 23
    "STANDARDPACK"             = 12.50
    "POWER_BI_PRO"             = 10
    "DESKLESSPACK"             = 10
}

# SKU kodu -> urun adi (O365_BUSINESS_PREMIUM = Business STANDARD!)
$skuDisplayNames = @{
    "O365_BUSINESS_ESSENTIALS" = "Microsoft 365 Business Basic"
    "O365_BUSINESS_PREMIUM"    = "Microsoft 365 Business Standard"
    "SPB"                      = "Microsoft 365 Business Premium"
    "O365_BUSINESS"            = "Microsoft 365 Apps for business"
    "SMB_BUSINESS"             = "Microsoft 365 Business (eski)"
    "SMB_BUSINESS_ESSENTIALS"  = "Microsoft 365 Business Basic (eski)"
    "SMB_BUSINESS_PREMIUM"     = "Microsoft 365 Business Premium (eski)"
    "SPE_E3"                   = "Microsoft 365 E3"
    "SPE_E5"                   = "Microsoft 365 E5"
    "DESKLESSPACK"             = "Microsoft 365 F3"
    "ENTERPRISEPREMIUM"        = "Office 365 E5"
    "ENTERPRISEPACK"           = "Office 365 E3"
    "STANDARDPACK"             = "Office 365 E1"
    "AAD_PREMIUM"              = "Microsoft Entra ID P1"
    "AAD_PREMIUM_P2"           = "Microsoft Entra ID P2"
    "EMS"                      = "Enterprise Mobility + Security E3"
    "EMSPREMIUM"               = "Enterprise Mobility + Security E5"
    "INTUNE_A"                 = "Microsoft Intune Plan 1"
    "EXCHANGESTANDARD"         = "Exchange Online (Plan 1)"
    "EXCHANGEENTERPRISE"       = "Exchange Online (Plan 2)"
    "SHAREPOINTSTANDARD"       = "SharePoint Online (Plan 1)"
    "SHAREPOINTENTERPRISE"     = "SharePoint Online (Plan 2)"
    "TEAMS_EXPLORATORY"        = "Microsoft Teams Exploratory"
    "POWER_BI_PRO"             = "Power BI Pro"
    "POWER_BI_PREMIUM_PER_USER" = "Power BI Premium Per User"
    "POWER_BI_STANDARD"        = "Power BI Free"
    "PROJECTPROFESSIONAL"      = "Project Plan 3"
    "PROJECTPREMIUM"           = "Project Plan 5"
    "PROJECTESSENTIALS"        = "Project Plan 1"
    "VISIOCLIENT"              = "Visio Plan 2"
    "VISIONLINE"               = "Visio Plan 1"
    "STREAM"                   = "Microsoft Stream"
    "FLOW_FREE"                = "Power Automate Free"
    "POWERAPPS_VIRAL"          = "Power Apps Trial"
}

Write-Host "Retrieving license subscriptions..." -ForegroundColor Cyan
$script:Results = @()
$totalUnused = 0
$totalWaste = 0

try {
    $subscriptions = @(Get-MgSubscribedSku -All)
    
    Write-Host "Found $($subscriptions.Count) license SKU(s).`n" -ForegroundColor Green
    
    foreach ($sku in $subscriptions) {
        $enabled = $sku.PrepaidUnits.Enabled
        $consumed = $sku.ConsumedUnits
        $unused = $enabled - $consumed
        
        if ($unused -lt $MinimumUnused) {
            continue
        }
        
        $percentUnused = if ($enabled -gt 0) { [math]::Round(($unused / $enabled) * 100, 2) } else { 0 }
        
        # Estimate cost
        $monthlyCost = 0
        $estimatedWaste = 0
        
        if ($ShowCostEstimates -and $licenseCosts.ContainsKey($sku.SkuPartNumber)) {
            $monthlyCost = $licenseCosts[$sku.SkuPartNumber]
            $estimatedWaste = $unused * $monthlyCost
            $totalWaste += $estimatedWaste
        }
        
        $totalUnused += $unused
        
        $friendlyName = if ($skuDisplayNames.ContainsKey($sku.SkuPartNumber)) { $skuDisplayNames[$sku.SkuPartNumber] } else { $sku.SkuPartNumber }
        $script:Results += [PSCustomObject]@{
            LicenseName = $friendlyName
            LicenseSku = $sku.SkuPartNumber
            TotalLicenses = $enabled
            AssignedLicenses = $consumed
            UnusedLicenses = $unused
            PercentUnused = $percentUnused
            EstimatedMonthlyCost = if ($monthlyCost -gt 0) { $monthlyCost } else { "N/A" }
            EstimatedWaste = if ($estimatedWaste -gt 0) { [math]::Round($estimatedWaste, 2) } else { "N/A" }
            SkuId = $sku.SkuId
            Status = if ($percentUnused -gt 50) { "High Waste" } elseif ($percentUnused -gt 25) { "Moderate Waste" } else { "Low Waste" }
        }
    }
}
catch {
    Write-Host "Error: $_" -ForegroundColor Red
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error: $_" -Quiet -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Utilization Summary:" -ForegroundColor Green
    Write-Host "  Total License SKUs: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Total Unused Licenses: $totalUnused" -ForegroundColor Yellow
    
    if ($ShowCostEstimates -and $totalWaste -gt 0) {
        Write-Host "  Estimated Monthly Waste: `$$([math]::Round($totalWaste, 2))" -ForegroundColor Red
        Write-Host "  Estimated Annual Waste: `$$([math]::Round($totalWaste * 12, 2))" -ForegroundColor Red
    }
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    $script:Results | Sort-Object UnusedLicenses -Descending | Select-Object -First 10 | Format-Table LicenseName, TotalLicenses, AssignedLicenses, UnusedLicenses, PercentUnused -AutoSize
    
    $unusedCols = @(
        @{ Name = 'LicenseName';          Label = 'Lisans' },
        @{ Name = 'LicenseSku';           Label = 'Lisans kodu (SKU)' },
        @{ Name = 'TotalLicenses';        Label = 'Toplam' },
        @{ Name = 'AssignedLicenses';     Label = 'Atanmış' },
        @{ Name = 'UnusedLicenses';       Label = 'Boşta' },
        @{ Name = 'PercentUnused';        Label = 'Boşta (%)' },
        @{ Name = 'EstimatedMonthlyCost'; Label = 'Tahmini aylık maliyet' },
        @{ Name = 'EstimatedWaste';       Label = 'Tahmini israf' },
        @{ Name = 'Status';               Label = 'Durum' }
    )
    $unusedSummary = @(
        @{ Label = 'Lisans türü (SKU)'; Value = $script:Results.Count },
        @{ Label = 'Boşta lisans';      Value = $totalUnused; Tone = $(if ($totalUnused -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($ShowCostEstimates -and $totalWaste -gt 0) {
        $unusedSummary += @{ Label = 'Tahmini aylık israf'; Value = [math]::Round($totalWaste, 2); Tone = 'bad' }
        $unusedSummary += @{ Label = 'Tahmini yıllık israf'; Value = [math]::Round($totalWaste * 12, 2); Tone = 'bad' }
    }
    $null = Export-M365Report -Data @($script:Results | Sort-Object UnusedLicenses -Descending) `
        -Title 'Microsoft 365 Kullanılmayan Lisanslar Raporu' `
        -Subtitle 'Satın alınmış ama kullanıcıya atanmamış lisanslar' `
        -BaseName 'M365_Kullanilmayan_Lisanslar' `
        -Columns $unusedCols -Summary $unusedSummary `
        -BadgeRules @{ Status = @{ 'High Waste' = 'bad'; 'Moderate Waste' = 'warn'; 'Low Waste' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No unused licenses found." -ForegroundColor Green
}

Close-M365Session -Disconnect:$Disconnect

# Comprehensive cleanup and summary
$script:EndTime = Get-Date
$script:Duration = $script:EndTime - $script:StartTime

Write-Host "\n====================================================================================\n" -ForegroundColor Cyan
Write-Host "Execution Summary:" -ForegroundColor Green
Write-Host "  Duration: $($script:Duration.TotalSeconds) seconds" -ForegroundColor White
Write-Host "  Results: $($script:Results.Count) items" -ForegroundColor White
Write-Host "  Errors: $script:ErrorCount" -ForegroundColor White
Write-Host "\n====================================================================================\n" -ForegroundColor Cyan
Write-Host "Completed.`n" -ForegroundColor Green
