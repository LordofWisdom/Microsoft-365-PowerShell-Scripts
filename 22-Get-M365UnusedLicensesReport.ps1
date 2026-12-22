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
    $context = Connect-M365GraphService -Scopes @("LicenseAssignment.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365UnusedLicense -ShowCostEstimates:$ShowCostEstimates -MinimumUnused $MinimumUnused
}
catch {
    Write-Host "Error: $_" -ForegroundColor Red
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error: $_" -Quiet -ErrorRecord $_
}

$totalUnused = $report.Summary.TotalUnused
$totalWaste = $report.Summary.TotalWaste

# Export
if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Utilization Summary:" -ForegroundColor Green
    Write-Host "  Total License SKUs: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Total Unused Licenses: $totalUnused" -ForegroundColor Yellow
    
    if ($ShowCostEstimates -and $totalWaste -gt 0) {
        Write-Host "  Estimated Monthly Waste: `$$([math]::Round($totalWaste, 2))" -ForegroundColor Red
        Write-Host "  Estimated Annual Waste: `$$([math]::Round($totalWaste * 12, 2))" -ForegroundColor Red
    }
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    $report.Rows | Sort-Object UnusedLicenses -Descending | Select-Object -First 10 | Format-Table LicenseName, TotalLicenses, AssignedLicenses, UnusedLicenses, PercentUnused -AutoSize
    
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
        @{ Label = 'Lisans türü (SKU)'; Value = $report.Rows.Count },
        @{ Label = 'Boşta lisans';      Value = $totalUnused; Tone = $(if ($totalUnused -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($ShowCostEstimates -and $totalWaste -gt 0) {
        $unusedSummary += @{ Label = 'Tahmini aylık israf'; Value = [math]::Round($totalWaste, 2); Tone = 'bad' }
        $unusedSummary += @{ Label = 'Tahmini yıllık israf'; Value = [math]::Round($totalWaste * 12, 2); Tone = 'bad' }
    }
    $null = Export-M365Report -Data @($report.Rows | Sort-Object UnusedLicenses -Descending) `
        -Title 'Microsoft 365 Kullanılmayan Lisanslar Raporu' `
        -Subtitle 'Satın alınmış ama kullanıcıya atanmamış lisanslar' `
        -BaseName 'M365_Kullanilmayan_Lisanslar' `
        -Columns $unusedCols -Summary $unusedSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ Status = @{ 'High Waste' = 'bad'; 'Moderate Waste' = 'warn'; 'Low Waste' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No unused licenses found." -ForegroundColor Green
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread

# Comprehensive cleanup and summary
$EndTime = Get-Date
$Duration = $EndTime - $StartTime

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Execution Summary:" -ForegroundColor Green
Write-Host "  Duration: $($Duration.TotalSeconds) seconds" -ForegroundColor White
Write-Host "  Results: $($report.Rows.Count) items" -ForegroundColor White
Write-Host "  Errors: $(@(Get-M365ReadError).Count)" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Completed.`n" -ForegroundColor Green
