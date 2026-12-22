<#
.SYNOPSIS
    Entra ID Identity Protection risklerini listeler.

.DESCRIPTION
    Parametre verilmezse yalnızca riskli kullanıcı ve algılama sayılarını yazar. Ayrıntılar için
    aşağıdaki anahtarları kullanın. Riskli kullanıcılar Entra ID P2 lisansı ister.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER RiskLevel
    Yalnızca bu risk düzeyindeki kullanıcı ve algılamalar. Varsayılan: All.

.PARAMETER IncludeRiskyUsers
    Riskli kullanıcıları listeler.

.PARAMETER IncludeRiskDetections
    Risk algılamalarını listeler.

.PARAMETER ShowPolicies
    Kullanıcı veya oturum açma riski koşulu olan Koşullu Erişim ilkelerini listeler.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.EXAMPLE
    .\41-Get-AzureADIdentityProtectionReport.ps1 -IncludeRiskyUsers -RiskLevel High

    Yüksek riskli kullanıcıları listeler.

.EXAMPLE
    .\41-Get-AzureADIdentityProtectionReport.ps1 -ShowPolicies -IncludeRiskyUsers -IncludeRiskDetections

    Bütün bölümleri raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.SignIns
    Graph izinleri: IdentityRiskEvent.Read.All, IdentityRiskyUser.Read.All, Policy.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Low","Medium","High","All")]
    [string]$RiskLevel = "All",
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludeRiskyUsers,
    
    [Parameter(Mandatory=$false)]
    [switch]$IncludeRiskDetections,
    
    [Parameter(Mandatory=$false)]
    [switch]$ShowPolicies,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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
Write-Host "Azure AD Identity Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("IdentityRiskEvent.Read.All", "IdentityRiskyUser.Read.All", "Policy.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365IdentityRisk -RiskLevel $RiskLevel -IncludeRiskyUsers:$IncludeRiskyUsers -IncludeRiskDetections:$IncludeRiskDetections -ShowPolicies:$ShowPolicies
}
catch {
    Write-Host "Error collecting data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error collecting data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$riskyUserCount = $report.Summary.RiskyUserCount
$riskDetectionCount = $report.Summary.RiskDetectionCount
$riskyUsersFailed = $report.Summary.RiskyUsersFailed
$detectionsFailed = $report.Summary.DetectionsFailed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Identity Protection Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($report.Rows.Count)" -ForegroundColor White
    
    if ($IncludeRiskyUsers) {
        Write-Host "  Total Risky Users: $(if ($riskyUsersFailed) { 'okunamadı' } else { $riskyUserCount })" -ForegroundColor Red
        Write-Host "    High Risk: $(@($report.Rows | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'high' }).Count)" -ForegroundColor Red
        Write-Host "    Medium Risk: $(@($report.Rows | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'medium' }).Count)" -ForegroundColor Yellow
        Write-Host "    Low Risk: $(@($report.Rows | Where-Object { $_.Type -eq 'Risky User' -and $_.RiskLevel -eq 'low' }).Count)" -ForegroundColor Green
    }
    
    if ($IncludeRiskDetections) {
        Write-Host "  Total Risk Detections: $(if ($detectionsFailed) { 'okunamadı' } else { $riskDetectionCount })" -ForegroundColor Yellow
    }
    
    # Export to CSV
    $ipCols = @(
        @{ Name='Type'; Label='Tür' },
        @{ Name='Name'; Label='Ad / olay' },
        @{ Name='State'; Label='Durum' },
        @{ Name='RiskLevel'; Label='Risk düzeyi' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='DetectionType'; Label='Algılama türü' },
        @{ Name='RiskState'; Label='Risk durumu' },
        @{ Name='Details'; Label='Ayrıntı' },
        @{ Name='RiskLastUpdatedDateTime'; Label='Risk son güncelleme' },
        @{ Name='DetectedDateTime'; Label='Algılama zamanı' },
        @{ Name='Location'; Label='Şehir' },
        @{ Name='IPAddress'; Label='IP adresi' },
        @{ Name='Source'; Label='Kaynak' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' }
    )
    $ipSummary = @(
        @{ Label='Rapordaki kayıt'; Value=$report.Rows.Count },
        @{ Label='Riskli kullanıcı'; Value=$(if ($riskyUsersFailed) { 'Okunamadı' } elseif ($null -eq $riskyUserCount) { 'Sorgulanmadı' } else { $riskyUserCount }); Tone=$(if ($riskyUsersFailed) { 'warn' } elseif ($null -eq $riskyUserCount) { 'info' } elseif ($riskyUserCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Risk algılaması'; Value=$(if ($detectionsFailed) { 'Okunamadı' } elseif ($null -eq $riskDetectionCount) { 'Sorgulanmadı' } else { $riskDetectionCount }); Tone=$(if ($detectionsFailed) { 'warn' } elseif ($null -eq $riskDetectionCount) { 'info' } elseif ($riskDetectionCount -gt 0) { 'warn' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Azure AD Identity Protection Raporu' `
        -Subtitle 'Risk algılamaları, riskli kullanıcılar ve ilkeler' `
        -BaseName 'AzureAD_Identity_Protection' `
        -Columns $ipCols -Summary $ipSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ RiskLevel = @{ 'high' = 'bad'; 'medium' = 'warn'; 'low' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Identity Protection data found." -ForegroundColor Yellow
    Write-Host "Note: This feature requires Azure AD Premium P2 licensing.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
