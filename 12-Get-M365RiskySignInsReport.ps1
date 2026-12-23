<#
.SYNOPSIS
    Riskli oturum açmaları listeler.

.DESCRIPTION
    Entra ID oturum açma günlüğündeki düşük, orta ve yüksek riskli girişleri okur. Yalnızca
    etkileşimli kullanıcı girişlerini kapsar.
    Risk bilgisi Entra ID P2 lisansı ister. Lisans yoksa Microsoft risk alanlarını gizler; script bu
    durumda "riskli giriş yok" demez, hatayla durur.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER RiskLevel
    Yalnızca bu risk düzeyi. Varsayılan: All.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcıyı raporlar (ör. ad.soyad@contoso.com). Biçimi bağlanmadan önce denetlenir.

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
    .\12-Get-M365RiskySignInsReport.ps1

    Son 7 günün riskli girişlerini listeler.

.EXAMPLE
    .\12-Get-M365RiskySignInsReport.ps1 -RiskLevel high -StartDate (Get-Date).AddDays(-30)

    Son 30 günün yüksek riskli girişlerini listeler.

.EXAMPLE
    .\12-Get-M365RiskySignInsReport.ps1 -UserPrincipalName ad.soyad@contoso.com

    Tek kullanıcının riskli girişlerini listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Reports
    Graph izinleri: AuditLog.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("low","medium","high","All")]
    [string]$RiskLevel = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,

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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Risky Sign-Ins and Identity Protection Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse durur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Reports")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

if ($StartDate -ge $EndDate) {
    Stop-M365Script -Message "ERROR: StartDate must be earlier than EndDate."
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
# En az izin: GET /auditLogs/signIns yalnizca AuditLog.Read.All ister.
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("AuditLog.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving risky sign-ins from the Entra ID sign-in log..." -ForegroundColor Cyan
Write-Host "Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Yellow

try {
    $report = Get-M365RiskySignIn -StartDate $StartDate -EndDate $EndDate -RiskLevel $RiskLevel -UserPrincipalName $UserPrincipalName
}
catch {
    Write-Host "Error retrieving risky sign-ins: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: Sign-in logs require Entra ID P1/P2; risk details require Entra ID P2.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving risky sign-ins: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
$results = $report.Rows
$highRiskCount = $report.Summary.High
$mediumRiskCount = $report.Summary.Medium
$lowRiskCount = $report.Summary.Low
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Risky Sign-Ins Report Summary:" -ForegroundColor Green
    Write-Host "  Total Risky Sign-Ins: $($results.Count)" -ForegroundColor White
    Write-Host "  High Risk: $highRiskCount" -ForegroundColor Red
    Write-Host "  Medium Risk: $mediumRiskCount" -ForegroundColor Yellow
    Write-Host "  Low Risk: $lowRiskCount" -ForegroundColor Green
    Write-Host "  Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    
    # Group by risk state
    Write-Host "`n  Risk State Breakdown:" -ForegroundColor Cyan
    $results | Group-Object RiskState | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    # Top risky users
    if ($results.Count -gt 0) {
        Write-Host "`n  Top 5 Users with Risky Sign-Ins:" -ForegroundColor Cyan
        $results | Group-Object UserPrincipalName | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
            Write-Host "    $($_.Name): $($_.Count) risky sign-in(s)" -ForegroundColor Yellow
        }
    }
    
    $riskCols = @(
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='UserDisplayName'; Label='Ad Soyad' },
        @{ Name='RiskLevel'; Label='Giriş anındaki risk' },
        @{ Name='RiskLevelAggregated'; Label='Toplam risk' },
        @{ Name='RiskState'; Label='Risk durumu' },
        @{ Name='RiskDetail'; Label='Risk ayrıntısı' },
        @{ Name='RiskEventTypes'; Label='Risk olay türleri' },
        @{ Name='CreatedDateTime'; Label='Giriş zamanı' },
        @{ Name='AppDisplayName'; Label='Uygulama' },
        @{ Name='IPAddress'; Label='IP adresi' },
        @{ Name='Location'; Label='Konum' },
        @{ Name='IsInteractive'; Label='Etkileşimli' },
        @{ Name='CorrelationId'; Label='İlişki kimliği' }
    )
    $riskSummary = @(
        @{ Label='Toplam riskli giriş'; Value=$results.Count },
        @{ Label='Yüksek risk'; Value=$highRiskCount; Tone=$(if ($highRiskCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Orta risk'; Value=$mediumRiskCount; Tone=$(if ($mediumRiskCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Düşük risk'; Value=$lowRiskCount; Tone='info' }
    )

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Riskli Oturum Açmalar Raporu' `
        -Subtitle "Entra ID Identity Protection — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Riskli_Girisler' `
        -Columns $riskCols -Summary $riskSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ RiskLevel = @{ 'high' = 'bad'; 'medium' = 'warn'; 'low' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No risky sign-ins found matching the specified criteria." -ForegroundColor Green
    Write-Host "Date Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))" -ForegroundColor White
    if ($RiskLevel -ne "All") {
        Write-Host "Risk Level Filter: $RiskLevel" -ForegroundColor White
    }
    if ($UserPrincipalName) {
        Write-Host "User Filter: $UserPrincipalName" -ForegroundColor White
    }
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
