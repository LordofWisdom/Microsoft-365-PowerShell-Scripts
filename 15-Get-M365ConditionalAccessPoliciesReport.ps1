<#
.SYNOPSIS
    Koşullu Erişim ilkelerini listeler.

.DESCRIPTION
    İlkelerin durumunu, kapsamını ve uyguladığı denetimleri yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER State
    Yalnızca bu durumdaki ilkeler. enabledForReportingButNotEnforced yalnızca raporlama modudur.
    Varsayılan: All.

.PARAMETER PolicyName
    Adında bu metin geçen ilkeler.

.PARAMETER EnabledOnly
    Yalnızca etkin ilkeleri listeler.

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
    .\15-Get-M365ConditionalAccessPoliciesReport.ps1 -EnabledOnly

    Etkin ilkeleri listeler.

.EXAMPLE
    .\15-Get-M365ConditionalAccessPoliciesReport.ps1 -State enabledForReportingButNotEnforced

    Yalnızca raporlama modundaki ilkeleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.SignIns
    Graph izinleri: Policy.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("enabled","disabled","enabledForReportingButNotEnforced","All")]
    [string]$State = "All",
    
    [Parameter(Mandatory=$false)]
    [string]$PolicyName,
    
    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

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
Write-Host "Microsoft 365 Conditional Access Policies Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("Policy.Read.All")
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve Conditional Access policies
Write-Host "Retrieving Conditional Access policies..." -ForegroundColor Cyan

try {
    $report = Get-M365ConditionalAccessPolicy -State $State -PolicyName $PolicyName -EnabledOnly:$EnabledOnly
}
catch {
    Write-Host "Error retrieving Conditional Access policies: $_" -ForegroundColor Red
    Write-Host "Note: This feature requires Azure AD Premium P1 or P2 licensing.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Conditional Access policies: $_" -Quiet -ErrorRecord $_
}

$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount
$reportOnlyCount = $report.Summary.ReportOnlyCount

# Export and display results
if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Conditional Access Policy Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Enabled Policies: $enabledCount" -ForegroundColor Green
    Write-Host "  Report-Only Policies: $reportOnlyCount" -ForegroundColor Yellow
    Write-Host "  Disabled Policies: $disabledCount" -ForegroundColor Red
    
    $caCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='State'; Label='Durum' },
        @{ Name='CreatedDateTime'; Label='Oluşturma' },
        @{ Name='ModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='IncludedUsers'; Label='Dahil kullanıcılar' },
        @{ Name='ExcludedUsers'; Label='Hariç kullanıcılar' },
        @{ Name='IncludedGroups'; Label='Dahil gruplar' },
        @{ Name='ExcludedGroups'; Label='Hariç gruplar' },
        @{ Name='IncludedRoles'; Label='Dahil roller' },
        @{ Name='ExcludedRoles'; Label='Hariç roller' },
        @{ Name='IncludedApplications'; Label='Dahil uygulamalar' },
        @{ Name='ExcludedApplications'; Label='Hariç uygulamalar' },
        @{ Name='IncludedPlatforms'; Label='Dahil platformlar' },
        @{ Name='ExcludedPlatforms'; Label='Hariç platformlar' },
        @{ Name='IncludedLocations'; Label='Dahil konumlar' },
        @{ Name='ExcludedLocations'; Label='Hariç konumlar' },
        @{ Name='ClientAppTypes'; Label='İstemci uygulama türleri' },
        @{ Name='SignInRiskLevels'; Label='Oturum risk düzeyleri' },
        @{ Name='UserRiskLevels'; Label='Kullanıcı risk düzeyleri' },
        @{ Name='GrantControls'; Label='Erişim denetimleri' },
        @{ Name='GrantOperator'; Label='Denetim operatörü' },
        @{ Name='SessionControls'; Label='Oturum denetimleri' }
    )
    $caSummary = @(
        @{ Label='Toplam ilke'; Value=$report.Rows.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Yalnızca rapor'; Value=$reportOnlyCount; Tone=$(if ($reportOnlyCount -gt 0) { 'warn' } else { 'info' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'bad' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Koşullu Erişim İlkeleri Raporu' `
        -Subtitle 'Entra ID Conditional Access ilkeleri ve yapılandırma özeti' `
        -BaseName 'M365_Kosullu_Erisim' `
        -Columns $caCols -Summary $caSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ State = @{ 'enabled' = 'ok'; 'disabled' = 'bad'; 'enabledForReportingButNotEnforced' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Conditional Access policies found matching the specified criteria." -ForegroundColor Yellow
    Write-Host "Note: Requires Azure AD Premium P1 or P2 licensing.`n" -ForegroundColor Cyan
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
