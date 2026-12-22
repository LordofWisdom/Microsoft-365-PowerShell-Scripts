<#
====================================================================================
Script Name: 34-Get-AzureADConditionalAccessSignInLogs.ps1
Description: Azure AD Conditional Access sign-in logs and policy evaluations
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
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("Success","Failure","All")]
    [string]$SignInStatus = "All",
    
    [Parameter(Mandatory=$false)]
    [switch]$FailedOnly,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Azure AD Conditional Access Sign-In Logs Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Reports")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate dates
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Invalid date range."
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @("AuditLog.Read.All", "Policy.Read.All")
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve sign-in logs
Write-Host "Retrieving Azure AD sign-in logs..." -ForegroundColor Cyan
Write-Host "Date range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor White

try {
    $report = Get-M365ConditionalAccessSignIn -StartDate $StartDate -EndDate $EndDate -UserPrincipalName $UserPrincipalName -SignInStatus $SignInStatus -FailedOnly:$FailedOnly
}
catch {
    Write-Host "Error: $_" -ForegroundColor Red
    # oturum acik birakilir (hata olsa da tekrar giris gerekmesin)
    Stop-M365Script -Message "Error: $_" -Quiet -ErrorRecord $_
}

$signInTotal = $report.Summary.SignInTotal
$successCount = $report.Summary.SuccessCount
$failureCount = $report.Summary.FailureCount
$caAppliedCount = $report.Summary.CaAppliedCount

# Export
if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Sign-In Log Summary:" -ForegroundColor Green
    Write-Host "  Total Sign-Ins: $($signInTotal)" -ForegroundColor White
    Write-Host "  Successful: $successCount" -ForegroundColor Green
    Write-Host "  Failed: $failureCount" -ForegroundColor Red
    Write-Host "  With CA Policies Applied: $caAppliedCount" -ForegroundColor Cyan
    
    $siCols = @(
        @{ Name='CreatedDateTime'; Label='Zaman' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='UserDisplayName'; Label='Ad Soyad' },
        @{ Name='AppDisplayName'; Label='Uygulama' },
        @{ Name='ClientAppUsed'; Label='İstemci uygulaması' },
        @{ Name='DeviceDetailBrowser'; Label='Tarayıcı' },
        @{ Name='DeviceDetailOS'; Label='İşletim sistemi' },
        @{ Name='Location'; Label='Şehir' },
        @{ Name='Country'; Label='Ülke' },
        @{ Name='IPAddress'; Label='IP adresi' },
        @{ Name='SignInStatus'; Label='Durum' },
        @{ Name='ErrorCode'; Label='Hata kodu' },
        @{ Name='FailureReason'; Label='Başarısızlık nedeni' },
        @{ Name='ConditionalAccessPolicies'; Label='Koşullu erişim sonucu' },
        @{ Name='IsInteractive'; Label='Etkileşimli' },
        @{ Name='RiskLevel'; Label='Risk düzeyi' },
        @{ Name='RiskState'; Label='Risk durumu' }
    )
    $siSummary = @(
        @{ Label='Toplam giriş'; Value=$signInTotal },
        @{ Label='Başarılı'; Value=$successCount; Tone='ok' },
        @{ Label='Başarısız'; Value=$failureCount; Tone=$(if ($failureCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='KA ilkesi uygulanan'; Value=$caAppliedCount; Tone='info' }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Azure AD Koşullu Erişim Giriş Günlükleri' `
        -Subtitle "Giriş kayıtları — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'AzureAD_KA_Giris_Loglari' `
        -Columns $siCols -Summary $siSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ SignInStatus = @{ 'Success' = 'ok'; 'Failure' = 'bad' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No sign-in logs found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
