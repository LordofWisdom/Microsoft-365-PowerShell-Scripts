<#
.SYNOPSIS
    Kullanıcıların kimlik doğrulama yöntemi kaydını listeler.

.DESCRIPTION
    MFA, parola sıfırlama (SSPR) ve parolasız oturum açma kaydını tek toplu rapordan okur. Reports
    Reader gibi bir Entra rolü gerekir. Veri gecikmeli olabilir ve devre dışı hesapları içermez.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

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
    .\75-Get-AzureADAuthenticationMethodsReport.ps1

    Bütün kullanıcıların kayıt durumunu raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication, Microsoft.Graph.Reports
    Graph izinleri: AuditLog.Read.All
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

Write-Host "`n================================================================================`n" -ForegroundColor Cyan
Write-Host "Entra ID Authentication Methods Report" -ForegroundColor Green
Write-Host "================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @('Microsoft.Graph.Reports','Microsoft.Graph.Authentication')
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('AuditLog.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving authentication method registration details..." -ForegroundColor Cyan

try {
    $report = Get-M365AuthenticationRegistration
}
catch {
    Write-Host "Error retrieving registration details: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Ensure the account has AuditLog.Read.All consent and a supported Entra role.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving registration details: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$mfaRegistered = $report.Summary.MfaRegistered
$ssprRegistered = $report.Summary.SsprRegistered
$passwordless = $report.Summary.Passwordless
$adminsNoMfa = $report.Summary.AdminsNoMfa

if ($report.Rows.Count -gt 0) {
    Write-Host "Summary: $($report.Rows.Count) user record(s)" -ForegroundColor Green
    Write-Host "  MFA registered: $mfaRegistered / $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  SSPR registered: $ssprRegistered / $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Passwordless capable: $passwordless" -ForegroundColor White
    Write-Host "  Admins without MFA: $adminsNoMfa" -ForegroundColor $(if ($adminsNoMfa -gt 0) { 'Red' } else { 'Green' })

    $authCols = @(
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='UserDisplayName'; Label='Görünen ad' },
        @{ Name='UserType'; Label='Kullanıcı türü' },
        @{ Name='IsAdmin'; Label='Yönetici' },
        @{ Name='IsSsprRegistered'; Label='SSPR kayıtlı' },
        @{ Name='IsSsprEnabled'; Label='SSPR etkin' },
        @{ Name='IsSsprCapable'; Label='SSPR yetenekli' },
        @{ Name='IsMfaRegistered'; Label='MFA kayıtlı' },
        @{ Name='IsMfaCapable'; Label='MFA yetenekli' },
        @{ Name='IsPasswordlessCapable'; Label='Parolasız yetenekli' },
        @{ Name='MethodsRegistered'; Label='Kayıtlı yöntemler' },
        @{ Name='IsSystemPreferredAuthenticationMethodEnabled'; Label='Sistem tercihi etkin' },
        @{ Name='SystemPreferredAuthenticationMethods'; Label='Sistem tercih yöntemleri' },
        @{ Name='UserPreferredMethodForSecondaryAuthentication'; Label='Kullanıcı tercih yöntemi' },
        @{ Name='LastUpdatedDateTime'; Label='Son güncelleme' }
    )
    $authSummary = @(
        @{ Label='Kullanıcı'; Value=$report.Rows.Count },
        @{ Label='MFA kayıtlı'; Value=$mfaRegistered; Tone=$(if ($mfaRegistered -eq $report.Rows.Count) { 'ok' } else { 'warn' }) },
        @{ Label='SSPR kayıtlı'; Value=$ssprRegistered; Tone='info' },
        @{ Label='Parolasız'; Value=$passwordless; Tone='info' },
        @{ Label='MFA olmayan yönetici'; Value=$adminsNoMfa; Tone=$(if ($adminsNoMfa -gt 0) { 'bad' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID Kimlik Doğrulama Yöntemleri Raporu' `
        -Subtitle 'Kullanıcı bazında MFA, SSPR ve parolasız kayıt durumu' `
        -BaseName 'Entra_Kimlik_Dogrulama_Yontemleri' `
        -Columns $authCols -Summary $authSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ IsAdmin = @{ 'True' = 'info'; 'False' = '' }; IsMfaRegistered = @{ 'True' = 'ok'; 'False' = 'bad' }; IsSsprRegistered = @{ 'True' = 'ok'; 'False' = 'warn' }; IsPasswordlessCapable = @{ 'True' = 'ok'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No authentication method registration details were returned." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
