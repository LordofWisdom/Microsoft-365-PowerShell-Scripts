<#
====================================================================================
Script Name: 75-Get-AzureADAuthenticationMethodsReport.ps1
Description: Per-user authentication method registration report (Entra ID)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Version: 3.0
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Reports, Microsoft.Graph.Authentication
• AuditLog.Read.All (delegated) and a supported Entra role (Reports Reader vb.)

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
$script:Results = @()

try {
    $registrationDetails = @(Get-MgReportAuthenticationMethodUserRegistrationDetail -All -ErrorAction Stop)
    $userTotal = $registrationDetails.Count
    Write-Host "Retrieved $userTotal user registration record(s).`n" -ForegroundColor Green

    # foreach ciktisi dogrudan atanir: '+=' her ogede diziyi kopyalar (O(n^2), TA-08 / IP-18).
    $script:Results = @(foreach ($detail in $registrationDetails) {
        $methodsRegistered = @(Get-M365PropValue $detail 'MethodsRegistered' | Where-Object { $null -ne $_ })
        $systemPreferred = @(Get-M365PropValue $detail 'SystemPreferredAuthenticationMethods' | Where-Object { $null -ne $_ })

        [PSCustomObject]@{
            UserPrincipalName = Get-M365PropValue $detail 'UserPrincipalName'
            UserDisplayName = Get-M365PropValue $detail 'UserDisplayName'
            UserType = Get-M365PropValue $detail 'UserType'
            IsAdmin = Get-M365PropValue $detail 'IsAdmin'
            IsSsprRegistered = Get-M365PropValue $detail 'IsSsprRegistered'
            IsSsprEnabled = Get-M365PropValue $detail 'IsSsprEnabled'
            IsSsprCapable = Get-M365PropValue $detail 'IsSsprCapable'
            IsMfaRegistered = Get-M365PropValue $detail 'IsMfaRegistered'
            IsMfaCapable = Get-M365PropValue $detail 'IsMfaCapable'
            IsPasswordlessCapable = Get-M365PropValue $detail 'IsPasswordlessCapable'
            MethodsRegistered = if ($methodsRegistered.Count -gt 0) { $methodsRegistered -join '; ' } else { '' }
            IsSystemPreferredAuthenticationMethodEnabled = Get-M365PropValue $detail 'IsSystemPreferredAuthenticationMethodEnabled'
            SystemPreferredAuthenticationMethods = if ($systemPreferred.Count -gt 0) { $systemPreferred -join '; ' } else { '' }
            UserPreferredMethodForSecondaryAuthentication = Get-M365PropValue $detail 'UserPreferredMethodForSecondaryAuthentication'
            LastUpdatedDateTime = Get-M365PropValue $detail 'LastUpdatedDateTime'
        }
    })
    Write-Host "Processing complete.`n" -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving registration details: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Ensure the account has AuditLog.Read.All consent and a supported Entra role.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving registration details: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $mfaRegistered = @($script:Results | Where-Object { $_.IsMfaRegistered -eq $true }).Count
    $ssprRegistered = @($script:Results | Where-Object { $_.IsSsprRegistered -eq $true }).Count
    $passwordless = @($script:Results | Where-Object { $_.IsPasswordlessCapable -eq $true }).Count
    $adminsNoMfa = @($script:Results | Where-Object { $_.IsAdmin -eq $true -and $_.IsMfaRegistered -ne $true }).Count

    Write-Host "Summary: $($script:Results.Count) user record(s)" -ForegroundColor Green
    Write-Host "  MFA registered: $mfaRegistered / $($script:Results.Count)" -ForegroundColor White
    Write-Host "  SSPR registered: $ssprRegistered / $($script:Results.Count)" -ForegroundColor White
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
        @{ Label='Kullanıcı'; Value=$script:Results.Count },
        @{ Label='MFA kayıtlı'; Value=$mfaRegistered; Tone=$(if ($mfaRegistered -eq $script:Results.Count) { 'ok' } else { 'warn' }) },
        @{ Label='SSPR kayıtlı'; Value=$ssprRegistered; Tone='info' },
        @{ Label='Parolasız'; Value=$passwordless; Tone='info' },
        @{ Label='MFA olmayan yönetici'; Value=$adminsNoMfa; Tone=$(if ($adminsNoMfa -gt 0) { 'bad' } else { 'ok' }) }
    )
    $authNotes = @(
        'MFA kaydı olmayan yöneticileri derhal MFA''ya kaydedin; koşullu erişimle MFA zorunlu kılın.',
        'Bu veri Entra ID tarafından 36 saate kadar gecikmeli güncellenebilir (Microsoft Learn).',
        'Devre dışı ve geçici silinmiş hesaplar bu rapora girmez; onların MFA durumu için 11 numaralı scripti kullanın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Entra ID Kimlik Doğrulama Yöntemleri Raporu' `
        -Subtitle 'Kullanıcı bazında MFA, SSPR ve parolasız kayıt durumu' `
        -BaseName 'Entra_Kimlik_Dogrulama_Yontemleri' `
        -Columns $authCols -Summary $authSummary -Notes $authNotes `
        -BadgeRules @{ IsAdmin = @{ 'True' = 'info'; 'False' = '' }; IsMfaRegistered = @{ 'True' = 'ok'; 'False' = 'bad' }; IsSsprRegistered = @{ 'True' = 'ok'; 'False' = 'warn' }; IsPasswordlessCapable = @{ 'True' = 'ok'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No authentication method registration details were returned." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
