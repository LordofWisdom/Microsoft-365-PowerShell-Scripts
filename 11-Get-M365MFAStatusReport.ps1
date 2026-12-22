<#
.SYNOPSIS
    Kullanıcıların MFA kayıt durumunu listeler.

.DESCRIPTION
    Her kullanıcının kayıtlı kimlik doğrulama yöntemlerini okur. Raporda yazan, MFA'nın zorunlu
    tutulup tutulmadığı değil, kullanıcının MFA yöntemi kaydedip kaydetmediğidir. Okunamayan
    kullanıcılar "Unknown" olarak kalır.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER UnregisteredOnly
    Yalnızca MFA kaydı olmayan veya durumu okunamayan kullanıcıları listeler.

.PARAMETER PrivilegedUsersOnly
    Yalnızca etkin Entra rolü olan kullanıcıları inceler (doğrudan veya grup üzerinden). PIM uygun
    atamaları dahil değildir.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcıyı raporlar (ör. ad.soyad@contoso.com).

.PARAMETER UseRegistrationReport
    Kullanıcı başına sorgu yerine tek toplu rapor okur; büyük kiracılarda hızlıdır. Veri 36 saate
    kadar gecikebilir, devre dışı hesaplar "Unknown" görünür. AuditLog.Read.All izni ve Reports
    Reader gibi bir rol ister; Entra ID P1/P2 gerekebilir.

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
    .\11-Get-M365MFAStatusReport.ps1 -PrivilegedUsersOnly -UnregisteredOnly

    MFA kaydı olmayan yöneticileri listeler.

.EXAMPLE
    .\11-Get-M365MFAStatusReport.ps1 -UseRegistrationReport

    Bütün kullanıcıları toplu rapordan okur.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.SignIns, Microsoft.Graph.Reports, Microsoft.Graph.Users
    Graph izinleri: AuditLog.Read.All, Directory.Read.All, User.Read.All,
        UserAuthenticationMethod.Read.All
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$UnregisteredOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca etkin Entra dizin rolü ataması olan kullanıcılar (doğrudan veya rol atanabilir grup üzerinden; PIM uygun atamalar hariç)")]
    [switch]$PrivilegedUsersOnly,
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false, HelpMessage="Kullanıcı başına çağrı yerine tek toplu rapor (userRegistrationDetails): hızlı; ancak 36 saate kadar gecikmeli, devre dışı hesaplar Unknown, AuditLog.Read.All + Reports Reader gerekir, Entra ID P1/P2 gerekebilir")]
    [switch]$UseRegistrationReport,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

# Diger 75 scriptle ayni: tanimsiz degisken / olmayan ozellik erisimi hata versin.
Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 MFA Status Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    $requiredModules = @("Microsoft.Graph.Identity.SignIns", "Microsoft.Graph.Users")
    if ($UseRegistrationReport) { $requiredModules += "Microsoft.Graph.Reports" }
    Assert-M365Modules -Modules $requiredModules
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    # -UseRegistrationReport: userRegistrationDetails yalnizca AuditLog.Read.All ile okunur (Learn);
    # kullanici basina yontem okumasi yapilmadigi icin UserAuthenticationMethod.Read.All istenmez.
    $mfaScopes = if ($UseRegistrationReport) { @("AuditLog.Read.All", "User.Read.All", "Directory.Read.All") }
                 else { @("UserAuthenticationMethod.Read.All", "User.Read.All", "Directory.Read.All") }
    $context = Connect-M365GraphService -Scopes $mfaScopes
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365MfaStatus -UnregisteredOnly:$UnregisteredOnly -PrivilegedUsersOnly:$PrivilegedUsersOnly -UserPrincipalName $UserPrincipalName -UseRegistrationReport:$UseRegistrationReport
}
catch {
    Write-Host "Error retrieving users or authentication methods: $_" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving users or authentication methods: $_" -Quiet -ErrorRecord $_
}

$analyzedCount = $report.Summary.AnalyzedCount
$registeredCount = $report.Summary.RegisteredCount
$unregisteredCount = $report.Summary.UnregisteredCount
$unknownCount = $report.Summary.UnknownCount
$highRisk = $report.Summary.HighRisk

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "MFA Status Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Users Analyzed: $analyzedCount" -ForegroundColor White
    if ($UnregisteredOnly) { Write-Host "  Rows in report (-UnregisteredOnly): $($report.Rows.Count)" -ForegroundColor White }
    Write-Host "  Users with MFA Registered: $registeredCount" -ForegroundColor Green
    Write-Host "  Users without MFA: $unregisteredCount" -ForegroundColor Red
    Write-Host "  MFA Registration Rate: $([math]::Round(($registeredCount / $analyzedCount) * 100, 2))%" -ForegroundColor White
    Write-Host "  High Risk Users (No MFA + Enabled): $(@($report.Rows | Where-Object { $_.RiskLevel -eq 'High' }).Count)" -ForegroundColor Red
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    if ($unregisteredCount -gt 0) {
        Write-Host "SECURITY RECOMMENDATION:" -ForegroundColor Red
        Write-Host "Enable MFA enforcement for all users to improve security posture.`n" -ForegroundColor Yellow
    }
    
    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $report.Rows | Select-Object -First 10 | Format-Table DisplayName, UserPrincipalName, MFAStatus, MFAMethods, RiskLevel -AutoSize
    
    $mfaCols = @(
        @{ Name = 'DisplayName';       Label = 'Ad Soyad' },
        @{ Name = 'UserPrincipalName'; Label = 'Kullanıcı adı (UPN)' },
        @{ Name = 'AccountEnabled';    Label = 'Hesap aktif' },
        @{ Name = 'UserType';          Label = 'Kullanıcı türü' },
        @{ Name = 'MFAStatus';         Label = 'MFA durumu' },
        @{ Name = 'MFAMethods';        Label = 'MFA yöntemleri' },
        @{ Name = 'MethodCount';       Label = 'Yöntem sayısı' },
        @{ Name = 'PhoneAuth';         Label = 'Telefon' },
        @{ Name = 'AuthenticatorApp';  Label = 'Authenticator' },
        @{ Name = 'FIDO2Key';          Label = 'FIDO2 anahtar' },
        @{ Name = 'RiskLevel';         Label = 'Risk' }
    )
    $mfaRate  = [math]::Round(($registeredCount / $analyzedCount) * 100, 1)
    $mfaSummary = @(
        @{ Label = 'İncelenen kullanıcı'; Value = $analyzedCount },
        @{ Label = 'MFA kayıtlı';         Value = $registeredCount;   Tone = 'ok' },
        @{ Label = 'MFA kayıtsız';        Value = $unregisteredCount; Tone = $(if ($unregisteredCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'MFA durumu okunamadı'; Value = $unknownCount; Tone = $(if ($unknownCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'MFA kayıt oranı (%)'; Value = $mfaRate; Tone = $(if ($mfaRate -ge 95) { 'ok' } elseif ($mfaRate -ge 80) { 'warn' } else { 'bad' }) },
        @{ Label = 'Yüksek risk (aktif + MFA yok)'; Value = $highRisk; Tone = $(if ($highRisk -gt 0) { 'bad' } else { 'ok' }) }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 MFA Durum Raporu' `
        -Subtitle 'Kullanıcıların çok faktörlü kimlik doğrulama kayıt durumu' `
        -BaseName 'M365_MFA_Durumu' `
        -Columns $mfaCols -Summary $mfaSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ MFAStatus = @{ 'Registered' = 'ok'; 'Not Registered' = 'bad'; 'Unknown' = 'warn' }; RiskLevel = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Low' = 'ok'; 'Unknown' = 'warn' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "Script completed successfully.`n" -ForegroundColor Green
