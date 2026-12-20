<#
====================================================================================
Script Name: Get-M365MFAStatusReport.ps1
Description: Multi-Factor Authentication status and enforcement report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
====================================================================================

SCRIPT HIGHLIGHTS:
• Shows MFA registration status for all users
• Identifies users without MFA enabled
• Lists MFA methods configured per user
• Highlights privileged accounts without MFA
• Supports filtering by MFA status or method
• Generates security compliance reports
• Exports detailed MFA inventory
• MFA-compatible Microsoft Graph authentication

====================================================================================
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [switch]$UnregisteredOnly,
    
    [Parameter(Mandatory=$false)]
    [switch]$PrivilegedUsersOnly,
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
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
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.SignIns", "Microsoft.Graph.Users")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $context = Connect-M365GraphService -Scopes @("UserAuthenticationMethod.Read.All", "User.Read.All", "Directory.Read.All")
    Write-Host "Tenant ID: $($context.TenantId)" -ForegroundColor White
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -ErrorRecord $_
}


# Retrieve users
Write-Host "Retrieving user accounts and MFA status..." -ForegroundColor Cyan
$results = @()
$unregisteredCount = 0
$registeredCount = 0
$unknownCount = 0
$firstReadError = ''

try {
    if ($UserPrincipalName) {
        $users = Get-MgUser -UserId $UserPrincipalName -Property Id, DisplayName, UserPrincipalName, AccountEnabled, UserType
        $users = @($users)
    }
    else {
        $users = @(Get-MgUser -All -Property Id, DisplayName, UserPrincipalName, AccountEnabled, UserType -Filter "userType eq 'Member'")
    }
    
    Write-Host "Found $($users.Count) user(s). Checking MFA registration status...`n" -ForegroundColor Green
    
    $progressCounter = 0
    
    foreach ($user in $users) {
        $progressCounter++
        Write-Progress -Activity "Checking MFA Status" -Status "User $progressCounter of $($users.Count): $($user.UserPrincipalName)" -PercentComplete (($progressCounter / $users.Count) * 100)
        
        try {
            # Get authentication methods for user
            # Okunamazsa kullanici "MFA yok" sayilmaz; durumu Unknown olur (Faz 3.5).
            $readError = ''
            try { $authMethods = @(Get-MgUserAuthenticationMethod -UserId $user.Id -ErrorAction Stop) }
            catch {
                $authMethods = @()
                $readError = $_.Exception.Message
                if (-not $firstReadError) { $firstReadError = $readError }
            }
            
            $mfaMethods = @()
            $hasMFA = $false
            $phoneCount = 0
            $emailCount = 0
            $appCount = 0
            $fido2Count = 0
            
            if ($authMethods) {
                foreach ($method in $authMethods) {
                    $methodType = $method.AdditionalProperties.'@odata.type'
                    
                    switch -Wildcard ($methodType) {
                        "*phoneAuthentication*" {
                            $phoneCount++
                            $mfaMethods += "Phone"
                            $hasMFA = $true
                        }
                        "*emailAuthentication*" {
                            $emailCount++
                            $mfaMethods += "Email"
                        }
                        "*microsoftAuthenticator*" {
                            $appCount++
                            $mfaMethods += "Authenticator App"
                            $hasMFA = $true
                        }
                        "*softwareOath*" {
                            $mfaMethods += "Software Token"
                            $hasMFA = $true
                        }
                        "*fido2*" {
                            $fido2Count++
                            $mfaMethods += "FIDO2 Security Key"
                            $hasMFA = $true
                        }
                        "*windowsHelloForBusiness*" {
                            $mfaMethods += "Windows Hello"
                            $hasMFA = $true
                        }
                    }
                }
            }
            
            $mfaStatus = if ($readError) { "Unknown" } elseif ($hasMFA) { "Registered" } else { "Not Registered" }
            
            if ($readError) {
                $unknownCount++
            } elseif ($hasMFA) {
                $registeredCount++
            } else {
                $unregisteredCount++
            }
            
            # Skip if filtering
            if ($UnregisteredOnly -and $hasMFA) {
                continue
            }
            
            $obj = [PSCustomObject]@{
                DisplayName = $user.DisplayName
                UserPrincipalName = $user.UserPrincipalName
                AccountEnabled = $user.AccountEnabled
                MFAStatus = $mfaStatus
                MFAMethods = if ($readError) { "Okunamadı: $readError" } else { ($mfaMethods | Select-Object -Unique) -join "; " }
                MethodCount = @($mfaMethods | Select-Object -Unique).Count
                PhoneAuth = $phoneCount
                EmailAuth = $emailCount
                AuthenticatorApp = $appCount
                FIDO2Key = $fido2Count
                UserType = $user.UserType
                RiskLevel = if ($readError) { "Unknown" } elseif (-not $hasMFA -and $user.AccountEnabled) { "High" } elseif (-not $hasMFA) { "Medium" } else { "Low" }
            }
            
            $results += $obj
        }
        catch {
            Write-Warning "Error processing user $($user.UserPrincipalName): $_"
        }
    }
    
    Write-Progress -Activity "Checking MFA Status" -Completed
    if ($unknownCount -gt 0) {
        Add-M365ReadError -Source "MFA yöntemleri ($unknownCount kullanıcı; durumları Unknown)" -Message $firstReadError
    }
}
catch {
    Write-Host "Error retrieving users or authentication methods: $_" -ForegroundColor Red
    Disconnect-MgGraph | Out-Null
    Stop-M365Script -Message "Error retrieving users or authentication methods: $_" -Quiet -ErrorRecord $_
}

# Export and display results
# Counters cover every analyzed user; $results may be filtered by -UnregisteredOnly
$analyzedCount = $registeredCount + $unregisteredCount + $unknownCount
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "MFA Status Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Users Analyzed: $analyzedCount" -ForegroundColor White
    if ($UnregisteredOnly) { Write-Host "  Rows in report (-UnregisteredOnly): $($results.Count)" -ForegroundColor White }
    Write-Host "  Users with MFA Registered: $registeredCount" -ForegroundColor Green
    Write-Host "  Users without MFA: $unregisteredCount" -ForegroundColor Red
    Write-Host "  MFA Registration Rate: $([math]::Round(($registeredCount / $analyzedCount) * 100, 2))%" -ForegroundColor White
    Write-Host "  High Risk Users (No MFA + Enabled): $(@($results | Where-Object { $_.RiskLevel -eq 'High' }).Count)" -ForegroundColor Red
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    if ($unregisteredCount -gt 0) {
        Write-Host "SECURITY RECOMMENDATION:" -ForegroundColor Red
        Write-Host "Enable MFA enforcement for all users to improve security posture.`n" -ForegroundColor Yellow
    }
    
    # Display sample results
    Write-Host "Sample Results (First 10):" -ForegroundColor Yellow
    $results | Select-Object -First 10 | Format-Table DisplayName, UserPrincipalName, MFAStatus, MFAMethods, RiskLevel -AutoSize
    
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
    $highRisk = @($results | Where-Object { $_.RiskLevel -eq 'High' }).Count
    $mfaRate  = [math]::Round(($registeredCount / $analyzedCount) * 100, 1)
    $mfaSummary = @(
        @{ Label = 'İncelenen kullanıcı'; Value = $analyzedCount },
        @{ Label = 'MFA kayıtlı';         Value = $registeredCount;   Tone = 'ok' },
        @{ Label = 'MFA kayıtsız';        Value = $unregisteredCount; Tone = $(if ($unregisteredCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'MFA durumu okunamadı'; Value = $unknownCount; Tone = $(if ($unknownCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label = 'MFA kayıt oranı (%)'; Value = $mfaRate; Tone = $(if ($mfaRate -ge 95) { 'ok' } elseif ($mfaRate -ge 80) { 'warn' } else { 'bad' }) },
        @{ Label = 'Yüksek risk (aktif + MFA yok)'; Value = $highRisk; Tone = $(if ($highRisk -gt 0) { 'bad' } else { 'ok' }) }
    )
    $mfaNotes = @()
    if ($UnregisteredOnly) { $mfaNotes += "-UnregisteredOnly: tabloda yalnızca MFA kaydı olmayan veya durumu okunamayan $($results.Count) kullanıcı var. Özet kartları incelenen tüm kullanıcıları ($analyzedCount) kapsar." }
    if ($unregisteredCount -gt 0) { $mfaNotes += 'MFA kaydı olmayan hesaplar için MFA zorunluluğu (Conditional Access / güvenlik varsayılanları) etkinleştirilmelidir.' }

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 MFA Durum Raporu' `
        -Subtitle 'Kullanıcıların çok faktörlü kimlik doğrulama kayıt durumu' `
        -BaseName 'M365_MFA_Durumu' `
        -Columns $mfaCols -Summary $mfaSummary -Notes $mfaNotes `
        -BadgeRules @{ MFAStatus = @{ 'Registered' = 'ok'; 'Not Registered' = 'bad'; 'Unknown' = 'warn' }; RiskLevel = @{ 'High' = 'bad'; 'Medium' = 'warn'; 'Low' = 'ok'; 'Unknown' = 'warn' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect

Write-Host "Script completed successfully.`n" -ForegroundColor Green
