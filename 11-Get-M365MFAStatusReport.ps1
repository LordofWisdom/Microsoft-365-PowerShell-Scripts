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
• -PrivilegedUsersOnly: only users with an active Entra role assignment (direct or via group)
• -UseRegistrationReport: one bulk report query instead of one call per user (up to 36 h
  latency; disabled users not listed; AuditLog.Read.All + Reports Reader; may need Entra ID P1/P2)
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

# -PrivilegedUsersOnly (Faz 4.5, IP-09): etkin dizin rolu atamalari (v1.0 unifiedRoleAssignment,
# $expand=principal). Gruba atanan rollerde grubun gecisli kullanici uyeleri eklenir. Izin: mevcut
# Directory.Read.All (Learn: List unifiedRoleAssignments, List group transitive members).
# PIM 'uygun' (eligible) atamalar etkin olmadigi icin dahil degildir.
$privilegedIds = $null
if ($PrivilegedUsersOnly) {
    Write-Host "Retrieving active directory role assignments (-PrivilegedUsersOnly)..." -ForegroundColor Cyan
    try {
        $roleAssignments = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?$expand=principal')
    }
    catch {
        # Filtre uygulanamiyorsa tum kullanicilari "ayricalikli" diye raporlamak yaniltici olur.
        Stop-M365Script -Message "-PrivilegedUsersOnly: role assignments could not be read; the filter cannot be applied: $($_.Exception.Message)" -ErrorRecord $_
    }
    $privilegedIds = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $roleGroupIds = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ra in $roleAssignments) {
        $principalId = [string](Get-M365PropValue $ra 'principalId')
        $principalType = [string](Get-M365PropValue (Get-M365PropValue $ra 'principal') '@odata.type')
        if ($principalType -eq '#microsoft.graph.user') { $null = $privilegedIds.Add($principalId) }
        elseif ($principalType -eq '#microsoft.graph.group') { $null = $roleGroupIds.Add($principalId) }
    }
    foreach ($gid in $roleGroupIds) {
        try {
            foreach ($m in @(Get-M365GraphAll -Uri "https://graph.microsoft.com/v1.0/groups/$gid/transitiveMembers")) {
                if ([string](Get-M365PropValue $m '@odata.type') -eq '#microsoft.graph.user') {
                    $null = $privilegedIds.Add([string](Get-M365PropValue $m 'id'))
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Rol atanmış grubun üyeleri (transitiveMembers)' -Message $_.Exception.Message
        }
    }
    Write-Host "  Users with an active role assignment: $($privilegedIds.Count) (role-assigned groups: $($roleGroupIds.Count))" -ForegroundColor White
}


# -UseRegistrationReport (Faz 4.6, IP-18): kullanici basina Get-MgUserAuthenticationMethod yerine
# tek sayfali koleksiyon (v1.0 reports/authenticationMethods/userRegistrationDetails). Learn:
# devre disi / gecici silinmis kullanicilar listelenmez, veri 36 saate kadar gecikmeli olabilir.
# Rapor okunamazsa sessizce kullanici basina okumaya donulmez; script durur.
$regById = $null
$notInReport = 0
if ($UseRegistrationReport) {
    Write-Host "Retrieving user registration details (single report query)..." -ForegroundColor Cyan
    try {
        $regDetails = @(Get-MgReportAuthenticationMethodUserRegistrationDetail -All -ErrorAction Stop)
    }
    catch {
        Write-Host "Tip: run without -UseRegistrationReport to read methods per user (UserAuthenticationMethod.Read.All)." -ForegroundColor Yellow
        Stop-M365Script -Message "-UseRegistrationReport: user registration details could not be read (AuditLog.Read.All, Reports Reader role and possibly Entra ID P1/P2 required): $($_.Exception.Message)" -ErrorRecord $_
    }
    $regById = @{}
    foreach ($d in $regDetails) {
        $rid = [string](Get-M365PropValue $d 'Id')
        if ($rid) { $regById[$rid] = $d }
    }
    Write-Host "  Registration records: $($regById.Count)" -ForegroundColor White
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
    if ($null -ne $privilegedIds) {
        $users = @($users | Where-Object { $privilegedIds.Contains([string]$_.Id) })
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
            $authMethods = @()
            $mfaMethods = @()
            $hasMFA = $false
            $phoneCount = 0
            $emailCount = 0
            $appCount = 0
            $fido2Count = 0

            if ($null -ne $regById) {
                # Toplu rapor: MFA durumu Microsoft'un isMfaRegistered tanimi; yontemler methodsRegistered.
                # Yontem basina sayi bu kaynakta yok; turetilmez, hucre bos kalir (D-016).
                $phoneCount = $null; $emailCount = $null; $appCount = $null; $fido2Count = $null
                $detail = $regById[[string]$user.Id]
                if ($null -eq $detail) {
                    $readError = 'kayıt raporunda yok (devre dışı hesap veya rapor henüz güncellenmedi)'
                    $notInReport++
                }
                else {
                    $mfaMethods = @(Get-M365PropValue $detail 'MethodsRegistered' | Where-Object { $_ })
                    $hasMFA = [bool](Get-M365PropValue $detail 'IsMfaRegistered')
                }
            }
            else {
                try { $authMethods = @(Get-MgUserAuthenticationMethod -UserId $user.Id -ErrorAction Stop) }
                catch {
                    $authMethods = @()
                    $readError = $_.Exception.Message
                    if (-not $firstReadError) { $firstReadError = $readError }
                }
            }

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
            Add-M365ReadError -Source 'Rapora eklenemeyen kullanıcı' -Message "$($user.UserPrincipalName): $($_.Exception.Message)"
        }
    }
    
    Write-Progress -Activity "Checking MFA Status" -Completed
    if ($unknownCount -gt 0 -and $null -eq $regById) {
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
    if ($null -ne $regById) {
        $mfaNotes += "-UseRegistrationReport: MFA durumu Entra kimlik doğrulama yöntemleri raporundan (userRegistrationDetails, isMfaRegistered) okundu. Bu veri 36 saate kadar gecikmeli olabilir. Yöntem başına sayı (telefon, Authenticator, FIDO2) bu kaynakta olmadığı için o hücreler boştur."
        if ($notInReport -gt 0) { $mfaNotes += "DİKKAT: $notInReport kullanıcı kayıt raporunda yok (devre dışı hesaplar bu rapora girmez veya rapor henüz güncellenmedi); durumları Unknown. Bu kullanıcılar için scripti -UseRegistrationReport olmadan çalıştırın." }
    }
    if ($PrivilegedUsersOnly) { $mfaNotes += "-PrivilegedUsersOnly: yalnızca etkin Entra dizin rolü ataması olan (doğrudan veya rol atanmış grup üzerinden) üye kullanıcılar incelendi ($analyzedCount). PIM uygun (eligible) atamalar etkin olmadığı için dahil değildir; konuk hesaplar bu raporun kapsamı dışındadır." }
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
