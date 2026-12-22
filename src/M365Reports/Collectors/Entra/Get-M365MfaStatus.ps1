function Get-M365MfaStatus {
    <#
    .SYNOPSIS
        Kullanicilarin MFA kayit durumunu toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'UserAuthenticationMethod.Read.All','User.Read.All','Directory.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: AnalyzedCount, RegisteredCount, UnregisteredCount, UnknownCount, HighRisk.
    #>
    [CmdletBinding()]
    param(
        [switch]$UnregisteredOnly,
        [switch]$PrivilegedUsersOnly,
        [string]$UserPrincipalName,
        [switch]$UseRegistrationReport
    )
    Clear-M365ReadError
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
            throw "-PrivilegedUsersOnly: role assignments could not be read; the filter cannot be applied: $($_.Exception.Message)"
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
            throw "-UseRegistrationReport: user registration details could not be read (AuditLog.Read.All, Reports Reader role and possibly Entra ID P1/P2 required): $($_.Exception.Message)"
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
    $rows = New-Object System.Collections.Generic.List[object]
    $unregisteredCount = 0
    $registeredCount = 0
    $unknownCount = 0
    $firstReadError = ''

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

            $rows.Add($obj)
        }
        catch {
            Add-M365ReadError -Source 'Rapora eklenemeyen kullanıcı' -Message "$($user.UserPrincipalName): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Checking MFA Status" -Completed
    if ($unknownCount -gt 0 -and $null -eq $regById) {
        Add-M365ReadError -Source "MFA yöntemleri ($unknownCount kullanıcı; durumları Unknown)" -Message $firstReadError
    }

    # Counters cover every analyzed user; $rows may be filtered by -UnregisteredOnly
    $analyzedCount = $registeredCount + $unregisteredCount + $unknownCount

    $highRisk = @($rows | Where-Object { $_.RiskLevel -eq 'High' }).Count

    $notes = @()
    if ($null -ne $regById) {
        $notes += "-UseRegistrationReport: MFA durumu Entra kimlik doğrulama yöntemleri raporundan (userRegistrationDetails, isMfaRegistered) okundu. Bu veri 36 saate kadar gecikmeli olabilir. Yöntem başına sayı (telefon, Authenticator, FIDO2) bu kaynakta olmadığı için o hücreler boştur."
        if ($notInReport -gt 0) { $notes += "DİKKAT: $notInReport kullanıcı kayıt raporunda yok (devre dışı hesaplar bu rapora girmez veya rapor henüz güncellenmedi); durumları Unknown. Bu kullanıcılar için scripti -UseRegistrationReport olmadan çalıştırın." }
    }
    if ($PrivilegedUsersOnly) { $notes += "-PrivilegedUsersOnly: yalnızca etkin Entra dizin rolü ataması olan (doğrudan veya rol atanmış grup üzerinden) üye kullanıcılar incelendi ($analyzedCount). PIM uygun (eligible) atamalar etkin olmadığı için dahil değildir; konuk hesaplar bu raporun kapsamı dışındadır." }
    if ($UnregisteredOnly) { $notes += "-UnregisteredOnly: tabloda yalnızca MFA kaydı olmayan veya durumu okunamayan $($rows.Count) kullanıcı var. Özet kartları incelenen tüm kullanıcıları ($analyzedCount) kapsar." }
    if ($unregisteredCount -gt 0) { $notes += 'MFA kaydı olmayan hesaplar için MFA zorunluluğu (Conditional Access / güvenlik varsayılanları) etkinleştirilmelidir.' }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ AnalyzedCount = $analyzedCount; RegisteredCount = $registeredCount; UnregisteredCount = $unregisteredCount; UnknownCount = $unknownCount; HighRisk = $highRisk }) `
        -Notes $notes
}
