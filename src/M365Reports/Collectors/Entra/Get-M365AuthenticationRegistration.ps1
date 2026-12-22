function Get-M365AuthenticationRegistration {
    <#
    .SYNOPSIS
        Kullanici bazinda MFA, SSPR ve parolasiz kayit durumunu toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'AuditLog.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: MfaRegistered, SsprRegistered, Passwordless, AdminsNoMfa.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    $registrationDetails = @(Get-MgReportAuthenticationMethodUserRegistrationDetail -All -ErrorAction Stop)
    $userTotal = $registrationDetails.Count
    Write-Host "Retrieved $userTotal user registration record(s).`n" -ForegroundColor Green

    # foreach ciktisi dogrudan atanir: '+=' her ogede diziyi kopyalar (O(n^2), TA-08 / IP-18).
    $rows = @(foreach ($detail in $registrationDetails) {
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

    $mfaRegistered = @($rows | Where-Object { $_.IsMfaRegistered -eq $true }).Count
    $ssprRegistered = @($rows | Where-Object { $_.IsSsprRegistered -eq $true }).Count
    $passwordless = @($rows | Where-Object { $_.IsPasswordlessCapable -eq $true }).Count
    $adminsNoMfa = @($rows | Where-Object { $_.IsAdmin -eq $true -and $_.IsMfaRegistered -ne $true }).Count

    $notes = @(
        'MFA kaydı olmayan yöneticileri derhal MFA''ya kaydedin; koşullu erişimle MFA zorunlu kılın.',
        'Bu veri Entra ID tarafından 36 saate kadar gecikmeli güncellenebilir (Microsoft Learn).',
        'Devre dışı ve geçici silinmiş hesaplar bu rapora girmez; onların MFA durumu için 11 numaralı scripti kullanın.'
    )

    return New-M365ReportResult -Rows $rows `
        -Summary ([ordered]@{ MfaRegistered = $mfaRegistered; SsprRegistered = $ssprRegistered; Passwordless = $passwordless; AdminsNoMfa = $adminsNoMfa }) `
        -Notes $notes
}
