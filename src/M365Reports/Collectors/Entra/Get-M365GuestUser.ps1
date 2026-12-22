function Get-M365GuestUser {
    <#
    .SYNOPSIS
        Konuk kullanicilari, son oturum acma ve istege bagli grup uyelikleriyle toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'User.Read.All','AuditLog.Read.All','Directory.Read.All'
        Kullanici listesi okunamazsa hata firlatir. Bir konugun grup uyelikleri okunamazsa bu,
        sonucun ReadErrors alaninda gorunur.
    .OUTPUTS
        M365Reports.ReportResult. Summary: GuestTotal, InactiveCount, DisabledCount (filtre oncesi).
    .EXAMPLE
        (Get-M365GuestUser -InactiveDays 180 -InactiveOnly).Rows
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 3650)][int]$InactiveDays = 90,
        [switch]$IncludeGroupMemberships,
        [switch]$InactiveOnly
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $inactiveCount = 0
    $disabledCount = 0

    $guests = @(Get-MgUser -Filter "userType eq 'Guest'" -All -Property Id, DisplayName, UserPrincipalName, Mail, CreatedDateTime, SignInActivity, ExternalUserState, AccountEnabled, CompanyName -ErrorAction Stop)
    $guestTotal = $guests.Count

    Write-Host "Found $guestTotal guest user(s). Analyzing activity...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($guest in $guests) {
        $progressCounter++
        if ($guestTotal -gt 0) {
            Write-Progress -Activity "Processing Guest Users" -Status "Guest $progressCounter of $guestTotal" -PercentComplete (($progressCounter / $guestTotal) * 100)
        }

        $signInRaw = Get-M365PropPath $guest 'SignInActivity.LastSignInDateTime'
        if (-not $signInRaw) { $signInRaw = Get-M365PropPath $guest 'SignInActivity.LastNonInteractiveSignInDateTime' }

        $signInRaw = ConvertFrom-M365ServiceTime $signInRaw
        $daysSinceSignIn = if ($signInRaw) {
            (New-TimeSpan -Start $signInRaw -End (Get-Date)).Days
        } else {
            $null
        }

        $isInactive = ($null -eq $daysSinceSignIn -or $daysSinceSignIn -gt $InactiveDays)
        if ($isInactive) { $inactiveCount++ }

        $isEnabled = [bool](Get-M365PropValue $guest 'AccountEnabled')
        if (-not $isEnabled) { $disabledCount++ }

        if ($InactiveOnly -and -not $isInactive) { continue }

        # Optional group memberships
        $groupCount = $null
        $groupNames = "Not Retrieved"
        if ($IncludeGroupMemberships) {
            $readFailed = $false
            $userId = [string](Get-M365PropValue $guest 'Id')
            $memberships = @(Invoke-M365Read -Source 'Konuk kullanıcı grup üyelikleri (Get-MgUserMemberOf)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MgUserMemberOf -UserId $userId -All })
            if ($readFailed) {
                $groupNames = 'Okunamadı'
            }
            else {
                # memberOf dizin rollerini ve yönetim birimlerini de döndürür; yalnızca gruplar sayılır.
                $memberships = @($memberships | Where-Object { [string](Get-M365GraphField $_ '@odata.type') -in @('', '#microsoft.graph.group') })
                $groupCount = $memberships.Count
                $names = @()
                foreach ($m in $memberships) {
                    $dn = Get-M365GraphField $m 'displayName'
                    if ($dn) { $names += $dn }
                }
                $groupNames = if ($names.Count -gt 0) { $names -join "; " } else { "None" }
            }
        }

        $rows.Add([PSCustomObject]@{
            DisplayName = Get-M365PropValue $guest 'DisplayName'
            UserPrincipalName = Get-M365PropValue $guest 'UserPrincipalName'
            Mail = Get-M365PropValue $guest 'Mail'
            CompanyName = Get-M365PropValue $guest 'CompanyName'
            AccountEnabled = $isEnabled
            ExternalUserState = Get-M365PropValue $guest 'ExternalUserState'
            CreatedDateTime = Get-M365PropValue $guest 'CreatedDateTime'
            LastSignInDateTime = $signInRaw
            DaysSinceSignIn = $daysSinceSignIn
            IsInactive = $isInactive
            GroupCount = $groupCount
            Groups = $groupNames
            UserId = Get-M365PropValue $guest 'Id'
        })
    }

    Write-Progress -Activity "Processing Guest Users" -Completed

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ GuestTotal = $guestTotal; InactiveCount = $inactiveCount; DisabledCount = $disabledCount }) `
        -Notes @(
            "Son $InactiveDays günden uzun süredir oturum açmayan konuklar hareketsiz sayılır; erişimlerini gözden geçirin.",
            'Kullanılmayan konuk hesaplarını kaldırın veya devre dışı bırakın; grup üyeliklerini düzenli denetleyin.'
        )
}
