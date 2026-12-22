function Get-M365GroupExpiration {
    <#
    .SYNOPSIS
        Grup sure sonu ilkesini ve gruplarin kalan suresini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Group.Read.All','Directory.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: GroupsTotal, ExpiredCount, ExpiringCount, NoExpiryCount, ExpirationEnabled, LifetimeDays, ManagedGroupTypes, PolicyFailed.
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(0, 3650)]
        [int]$ExpiringInDays = 30
    )
    Clear-M365ReadError
    # Read the Microsoft 365 group expiration policy (groupLifecyclePolicies, v1.0; one per tenant)
    # Learn: https://learn.microsoft.com/graph/api/resources/grouplifecyclepolicy
    $expirationEnabled = $false
    $lifetimeDays = $null
    $managedGroupTypes = $null

    $policyFailed = $false
    $policies = @(Invoke-M365Read -Source 'Grup süre sonu ilkesi (groupLifecyclePolicies)' -Failed ([ref]$policyFailed) -ScriptBlock { Get-MgGroupLifecyclePolicy -All })
    $policy = $policies | Select-Object -First 1
    if ($policy) {
        $managedGroupTypes = [string](Get-M365PropValue $policy 'ManagedGroupTypes')
        $parsed = 0
        if ([int]::TryParse([string](Get-M365PropValue $policy 'GroupLifetimeInDays'), [ref]$parsed)) { $lifetimeDays = $parsed }
        $expirationEnabled = ($managedGroupTypes -and $managedGroupTypes -ne 'None')
    }

    if ($policyFailed) { Write-Host "Group expiration policy could not be read." -ForegroundColor Red }
    else { Write-Host "Group expiration enabled: $expirationEnabled (applies to: $managedGroupTypes; lifetime: $lifetimeDays days)" -ForegroundColor Cyan }

    $rows = New-Object System.Collections.Generic.List[object]
    $groupsTotal = 0
    $expiredCount = 0
    $expiringCount = 0
    $noExpiryCount = 0

    $groups = @(Get-MgGroup -All -Property Id, DisplayName, Description, Mail, MailEnabled, SecurityEnabled, GroupTypes, Visibility, CreatedDateTime, ExpirationDateTime -ErrorAction Stop)
    $groupsTotal = $groups.Count
    Write-Host "Found $groupsTotal group(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($group in $groups) {
        $progressCounter++
        if ($groupsTotal -gt 0) {
            Write-Progress -Activity "Processing Groups" -Status "Group $progressCounter of $groupsTotal" -PercentComplete (($progressCounter / $groupsTotal) * 100)
        }

        $groupType = switch (Get-M365GroupKind $group) {
            'Microsoft 365' { 'Microsoft 365' }
            'Security' { 'Güvenlik' }
            'Mail-Enabled Security' { 'Güvenlik' }
            'Distribution' { 'Dağıtım' }
            default { 'Diğer' }
        }

        $createdRaw = Get-M365PropValue $group 'CreatedDateTime'
        $expiryRaw = ConvertFrom-M365ServiceTime (Get-M365PropValue $group 'ExpirationDateTime')

        # expirationDateTime is set by the service and moves on renewal; it is not derived from
        # createdDateTime (that would be wrong for renewed groups and for groups outside the policy)

        $daysLeft = $null
        $isExpired = $false
        $isExpiring = $false
        if ($expiryRaw) {
            $daysLeft = (New-TimeSpan -Start (Get-Date) -End ([datetime]$expiryRaw)).Days
            $isExpired = ([datetime]$expiryRaw -lt (Get-Date))   # .Days sifira yuvarlar; son 24 saatte dolan grup kacardi
            $isExpiring = (-not $isExpired -and $daysLeft -le $ExpiringInDays)
            if ($isExpired) { $expiredCount++ } elseif ($isExpiring) { $expiringCount++ }
        }
        else {
            $noExpiryCount++
        }

        $rows.Add([PSCustomObject]@{
            GroupName = Get-M365PropValue $group 'DisplayName'
            GroupType = $groupType
            Mail = Get-M365PropValue $group 'Mail'
            Visibility = Get-M365PropValue $group 'Visibility'
            CreatedDateTime = $createdRaw
            ExpirationDateTime = $expiryRaw
            DaysLeft = if ($null -ne $daysLeft) { $daysLeft } else { "N/A" }
            IsExpired = $isExpired
            IsExpiring = $isExpiring
            HasExpiry = ($null -ne $expiryRaw)
            Description = Get-M365PropValue $group 'Description'
            GroupId = Get-M365PropValue $group 'Id'
        })
    }

    Write-Progress -Activity "Processing Groups" -Completed

    $notes = @(
        'Süresi dolan grupların içeriğini yedekleyin; sahipleriyle iletişime geçerek süreyi uzatın veya grubu kapatın.',
        'Süre sonu ilkesi groupLifecyclePolicies kaynağından okunur (Microsoft Graph v1.0). Süre sonu tarihi her grubun expirationDateTime değeridir; yenilemede hizmet tarafından ileri alınır.',
        'İlke yalnızca Microsoft 365 gruplarına uygulanır. "Selected" kapsamında yalnızca ilkeye eklenen grupların süre sonu vardır; güvenlik ve dağıtım gruplarında süre sonu olmaz.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ GroupsTotal = $groupsTotal; ExpiredCount = $expiredCount; ExpiringCount = $expiringCount; NoExpiryCount = $noExpiryCount; ExpirationEnabled = $expirationEnabled; LifetimeDays = $lifetimeDays; ManagedGroupTypes = $managedGroupTypes; PolicyFailed = $policyFailed }) `
        -Notes $notes
}
