function Get-M365TeamsVoiceUser {
    <#
    .SYNOPSIS
        Sesli arama ozelligi olan Teams kullanicilarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [switch]$EnterpriseVoiceOnly,
        [string]$Department
    )
    Clear-M365ReadError
    # Ilke alanlari metin degil, Name / Authority tasiyan nesnedir. Bos deger = dogrudan atama yok.
    function Get-TeamsPolicyName {
        param($Policy)
        if ($null -eq $Policy) { return '' }
        $name = [string](Get-M365PropValue $Policy 'Name')
        if ($name) { return $name }
        return [string]$Policy
    }

    Write-Host "Retrieving voice-enabled users..." -ForegroundColor Cyan
    $rows = @()

    $users = @(Get-CsOnlineUser)
    Write-Host "Found $($users.Count) Teams user(s). Filtering voice data...`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($u in $users) {
        $progressCounter++
        if ($users.Count -gt 0) {
            Write-Progress -Activity "Processing Users" -Status "User $progressCounter of $($users.Count)" -PercentComplete (($progressCounter / $users.Count) * 100)
        }

        $voiceEnabled = [bool](Get-M365PropValue $u 'EnterpriseVoiceEnabled')
        $lineUri = [string](Get-M365PropValue $u 'LineURI')

        # TelephoneNumbers: numara ve atama kategorisi (Primary / Private / Alternate) nesneleri.
        $numbers = @(Get-M365PropValue $u 'TelephoneNumbers' | Where-Object { $null -ne $_ } | ForEach-Object {
            $number = [string](Get-M365PropValue $_ 'TelephoneNumber')
            $category = [string](Get-M365PropValue $_ 'AssignmentCategory')
            if ($number -and $category) { "$number ($category)" } elseif ($number) { $number }
        })

        if ($EnterpriseVoiceOnly -and -not $voiceEnabled) { continue }
        # Varsayılan: sesle ilgili en az bir alan dolu olanları getir
        if (-not $EnterpriseVoiceOnly -and -not $voiceEnabled -and -not $lineUri -and $numbers.Count -eq 0) { continue }

        $dept = [string](Get-M365PropValue $u 'Department')
        if ($Department -and $dept -notlike "*$Department*") { continue }

        $rows += [PSCustomObject]@{
            UserPrincipalName = Get-M365PropValue $u 'UserPrincipalName'
            DisplayName = Get-M365PropValue $u 'DisplayName'
            Department = $dept
            EnterpriseVoiceEnabled = $voiceEnabled
            LineURI = $lineUri
            PhoneNumber = $numbers -join '; '
            OnlineVoiceRoutingPolicy = Get-TeamsPolicyName (Get-M365PropValue $u 'OnlineVoiceRoutingPolicy')
            TeamsCallingPolicy = Get-TeamsPolicyName (Get-M365PropValue $u 'TeamsCallingPolicy')
            TenantDialPlan = Get-TeamsPolicyName (Get-M365PropValue $u 'TenantDialPlan')
            ObjectId = Get-M365PropValue $u 'Identity'
        }
    }

    Write-Progress -Activity "Processing Users" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
