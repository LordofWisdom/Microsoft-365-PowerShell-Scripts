function Get-M365MailboxPermission {
    <#
    .SYNOPSIS
        Posta kutusu izinlerini (FullAccess, SendAs, SendOnBehalf) toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [string]$UserPrincipalName,
        [ValidateSet("FullAccess","SendAs","SendOnBehalf","All")][string]$PermissionType = "All",
        [switch]$SharedMailboxesOnly
    )
    if ($UserPrincipalName) {
        $UserPrincipalName = $UserPrincipalName.Trim()
        if (-not (Test-M365UserPrincipalName $UserPrincipalName)) { throw "Gecersiz UserPrincipalName: '$UserPrincipalName'." }
    }
    Clear-M365ReadError
    # Retrieve mailboxes
    Write-Host "Retrieving mailboxes..." -ForegroundColor Cyan
    $rows = @()

    $filter = if ($UserPrincipalName) {
        "PrimarySmtpAddress -eq $(ConvertTo-M365OPathLiteral $UserPrincipalName)"
    } elseif ($SharedMailboxesOnly) {
        "RecipientTypeDetails -eq 'SharedMailbox'"
    } else {
        $null
    }

    if ($filter) {
        $mailboxes = Get-Mailbox -Filter $filter -ResultSize Unlimited
    } else {
        $mailboxes = Get-Mailbox -ResultSize Unlimited
    }

    Write-Host "Found $(@($mailboxes).Count) mailbox(es). Checking permissions...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Checking Permissions" -Status "Mailbox $progressCounter of $(@($mailboxes).Count)" -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)

        try {
            # FullAccess permissions
            if ($PermissionType -eq "All" -or $PermissionType -eq "FullAccess") {
                $fullAccessPerms = Get-MailboxPermission -Identity $mailbox.PrimarySmtpAddress | Where-Object {
                    $_.User -notlike "NT AUTHORITY\SELF" -and $_.User -notlike "S-1-5-*" -and $_.AccessRights -contains "FullAccess"
                }

                foreach ($perm in $fullAccessPerms) {
                    $rows += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $perm.User
                        PermissionType = "FullAccess"
                        AccessRights = ($perm.AccessRights -join ", ")
                        IsInherited = $perm.IsInherited
                        Deny = $perm.Deny
                    }
                }
            }

            # SendAs permissions
            if ($PermissionType -eq "All" -or $PermissionType -eq "SendAs") {
                $sendAsPerms = Get-RecipientPermission -Identity $mailbox.PrimarySmtpAddress | Where-Object {
                    $_.Trustee -notlike "NT AUTHORITY\SELF" -and $_.Trustee -notlike "S-1-5-*" -and $_.AccessRights -contains "SendAs"
                }

                foreach ($perm in $sendAsPerms) {
                    $rows += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $perm.Trustee
                        PermissionType = "SendAs"
                        AccessRights = ($perm.AccessRights -join ", ")
                        IsInherited = $perm.IsInherited
                        Deny = $false
                    }
                }
            }

            # SendOnBehalf permissions
            if (($PermissionType -eq "All" -or $PermissionType -eq "SendOnBehalf") -and $mailbox.GrantSendOnBehalfTo) {
                foreach ($delegate in $mailbox.GrantSendOnBehalfTo) {
                    $rows += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $delegate
                        PermissionType = "SendOnBehalf"
                        AccessRights = "SendOnBehalf"
                        IsInherited = $false
                        Deny = $false
                    }
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Posta kutusu izinleri (rapora eksik yansıyan kutular)' -Message "$($mailbox.PrimarySmtpAddress): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Checking Permissions" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
