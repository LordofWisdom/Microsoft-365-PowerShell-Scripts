function Get-M365MailboxDatabase {
    <#
    .SYNOPSIS
        Posta kutularinin veritabanina gore dagilimini sayar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [switch]$ArchiveOnly
    )
    Clear-M365ReadError
    Write-Host "Retrieving mailboxes..." -ForegroundColor Cyan
    $rows = @()

    $mailboxes = @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop)
    Write-Host "Found $($mailboxes.Count) mailbox(es). Aggregating by database...`n" -ForegroundColor Green

    $groups = $mailboxes | Group-Object -Property { [string](Get-M365PropValue $_ 'Database') }

    $progressCounter = 0
    foreach ($g in $groups) {
        $progressCounter++
        if ($groups.Count -gt 0) {
            Write-Progress -Activity "Processing Databases" -Status "Database $progressCounter of $($groups.Count)" -PercentComplete (($progressCounter / $groups.Count) * 100)
        }

        $dbName = if ($g.Name) { $g.Name } else { 'Exchange Online (atanmamış)' }
        $userMbx = 0; $sharedMbx = 0; $archiveEnabled = 0; $autoExpanding = 0; $total = 0

        foreach ($mbx in $g.Group) {
            $archiveStatus = [string](Get-M365PropValue $mbx 'ArchiveStatus')
            $isArchive = ($archiveStatus -and $archiveStatus -ne 'None')
            if ($ArchiveOnly -and -not $isArchive) { continue }

            $total++
            $type = [string](Get-M365PropValue $mbx 'RecipientTypeDetails')
            if ($type -eq 'UserMailbox') { $userMbx++ }
            if ($type -eq 'SharedMailbox') { $sharedMbx++ }
            if ($isArchive) { $archiveEnabled++ }
            if ([bool](Get-M365PropValue $mbx 'AutoExpandingArchiveEnabled')) { $autoExpanding++ }
        }

        if ($total -eq 0) { continue }

        $rows += [PSCustomObject]@{
            Database = $dbName
            MailboxCount = $total
            UserMailboxCount = $userMbx
            SharedMailboxCount = $sharedMbx
            ArchiveEnabledCount = $archiveEnabled
            AutoExpandingArchiveCount = $autoExpanding
            OtherMailboxCount = ($total - $userMbx - $sharedMbx)
        }
    }

    Write-Progress -Activity "Processing Databases" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
