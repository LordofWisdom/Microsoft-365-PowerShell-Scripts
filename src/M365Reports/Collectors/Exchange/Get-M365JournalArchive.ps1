function Get-M365JournalArchive {
    <#
    .SYNOPSIS
        Gunlukleme (journal) kurallarini ve arsiv posta kutularini toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Okunamayan kaynaklar hata firlatmaz; ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: JournalingRuleCount, ArchiveEnabledCount, AutoExpandingCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeArchiveMailboxes,
        [switch]$ShowJournalingRules,
        [switch]$ArchiveEnabledOnly,
        [ValidateSet("All","Internal","External","Global")][string]$JournalScope = "All"
    )
    Clear-M365ReadError
    # Initialize results
    $rows = @()
    $journalingRuleCount = 0
    $archiveEnabledCount = 0
    $autoExpandingCount = 0

    # Retrieve journaling rules
    if ($ShowJournalingRules) {
        Write-Host "Retrieving journaling rules..." -ForegroundColor Cyan

        try {
            $journalRules = Get-JournalRule -ErrorAction Stop
            $journalingRuleCount = @($journalRules).Count

            Write-Host "Found $journalingRuleCount journaling rule(s).`n" -ForegroundColor Green

            foreach ($rule in $journalRules) {
                # Filter by scope
                if ($JournalScope -ne "All" -and $rule.Scope -ne $JournalScope) {
                    continue
                }

                $obj = [PSCustomObject]@{
                    Type = "JournalingRule"
                    Name = $rule.Name
                    Enabled = $rule.Enabled
                    Scope = $rule.Scope
                    Recipient = $rule.Recipient
                    JournalEmailAddress = $rule.JournalEmailAddress
                    # Bu uc alan New-JournalRule/Set-JournalRule belgesinde yok; nesnede yoksa bos kalir.
                    FullReport = Get-M365PropValue $rule 'FullReport'
                    LawfulInterception = Get-M365PropValue $rule 'LawfulInterception'
                    ExpiryDate = Get-M365PropValue $rule 'ExpiryDate'
                    RuleIdentity = $rule.Identity
                    ArchiveEnabled = "N/A"
                    ArchiveStatus = "N/A"
                    ArchiveQuota = "N/A"
                    AutoExpandingArchive = "N/A"
                }

                $rows += $obj
            }
        }
        catch {
            Add-M365ReadError -Source 'Günlük (journal) kuralları (Get-JournalRule)' -Message $_.Exception.Message
        }
    }

    # Retrieve archive mailbox information
    if ($IncludeArchiveMailboxes) {
        Write-Host "Retrieving mailboxes with archive information..." -ForegroundColor Cyan

        try {
            # Get mailboxes
            $mailboxes = Get-Mailbox -ResultSize Unlimited -ErrorAction Stop

            Write-Host "Found $(@($mailboxes).Count) mailbox(es). Checking archive status...`n" -ForegroundColor Green

            $progressCounter = 0

            foreach ($mailbox in $mailboxes) {
                $progressCounter++
                Write-Progress -Activity "Processing Mailboxes" -Status "Mailbox $progressCounter of $(@($mailboxes).Count): $($mailbox.DisplayName)" -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)

                $archiveEnabled = $mailbox.ArchiveStatus -ne "None"

                # Filter for archive-enabled only if specified
                if ($ArchiveEnabledOnly -and -not $archiveEnabled) {
                    continue
                }

                if ($archiveEnabled) {
                    $archiveEnabledCount++
                }

                # Get archive statistics if archive is enabled
                $archiveSize = "N/A"
                $archiveQuota = "N/A"
                $archiveWarningQuota = "N/A"

                if ($archiveEnabled) {
                    try {
                        $readFailed = $false
                        $archiveStats = Invoke-M365Read -Source 'Arşiv posta kutusu istatistikleri (Get-MailboxStatistics -Archive)' -Failed ([ref]$readFailed) -ScriptBlock { Get-MailboxStatistics -Identity $mailbox.UserPrincipalName -Archive }
                        if ($readFailed) { $archiveSize = 'Okunamadı' }

                        if ($archiveStats) {
                            $archiveSize = $archiveStats.TotalItemSize.ToString()
                            $archiveQuota = $mailbox.ArchiveQuota
                            $archiveWarningQuota = $mailbox.ArchiveWarningQuota
                        }
                    }
                    catch {
                        $archiveSize = 'Okunamadı'
                        Add-M365ReadError -Source 'Arşiv posta kutusu istatistikleri (Get-MailboxStatistics -Archive)' -Message $_.Exception.Message
                    }
                }

                # Check auto-expanding archive
                $autoExpanding = $mailbox.AutoExpandingArchiveEnabled
                if ($autoExpanding) {
                    $autoExpandingCount++
                }

                $obj = [PSCustomObject]@{
                    Type = "ArchiveMailbox"
                    Name = $mailbox.DisplayName
                    UserPrincipalName = $mailbox.UserPrincipalName
                    Enabled = "N/A"
                    Scope = "N/A"
                    Recipient = "N/A"
                    JournalEmailAddress = "N/A"
                    FullReport = "N/A"
                    LawfulInterception = "N/A"
                    ExpiryDate = "N/A"
                    RuleIdentity = "N/A"
                    ArchiveEnabled = $archiveEnabled
                    ArchiveStatus = $mailbox.ArchiveStatus
                    ArchiveSize = $archiveSize
                    ArchiveQuota = $archiveQuota
                    ArchiveWarningQuota = $archiveWarningQuota
                    AutoExpandingArchive = $autoExpanding
                    MailboxType = $mailbox.RecipientTypeDetails
                }

                $rows += $obj
            }

            Write-Progress -Activity "Processing Mailboxes" -Completed
        }
        catch {
            Add-M365ReadError -Source 'Posta kutusu arşiv bilgileri (Get-Mailbox)' -Message $_.Exception.Message
        }
    }

    # If neither option selected, get basic journaling info
    if (-not $ShowJournalingRules -and -not $IncludeArchiveMailboxes) {
        Write-Host "Retrieving basic journaling configuration..." -ForegroundColor Cyan

        try {
            $journalRules = Invoke-M365Read -Source 'Günlük (journal) kuralları (Get-JournalRule)' -ScriptBlock { Get-JournalRule }

            if ($journalRules) {
                $journalingRuleCount = @($journalRules).Count

                foreach ($rule in $journalRules) {
                    $obj = [PSCustomObject]@{
                        Type = "JournalingRule"
                        Name = $rule.Name
                        Enabled = $rule.Enabled
                        Scope = $rule.Scope
                        JournalEmailAddress = $rule.JournalEmailAddress
                    }

                    $rows += $obj
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Günlük (journal) kuralları (Get-JournalRule)' -Message $_.Exception.Message
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ JournalingRuleCount = $journalingRuleCount; ArchiveEnabledCount = $archiveEnabledCount; AutoExpandingCount = $autoExpandingCount })
}
