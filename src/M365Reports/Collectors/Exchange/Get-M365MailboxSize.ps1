function Get-M365MailboxSize {
    <#
    .SYNOPSIS
        Posta kutusu boyutlarini ve kota kullanimini toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalSizeGB, QuotaWarnings.
    #>
    [CmdletBinding()]
    param(
        [string]$UserPrincipalName,
        [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")][string]$MailboxType = "All",
        [int]$MinimumSizeGB,
        [switch]$QuotaWarningOnly,
        [int]$WarningPercentage = 90
    )
    if ($UserPrincipalName) {
        $UserPrincipalName = $UserPrincipalName.Trim()
        if (-not (Test-M365UserPrincipalName $UserPrincipalName)) { throw "Gecersiz UserPrincipalName: '$UserPrincipalName'." }
    }
    Clear-M365ReadError
    # Helper function to convert size to GB
    function Convert-MailboxSize {
        param([string]$SizeString)

        if ($SizeString -match '([\d,\.]+)\s+(KB|MB|GB|TB)') {
            $value = [double]($matches[1] -replace ',', '')
            $unit = $matches[2]

            switch ($unit) {
                'KB' { return $value / 1MB }
                'MB' { return $value / 1KB }
                'GB' { return $value }
                'TB' { return $value * 1KB }
            }
        }
        return 0
    }

    # Retrieve mailboxes
    Write-Host "Retrieving mailbox information..." -ForegroundColor Cyan
    $rows = @()

    $mailboxFilter = if ($UserPrincipalName) {
        "PrimarySmtpAddress -eq $(ConvertTo-M365OPathLiteral $UserPrincipalName)"
    }
    elseif ($MailboxType -ne "All") {
        "RecipientTypeDetails -eq $(ConvertTo-M365OPathLiteral $MailboxType)"
    }
    else {
        $null
    }

    if ($mailboxFilter) {
        $mailboxes = @(Get-Mailbox -Filter $mailboxFilter -ResultSize Unlimited)
    }
    else {
        $mailboxes = @(Get-Mailbox -ResultSize Unlimited)
    }

    Write-Host "Found $($mailboxes.Count) mailbox(es). Retrieving size statistics...`n" -ForegroundColor Green

    $progressCounter = 0
    $totalSizeGB = 0
    $quotaWarnings = 0

    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Retrieving Mailbox Statistics" -Status "Mailbox $progressCounter of $($mailboxes.Count): $($mailbox.PrimarySmtpAddress)" -PercentComplete (($progressCounter / $mailboxes.Count) * 100)

        try {
            $stats = Get-MailboxStatistics -Identity $mailbox.PrimarySmtpAddress -ErrorAction Stop

            # Parse mailbox size
            $totalItemSizeGB = 0
            if ($stats.TotalItemSize) {
                $sizeString = $stats.TotalItemSize.ToString()
                $totalItemSizeGB = Convert-MailboxSize -SizeString $sizeString
            }

            # Parse quota
            $quotaGB = 0
            $quotaStatus = "N/A"
            $percentUsed = 0
            $quotaString = [string]$mailbox.ProhibitSendReceiveQuota
            $quotaUnlimited = $quotaString -eq 'Unlimited'

            if (-not $quotaUnlimited) {
                $quotaGB = Convert-MailboxSize -SizeString $quotaString

                if ($quotaGB -gt 0) {
                    $percentUsed = [math]::Round(($totalItemSizeGB / $quotaGB) * 100, 2)

                    if ($percentUsed -ge 100) {
                        $quotaStatus = "Critical"
                        $quotaWarnings++
                    }
                    elseif ($percentUsed -ge $WarningPercentage) {
                        $quotaStatus = "Warning"
                        $quotaWarnings++
                    }
                    else {
                        $quotaStatus = "OK"
                    }
                }
                else {
                    # Kota bos ya da taninmayan bicimde: "Unlimited" gibi gosterilmez.
                    $percentUsed = $null
                    Add-M365ReadError -Source 'Posta kutusu kotası' -Message "$($mailbox.PrimarySmtpAddress): kota degeri okunamadi ('$quotaString')."
                }
            }

            # Apply filters
            $includeMailbox = $true

            if ($MinimumSizeGB -and $totalItemSizeGB -lt $MinimumSizeGB) {
                $includeMailbox = $false
            }

            if ($QuotaWarningOnly -and $quotaStatus -notin "Warning", "Critical") {
                $includeMailbox = $false
            }

            if ($includeMailbox) {
                $totalSizeGB += $totalItemSizeGB

                $obj = [PSCustomObject]@{
                    DisplayName = $mailbox.DisplayName
                    PrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                    MailboxType = $mailbox.RecipientTypeDetails
                    TotalItemSizeGB = [math]::Round($totalItemSizeGB, 2)
                    ItemCount = $stats.ItemCount
                    DeletedItemSizeGB = if ($stats.TotalDeletedItemSize) { [math]::Round((Convert-MailboxSize -SizeString $stats.TotalDeletedItemSize.ToString()), 2) } else { 0 }
                    DeletedItemCount = $stats.DeletedItemCount
                    MailboxQuotaGB = if ($quotaGB -gt 0) { [math]::Round($quotaGB, 2) } elseif ($quotaUnlimited) { "Unlimited" } else { $null }
                    PercentUsed = $percentUsed
                    QuotaStatus = $quotaStatus
                    LastLogonTime = $stats.LastLogonTime
                    LastUserActionTime = $stats.LastUserActionTime
                    Database = $stats.Database
                }

                $rows += $obj
            }
        }
        catch {
            Add-M365ReadError -Source 'Posta kutusu istatistikleri (rapora eklenemeyen kutular)' -Message "$($mailbox.PrimarySmtpAddress): $($_.Exception.Message)"
        }
    }

    Write-Progress -Activity "Retrieving Mailbox Statistics" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ TotalSizeGB = $totalSizeGB; QuotaWarnings = $quotaWarnings })
}
