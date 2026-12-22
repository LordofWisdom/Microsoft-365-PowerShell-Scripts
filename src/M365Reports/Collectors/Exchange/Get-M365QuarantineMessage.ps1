function Get-M365QuarantineMessage {
    <#
    .SYNOPSIS
        Karantinadaki iletileri nedenleriyle toplar (en fazla son 30 gun).
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: SpamCount, MalwareCount, PhishCount, OtherCount.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [ValidateSet("Spam","Malware","Phish","All")][string]$ThreatType = "All",
        [string]$RecipientAddress
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    # Retrieve threat data
    Write-Host "Retrieving spam and malware protection data..." -ForegroundColor Cyan
    Write-Host "Note: Processing threat data from Exchange Online Protection...`n" -ForegroundColor Yellow

    $rows = New-Object System.Collections.Generic.List[object]
    $spamCount = 0
    $malwareCount = 0
    $phishCount = 0
    $otherCount = 0
    $threatMap = @(
        @{ Type = 'Malware'; Text = 'Malware'; Group = 'Malware' }
        @{ Type = 'SPOMalware'; Text = 'Malware (SharePoint/OneDrive/Teams)'; Group = 'Malware' }
        @{ Type = 'HighConfPhish'; Text = 'High Confidence Phish'; Group = 'Phish' }
        @{ Type = 'Phish'; Text = 'Phish'; Group = 'Phish' }
        @{ Type = 'Spam'; Text = 'Spam'; Group = 'Spam' }
        @{ Type = 'Bulk'; Text = 'Bulk'; Group = 'Other' }
        @{ Type = 'FileTypeBlock'; Text = 'Blocked File Type'; Group = 'Other' }
        @{ Type = 'TransportRule'; Text = 'Mail Flow Rule'; Group = 'Other' }
        @{ Type = 'DataLossPrevention'; Text = 'DLP'; Group = 'Other' }
    )

    # Get quarantine messages
    Write-Host "Searching quarantined messages..." -ForegroundColor Cyan

    $quarantineParams = @{
        StartReceivedDate = $StartDate
        EndReceivedDate = $EndDate
        PageSize = 1000
    }
    # Learn: -Page ve -PageSize 1..1000; tarih en fazla son 30 gun (daha eskisi yok sayilir).
    if ($StartDate -lt (Get-Date).AddDays(-30)) {
        Write-Host "Note: quarantine data is kept for 30 days; older part of the range returns no data." -ForegroundColor Yellow
    }

    if ($RecipientAddress) {
        $quarantineParams.Add("RecipientAddress", $RecipientAddress)
    }

    $quarantineList = New-Object System.Collections.Generic.List[object]
    $quarantineTruncated = $false
    for ($page = 1; $page -le 1000; $page++) {
        $quarantineParams['Page'] = $page
        $batch = @(Get-QuarantineMessage @quarantineParams)
        foreach ($m in $batch) { $quarantineList.Add($m) }
        if ($batch.Count -lt $quarantineParams.PageSize) { break }
        if ($page -eq 1000) { $quarantineTruncated = $true }
    }
    if ($quarantineTruncated) {
        Add-M365ReadError -Source 'Karantina iletileri (eksik sonuç)' -Message 'Get-QuarantineMessage sayfa sınırına (1000 x 1000) ulaşıldı. Tarih aralığını daraltın.'
    }
    $quarantineMessages = $quarantineList.ToArray()

    Write-Host "Found $(@($quarantineMessages).Count) quarantined message(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($message in $quarantineMessages) {
        $progressCounter++
        Write-Progress -Activity "Processing Quarantined Messages" -Status "Message $progressCounter of $(@($quarantineMessages).Count)" -PercentComplete (($progressCounter / @($quarantineMessages).Count) * 100)

        # Karantina nedeni (Learn, Get-QuarantineMessage -QuarantineTypes degerleri). Birden cok neden varsa
        # en tehlikelisi yazilir. Tanimlanmayan deger oldugu gibi gosterilir.
        $types = @(@(Get-M365PropValue $message 'QuarantineTypes') + @(Get-M365PropValue $message 'Type') | Where-Object { $_ } | ForEach-Object { [string]$_ } | Select-Object -Unique)
        $threatCategory = if ($types.Count -gt 0) { $types -join '; ' } else { 'Unknown' }
        $threatGroup = 'Other'
        foreach ($known in $threatMap) {
            if ($types -contains $known.Type) { $threatCategory = $known.Text; $threatGroup = $known.Group; break }
        }

        # Filter by threat type (Phish, yuksek guvenli kimlik avini da kapsar)
        if ($ThreatType -ne "All" -and $threatGroup -ne $ThreatType) {
            continue
        }
        switch ($threatGroup) {
            'Spam' { $spamCount++ }
            'Malware' { $malwareCount++ }
            'Phish' { $phishCount++ }
            default { $otherCount++ }
        }

        # Learn: ReleasedUser yalnizca tek ileti -Identity ile okununca gelir; liste cagrisinda bulunmaz.
        $obj = [PSCustomObject]@{
            ReceivedTime = Get-M365PropValue $message 'ReceivedTime'
            SenderAddress = Get-M365PropValue $message 'SenderAddress'
            RecipientAddress = (@(Get-M365PropValue $message 'RecipientAddress') -join "; ")
            Subject = Get-M365PropValue $message 'Subject'
            ThreatCategory = $threatCategory
            QuarantineTypes = ($types -join "; ")
            PolicyName = Get-M365PropValue $message 'PolicyName'
            PolicyType = Get-M365PropValue $message 'PolicyType'
            Direction = Get-M365PropValue $message 'Direction'
            MessageSize = Get-M365PropValue $message 'Size'
            Expires = Get-M365PropValue $message 'Expires'
            ReleaseStatus = Get-M365PropValue $message 'ReleaseStatus'
            MessageIdentity = Get-M365PropValue $message 'Identity'
        }

        $rows.Add($obj)
    }

    Write-Progress -Activity "Processing Quarantined Messages" -Completed

    return New-M365ReportResult -Rows $rows.ToArray() -Summary ([ordered]@{ SpamCount = $spamCount; MalwareCount = $malwareCount; PhishCount = $phishCount; OtherCount = $otherCount })
}
