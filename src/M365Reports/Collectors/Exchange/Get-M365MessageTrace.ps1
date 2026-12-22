function Get-M365MessageTrace {
    <#
    .SYNOPSIS
        Ileti izleme kayitlarini toplar (Get-MessageTraceV2).
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Servis son 90 gunu tutar. MaxResults sinirina ulasilirsa ReadErrors alaninda bildirilir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [string]$SenderAddress,
        [string]$RecipientAddress,
        [ValidateSet("Delivered","Failed","Pending","All")][string]$Status = "All",
        [ValidateRange(1, 1000000)][int]$MaxResults = 50000
    )
    if ($EndDate -le $StartDate) { throw 'EndDate must be after StartDate.' }
    Clear-M365ReadError
    $traceList = New-Object System.Collections.Generic.List[object]
    $seenTrace = New-Object 'System.Collections.Generic.HashSet[string]'
    $traceTruncated = $false
    $queryCount = 0
    $traceResultSize = 5000

    $windowEnd = $EndDate
    while ($windowEnd -gt $StartDate -and -not $traceTruncated) {
        $windowStart = $windowEnd.AddDays(-10)
        if ($windowStart -lt $StartDate) { $windowStart = $StartDate }

        $traceParams = @{
            StartDate = $windowStart.ToUniversalTime()
            EndDate = $windowEnd.ToUniversalTime()
            ResultSize = $traceResultSize
        }
        if ($SenderAddress) { $traceParams['SenderAddress'] = $SenderAddress }
        if ($RecipientAddress) { $traceParams['RecipientAddress'] = $RecipientAddress }
        if ($Status -ne "All") { $traceParams['Status'] = $Status }

        Write-Host "Querying $($windowStart.ToString('yyyy-MM-dd HH:mm')) - $($windowEnd.ToString('yyyy-MM-dd HH:mm'))..." -ForegroundColor Cyan
        while ($true) {
            $queryCount++
            $batch = @(Get-MessageTraceV2 @traceParams -ErrorAction Stop)
            foreach ($msg in $batch) {
                $key = "$(Get-M365PropValue $msg 'MessageTraceId')|$(Get-M365PropValue $msg 'RecipientAddress')"
                if ($seenTrace.Add($key)) { $traceList.Add($msg) }
            }
            if ($traceList.Count -ge $MaxResults) { $traceTruncated = $true; break }
            if ($batch.Count -lt $traceResultSize) { break }
            # Devam sorgusu: son kaydin alicisi ve alinma zamani (Learn)
            $lastMsg = $batch[$batch.Count - 1]
            $traceParams['EndDate'] = (ConvertFrom-M365ServiceTime (Get-M365PropValue $lastMsg 'Received')).ToUniversalTime()
            $traceParams['StartingRecipientAddress'] = [string](Get-M365PropValue $lastMsg 'RecipientAddress')
            Write-Progress -Activity "Message trace" -Status "$($traceList.Count) records ($queryCount queries)" -PercentComplete -1
        }
        $windowEnd = $windowStart
    }
    Write-Progress -Activity "Message trace" -Completed

    if ($traceTruncated) {
        Add-M365ReadError -Source 'İleti izleme (eksik sonuç)' -Message ("-MaxResults sınırına ({0}) ulaşıldı; daha fazla ileti olabilir. Tarih aralığını daraltın veya -MaxResults değerini artırın." -f $MaxResults)
    }

    Write-Host "Found $($traceList.Count) message(s) in $queryCount quer$(if ($queryCount -eq 1) { 'y' } else { 'ies' }). Processing...`n" -ForegroundColor Green
    $rows = foreach ($msg in $traceList) {
        [PSCustomObject]@{
            Received = ConvertFrom-M365ServiceTime (Get-M365PropValue $msg 'Received')
            SenderAddress = Get-M365PropValue $msg 'SenderAddress'
            RecipientAddress = Get-M365PropValue $msg 'RecipientAddress'
            Subject = Get-M365PropValue $msg 'Subject'
            Status = Get-M365PropValue $msg 'Status'
            FromIP = Get-M365PropValue $msg 'FromIP'
            ToIP = Get-M365PropValue $msg 'ToIP'
            Size = Get-M365PropValue $msg 'Size'
            MessageId = Get-M365PropValue $msg 'MessageId'
            MessageTraceId = Get-M365PropValue $msg 'MessageTraceId'
        }
    }
    $rows = @($rows)

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
