function Get-M365TeamsCallRecord {
    <#
    .SYNOPSIS
        Teams cagri kayitlarini katilimci sayilariyla toplar. Graph yalnizca son 30 gunu dondurur.
    .DESCRIPTION
        Acik bir app-only Microsoft Graph oturumu gerekir (kullanici oturumu desteklenmez):
        Connect-M365GraphService -Scopes 'CallRecords.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [string]$OrganizerEmail,
        [switch]$ExternalParticipantsOnly,
        [int]$MinimumDurationMinutes
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    Write-Host "Retrieving Teams call records..." -ForegroundColor Cyan
    Write-Host "Note: Call records require Microsoft 365 E5 / Teams Premium licensing.`n" -ForegroundColor Yellow

    $rows = @()
    $skipped = 0

    $from = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $to = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $uri = "https://graph.microsoft.com/v1.0/communications/callRecords?`$filter=startDateTime ge $from and startDateTime le $to"

    $records = @(Get-M365GraphAll -Uri $uri)
    Write-Host "Found $($records.Count) call record(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($rec in $records) {
        $progressCounter++
        if ($records.Count -gt 0) {
            Write-Progress -Activity "Processing Call Records" -Status "Record $progressCounter of $($records.Count)" -PercentComplete (($progressCounter / $records.Count) * 100)
        }

        $startRaw = Get-M365PropValue $rec 'startDateTime'
        $endRaw = Get-M365PropValue $rec 'endDateTime'
        $durationMinutes = 0
        if ($startRaw -and $endRaw) {
            try {
                $durationMinutes = [math]::Round((([datetime]$endRaw) - ([datetime]$startRaw)).TotalMinutes, 1)
            }
            catch {
                $durationMinutes = 0
            }
        }

        if ($MinimumDurationMinutes -and $durationMinutes -lt $MinimumDurationMinutes) {
            $skipped++
            continue
        }

        # 'organizer' ve 'participants' kullanimdan kalkti; 30 Haziran 2026'dan beri veri donmuyor.
        # Yerine organizer_v2 (callRecord metodlarinda varsayilan olarak genisletilir) ve
        # participants_v2 iliskisi kullanilir (Learn: callrecords-callrecord).
        $orgIdentity = Get-M365PropPath $rec 'organizer_v2.identity'
        $organizerName = ''
        $orgId = ''
        $orgUpn = ''
        foreach ($kind in @('user', 'guest', 'phone', 'acsUser', 'spoolUser', 'applicationInstance', 'application')) {
            $who = Get-M365PropValue $orgIdentity $kind
            if ($null -ne $who) {
                $organizerName = [string](Get-M365PropValue $who 'displayName')
                $orgId = [string](Get-M365PropValue $who 'id')
                $orgUpn = [string](Get-M365PropValue $who 'userPrincipalName')
                break
            }
        }
        if (-not $organizerName) { $organizerName = [string](Get-M365PropPath $rec 'organizer.user.displayName') }
        if (-not $orgId) { $orgId = [string](Get-M365PropPath $rec 'organizer.user.id') }
        if (-not $organizerName) { $organizerName = $orgId }

        if ($OrganizerEmail) {
            $match = ($organizerName -like "*$OrganizerEmail*") -or ($orgId -like "*$OrganizerEmail*") -or ($orgUpn -like "*$OrganizerEmail*")
            if (-not $match) { continue }
        }

        # Liste yaniti participants_v2'yi icermez; kayit basina ayri okunur (sayfa basina en fazla 130).
        $callId = [string](Get-M365PropValue $rec 'id')
        # Bos liste ile okuma hatasi ayirt edilmeli (Invoke-M365Read bos diziyi $null'a indirger).
        $totalCount = $null
        $externalCount = $null
        $participants = $null
        try {
            $participants = @(Get-M365GraphAll -Uri "https://graph.microsoft.com/v1.0/communications/callRecords/$callId/participants_v2")
        }
        catch {
            Add-M365ReadError -Source 'callRecords participants_v2 (katılımcılar)' -Message $_.Exception.Message
        }
        if ($null -ne $participants) {
            $totalCount = $participants.Count
            $externalCount = 0
            foreach ($p in $participants) {
                if ($null -ne (Get-M365PropPath $p 'identity.guest')) { $externalCount++ }
            }
        }
        # Katilimcilari okunamayan kayit "harici yok" sayilmaz; -ExternalParticipantsOnly ile elenir,
        # okuma hatasi raporda "Okunamayan kaynak" olarak gorunur.
        if ($ExternalParticipantsOnly -and -not ($externalCount -gt 0)) { continue }

        $rows += [PSCustomObject]@{
            CallId = $callId
            CallType = Get-M365PropValue $rec 'type'
            Organizer = $organizerName
            StartTime = $startRaw
            EndTime = $endRaw
            DurationMinutes = $durationMinutes
            TotalParticipants = $totalCount
            ExternalParticipants = $externalCount
            JoinWebUrl = Get-M365PropValue $rec 'joinWebUrl'
        }
    }

    Write-Progress -Activity "Processing Call Records" -Completed
    if ($skipped -gt 0) {
        Write-Host "Filtered out $skipped record(s) shorter than $MinimumDurationMinutes minute(s)." -ForegroundColor Yellow
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
