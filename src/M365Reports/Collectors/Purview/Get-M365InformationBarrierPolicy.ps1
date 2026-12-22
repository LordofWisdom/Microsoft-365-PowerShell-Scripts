function Get-M365InformationBarrierPolicy {
    <#
    .SYNOPSIS
        Bilgi engeli ilkelerini ve segmentlerini toplar.
    .DESCRIPTION
        Acik bir Security & Compliance oturumu gerekir: Connect-M365Compliance
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [switch]$EnabledOnly
    )
    Clear-M365ReadError
    Write-Host "Retrieving information barrier policies and segments..." -ForegroundColor Cyan
    $rows = @()

    $policies = @(Get-InformationBarrierPolicy -ErrorAction Stop)
    Write-Host "Found $($policies.Count) policy(ies).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($p in $policies) {
        $progressCounter++
        if ($policies.Count -gt 0) {
            Write-Progress -Activity "Processing Policies" -Status "Policy $progressCounter of $($policies.Count)" -PercentComplete (($progressCounter / $policies.Count) * 100)
        }

        $state = [string](Get-M365PropValue $p 'State')
        if ($EnabledOnly -and $state -ne 'Active') { continue }

        # Learn (New-/Get-InformationBarrierPolicy): AssignedSegment, SegmentsBlocked, SegmentsAllowed.
        $blocked = @(Get-M365PropValue $p 'SegmentsBlocked' | Where-Object { $_ })
        $allowed = @(Get-M365PropValue $p 'SegmentsAllowed' | Where-Object { $_ })

        $rows += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $p 'Name'
            State = $state
            AssignedSegment = (@(Get-M365PropValue $p 'AssignedSegment') -join '; ')
            SegmentsBlocked = $blocked -join '; '
            SegmentsAllowed = $allowed -join '; '
            Comment = Get-M365PropValue $p 'Comment'
            CreatedBy = Get-M365PropValue $p 'CreatedBy'
            WhenCreated = Get-M365PropValue $p 'WhenCreated'
            PolicyId = Get-M365PropValue $p 'Guid'
        }
    }

    Write-Progress -Activity "Processing Policies" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
