function Get-M365CommunicationCompliancePolicy {
    <#
    .SYNOPSIS
        Iletisim uyumlulugu ilkelerini toplar.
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
    Write-Host "Retrieving communication compliance policies..." -ForegroundColor Cyan
    $rows = @()

    $policies = @(Get-SupervisoryReviewPolicyV2 -ErrorAction Stop)
    Write-Host "Found $($policies.Count) policy(ies).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($p in $policies) {
        $progressCounter++
        if ($policies.Count -gt 0) {
            Write-Progress -Activity "Processing Policies" -Status "Policy $progressCounter of $($policies.Count)" -PercentComplete (($progressCounter / $policies.Count) * 100)
        }

        $enabled = [bool](Get-M365PropValue $p 'Enabled')
        if ($EnabledOnly -and -not $enabled) { continue }

        $rows += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $p 'Name'
            Enabled = $enabled
            Comment = Get-M365PropValue $p 'Comment'
            CreatedBy = Get-M365PropValue $p 'CreatedBy'
            LastModifiedBy = Get-M365PropValue $p 'LastModifiedBy'
            WhenCreated = Get-M365PropValue $p 'WhenCreated'
            WhenChanged = Get-M365PropValue $p 'WhenChanged'
            Reviewers = (@(Get-M365PropValue $p 'Reviewers') -join '; ')
            PolicyId = Get-M365PropValue $p 'Identity'
        }
    }

    Write-Progress -Activity "Processing Policies" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
