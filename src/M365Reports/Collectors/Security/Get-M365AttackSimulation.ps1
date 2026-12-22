function Get-M365AttackSimulation {
    <#
    .SYNOPSIS
        Defender saldiri simulasyonu kampanyalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'AttackSimulation.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("All","draft","running","scheduled","succeeded","failed","canceled","cancelled","excluded")][string]$Status = "All"
    )
    Clear-M365ReadError
    Write-Host "Retrieving attack simulation campaigns..." -ForegroundColor Cyan
    $rows = @()

    $statusFilter = if ($Status -eq 'cancelled') { 'canceled' } else { $Status }

    # Prefer basligi: attackTechnique 'oAuthConsentGrant' sentinel sonrasi uyedir (Learn: simulation).
    $sims = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/security/attackSimulation/simulations' -Headers @{ Prefer = 'include-unknown-enum-members' })
    Write-Host "Found $($sims.Count) simulation(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($s in $sims) {
        $progressCounter++
        if ($sims.Count -gt 0) {
            Write-Progress -Activity "Processing Simulations" -Status "Simulation $progressCounter of $($sims.Count)" -PercentComplete (($progressCounter / $sims.Count) * 100)
        }

        $simStatus = [string](Get-M365PropValue $s 'status')
        if ($statusFilter -ne "All" -and $simStatus -ne $statusFilter) { continue }

        $rows += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $s 'displayName'
            Status = $simStatus
            AttackType = Get-M365PropValue $s 'attackType'
            AttackTechnique = Get-M365PropValue $s 'attackTechnique'
            LaunchDateTime = Get-M365PropValue $s 'launchDateTime'
            CompletionDateTime = Get-M365PropValue $s 'completionDateTime'
            CreatedDateTime = Get-M365PropValue $s 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $s 'lastModifiedDateTime'
            # v1.0 createdBy bir emailIdentity'dir: displayName / email / id
            CreatedBy = $(
                $cb = [string](Get-M365PropPath $s 'createdBy.displayName')
                if ($cb) { $cb } else { Get-M365PropPath $s 'createdBy.email' }
            )
            IsAutomated = Get-M365PropValue $s 'isAutomated'
            SimulationId = Get-M365PropValue $s 'id'
        }
    }

    Write-Progress -Activity "Processing Simulations" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
