function Get-M365TeamsAppCatalog {
    <#
    .SYNOPSIS
        Teams uygulama katalogunu toplar.
    .DESCRIPTION
        Acik bir Microsoft Teams oturumu gerekir: Connect-MicrosoftTeams
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("All","store","organization","sideloaded")][string]$DistributionMethod = "All"
    )
    Clear-M365ReadError
    Write-Host "Retrieving Teams apps..." -ForegroundColor Cyan
    $rows = @()

    $apps = @(Get-TeamsApp)
    Write-Host "Found $($apps.Count) app(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($app in $apps) {
        $progressCounter++
        if ($apps.Count -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $($apps.Count)" -PercentComplete (($progressCounter / $apps.Count) * 100)
        }

        $dist = [string](Get-M365PropValue $app 'DistributionMethod')
        # Learn magaza uygulamalari icin 'global' adini da kullanir.
        if ($dist -eq 'global') { $dist = 'store' }
        if ($DistributionMethod -ne "All" -and $dist -ne $DistributionMethod) { continue }

        $rows += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $app 'DisplayName'
            DistributionMethod = $dist
            AppId = Get-M365PropValue $app 'Id'
        }
    }

    Write-Progress -Activity "Processing Apps" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
