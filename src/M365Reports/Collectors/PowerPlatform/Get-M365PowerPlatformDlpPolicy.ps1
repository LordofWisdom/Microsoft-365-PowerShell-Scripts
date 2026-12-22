function Get-M365PowerPlatformDlpPolicy {
    <#
    .SYNOPSIS
        Power Platform DLP ilkelerini, kapsamlarini ve baglayici gruplarini toplar.
    .DESCRIPTION
        Acik bir Power Platform oturumu gerekir (yalnizca Windows PowerShell 5.1): Connect-M365PowerPlatform
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    $rows = @()

    Write-Host "Retrieving Power Platform DLP policies..." -ForegroundColor Cyan

    $policies = @(Get-AdminDlpPolicy -ErrorAction Stop)
    Write-Host "Found $($policies.Count) DLP policy/policies.`n" -ForegroundColor Green

    foreach ($policy in $policies) {
        $scope = Get-M365DlpPolicyScope $policy

        $rows += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $policy 'DisplayName'
            PolicyId = Get-M365PropValue $policy 'PolicyName'
            Scope = $scope.Label
            Environments = $scope.Environments -join '; '
            BusinessCount = @(Get-M365PropValue $policy 'BusinessDataGroup' | Where-Object { $null -ne $_ }).Count
            NonBusinessCount = @(Get-M365PropValue $policy 'NonBusinessDataGroup' | Where-Object { $null -ne $_ }).Count
            BlockedCount = @(Get-M365PropValue $policy 'BlockedGroup' | Where-Object { $null -ne $_ }).Count
            CreatedTime = Get-M365PropValue $policy 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $policy 'LastModifiedTime'
            LastModifiedBy = Get-M365PropPath $policy 'LastModifiedBy.displayName'
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
