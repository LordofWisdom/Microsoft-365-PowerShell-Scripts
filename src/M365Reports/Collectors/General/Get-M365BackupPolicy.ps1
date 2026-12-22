function Get-M365BackupPolicy {
    <#
    .SYNOPSIS
        Microsoft 365 Backup koruma ilkelerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'BackupRestore-Configuration.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [switch]$EnabledOnly
    )
    Clear-M365ReadError
    Write-Host "Retrieving backup protection policies..." -ForegroundColor Cyan
    $rows = @()

    # v1.0: tum ilkeler tek koleksiyonda; is yuku @odata.type ile ayrilir (Learn: backuprestoreroot-list-protectionpolicies).
    $workloadByType = @{
        '#microsoft.graph.exchangeProtectionPolicy' = 'Exchange Online'
        '#microsoft.graph.sharePointProtectionPolicy' = 'SharePoint Online'
        '#microsoft.graph.oneDriveForBusinessProtectionPolicy' = 'OneDrive for Business'
    }

    $policies = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/solutions/backupRestore/protectionPolicies')

    foreach ($p in $policies) {
        $odataType = [string](Get-M365PropValue $p '@odata.type')
        $workload = if ($workloadByType.ContainsKey($odataType)) { $workloadByType[$odataType] } elseif ($odataType) { $odataType -replace '^#microsoft\.graph\.', '' } else { 'Bilinmiyor' }

        # protectionPolicyStatus: inactive, activeWithErrors, updating, active
        $status = [string](Get-M365PropValue $p 'status')
        if ($EnabledOnly -and $status -notin @('active','activeWithErrors')) { continue }

        # retentionSettings: { interval (ISO 8601 yineleme), period (ISO 8601 sure) } koleksiyonu
        $retention = @(Get-M365PropValue $p 'retentionSettings' | Where-Object { $null -ne $_ } | ForEach-Object {
            $interval = [string](Get-M365PropValue $_ 'interval')
            $period = [string](Get-M365PropValue $_ 'period')
            if ($interval) { "$interval -> $period" } else { $period }
        }) -join '; '

        $createdBy = [string](Get-M365PropPath $p 'createdBy.user.displayName')
        if (-not $createdBy) { $createdBy = [string](Get-M365PropPath $p 'createdBy.application.displayName') }
        $modifiedBy = [string](Get-M365PropPath $p 'lastModifiedBy.user.displayName')
        if (-not $modifiedBy) { $modifiedBy = [string](Get-M365PropPath $p 'lastModifiedBy.application.displayName') }

        $rows += [PSCustomObject]@{
            Workload = $workload
            PolicyName = Get-M365PropValue $p 'displayName'
            Status = $status
            CreatedBy = $createdBy
            CreatedDateTime = Get-M365PropValue $p 'createdDateTime'
            LastModifiedBy = $modifiedBy
            LastModifiedDateTime = Get-M365PropValue $p 'lastModifiedDateTime'
            PolicyId = Get-M365PropValue $p 'id'
            RetentionDescription = $retention
        }
    }

    foreach ($wl in @('Exchange Online','SharePoint Online','OneDrive for Business')) {
        $n = @($rows | Where-Object { $_.Workload -eq $wl }).Count
        Write-Host "  ${wl}: $n policy(ies)" -ForegroundColor White
    }
    Write-Host ""

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
