function Get-M365LicenseChange {
    <#
    .SYNOPSIS
        Lisans ve rol atama degisikliklerini denetim gunlugunden toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-30),
        [datetime]$EndDate = (Get-Date),
        [string]$UserPrincipalName,
        [string]$AdminUser
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    # Search audit log
    Write-Host "Searching license change audit records..." -ForegroundColor Cyan
    $rows = @()

    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        # Learn "Audit log activities" (User / Role administration). Islem adlari nokta ile biter.
        # Onceden Msol cmdlet adlari tek bir virgullu dize olarak veriliyordu: hicbir kayitla eslesmezdi.
        Operations = @('Change user license.', 'Set license properties.', 'Add member to role.', 'Remove member from role.')
        ResultSize = 5000
    }

    if ($UserPrincipalName) {
        $searchParams.Add("ObjectIds", $UserPrincipalName)
    }

    if ($AdminUser) {
        $searchParams.Add("UserIds", $AdminUser)
    }

    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (lisans/rol değişiklikleri)').Records)

    Write-Host "Found $(@($auditRecords).Count) audit record(s).`n" -ForegroundColor Green

    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json

            $rows += [PSCustomObject]@{
                TimeStamp = ConvertFrom-M365ServiceTime $record.CreationDate
                AdminUser = $record.UserIds
                Operation = $record.Operations
                TargetUser = Get-M365PropValue $auditData 'ObjectId'
                Workload = Get-M365PropValue $auditData 'Workload'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                ResultStatus = Get-M365PropValue $auditData 'ResultStatus'
            }
        }
        catch {
            Write-Warning "Error parsing record: $_"
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
