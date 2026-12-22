function Get-M365FileDeletion {
    <#
    .SYNOPSIS
        SharePoint ve OneDrive dosya silme olaylarini denetim gunlugunden toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [string]$UserPrincipalName,
        [string]$SiteUrl
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    # Search
    Write-Host "Searching for file deletion events..." -ForegroundColor Cyan
    $rows = @()

    $searchParams = @{
        StartDate = $StartDate
        EndDate = $EndDate
        # Learn "Audit log activities" (File and page activities)
        Operations = @('FileDeleted', 'FileRecycled', 'FileDeletedFirstStageRecycleBin', 'FileDeletedSecondStageRecycleBin')
        RecordType = "SharePointFileOperation"
        ResultSize = 5000
    }

    if ($UserPrincipalName) {
        $searchParams.Add("UserIds", $UserPrincipalName)
    }

    if ($SiteUrl) {
        # -SiteIds site GUID'i bekler; URL ile kisitlama ObjectIds + '*' ile yapilir (Learn: Search-UnifiedAuditLog -ObjectIds)
        $searchParams.Add("ObjectIds", @(($SiteUrl.TrimEnd('/')) + '/*'))
    }

    $auditRecords = @((Invoke-M365AuditLogSearch -Parameters $searchParams -Source 'Birleşik denetim günlüğü (dosya silme)').Records)

    Write-Host "Found $(@($auditRecords).Count) deletion record(s).`n" -ForegroundColor Green

    foreach ($record in $auditRecords) {
        try {
            $auditData = $record.AuditData | ConvertFrom-Json

            $rows += [PSCustomObject]@{
                TimeStamp = ConvertFrom-M365ServiceTime $record.CreationDate
                User = $record.UserIds
                Operation = $record.Operations
                FileName = Get-M365PropValue $auditData 'SourceFileName'
                FileExtension = Get-M365PropValue $auditData 'SourceFileExtension'
                SiteUrl = Get-M365PropValue $auditData 'SiteUrl'
                SourceRelativeUrl = Get-M365PropValue $auditData 'SourceRelativeUrl'
                ItemType = Get-M365PropValue $auditData 'ItemType'
                ClientIP = Get-M365PropValue $auditData 'ClientIP'
                UserAgent = Get-M365PropValue $auditData 'UserAgent'
                Workload = Get-M365PropValue $auditData 'Workload'
            }
        }
        catch {
            Write-Warning "Parse error: $_"
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
