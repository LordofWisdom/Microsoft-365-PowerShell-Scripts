function Get-M365AccessReview {
    <#
    .SYNOPSIS
        Erisim gozden gecirme tanimlarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'AccessReview.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: InProgress, Completed.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("NotStarted","InProgress","Completed","Applied","All")]
        [string]$Status = "All"
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]

    Write-Host "Retrieving access review definitions..." -ForegroundColor Cyan

    $uri = 'https://graph.microsoft.com/v1.0/identityGovernance/accessReviews/definitions'
    $definitions = @(Get-M365GraphAll -Uri $uri)
    $total = $definitions.Count
    Write-Host "Found $total access review definition(s).`n" -ForegroundColor Green

    foreach ($def in $definitions) {
        $defStatus = [string](Get-M365PropValue $def 'status')
        if ($Status -ne "All" -and $defStatus -ne $Status) { continue }

        $reviewers = @(Get-M365PropValue $def 'reviewers' | Where-Object { $null -ne $_ })

        # Liste yaniti 'instances' iliskisini icermez (Learn: accessReviewScheduleDefinition, List);
        # bu yuzden ornek sayisi raporlanmaz. v1.0'da 'description' yok: descriptionForAdmins.
        $rows.Add([PSCustomObject]@{
            ReviewName = Get-M365PropValue $def 'displayName'
            Status = $defStatus
            ScopeQuery = Get-M365PropPath $def 'scope.query'
            ReviewerCount = $reviewers.Count
            CreatedDateTime = Get-M365PropValue $def 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $def 'lastModifiedDateTime'
            Description = Get-M365PropValue $def 'descriptionForAdmins'
            ReviewId = Get-M365PropValue $def 'id'
        })
    }

    Write-Host "Retrieved $($rows.Count) record(s) after filtering.`n" -ForegroundColor Green

    $inProgress = @($rows | Where-Object { $_.Status -eq 'InProgress' }).Count
    $completed = @($rows | Where-Object { $_.Status -in @('Completed','Applied') }).Count

    $notes = @(
        'Erişim gözden geçirmeleri, misafir/ayrıcalıklı erişimlerin düzenli olarak onaylanmasını sağlar.',
        'Süresi geçmiş veya tekrarlamayan incelemeleri yeniden planlayın; sonuçları uygulayın.',
        'Veri Graph v1.0 accessReviews/definitions kaynağındandır. Liste yanıtı inceleme örneklerini (instances) içermediği için örnek sayısı raporlanmaz; "Açıklama" yöneticiler için açıklamadır (descriptionForAdmins).'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ InProgress = $inProgress; Completed = $completed }) `
        -Notes $notes
}
