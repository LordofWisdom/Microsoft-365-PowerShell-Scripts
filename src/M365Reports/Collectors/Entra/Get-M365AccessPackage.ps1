function Get-M365AccessPackage {
    <#
    .SYNOPSIS
        Yetkilendirme yonetimi erisim paketlerini kataloglariyla toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'EntitlementManagement.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: HiddenCount, VisibleCount, CatalogCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeHidden
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]

    # v1.0 accessPackage'ta 'catalogId' yok; katalog bir iliskidir ve $expand ile gelir (Learn: accessPackage).
    $packages = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/identityGovernance/entitlementManagement/accessPackages?$expand=catalog')
    Write-Host "Found $($packages.Count) access package(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($p in $packages) {
        $progressCounter++
        if ($packages.Count -gt 0) {
            Write-Progress -Activity "Processing Access Packages" -Status "Package $progressCounter of $($packages.Count)" -PercentComplete (($progressCounter / $packages.Count) * 100)
        }

        $hidden = [bool](Get-M365PropValue $p 'isHidden')
        if ($hidden -and -not $IncludeHidden) { continue }

        $rows.Add([PSCustomObject]@{
            DisplayName = Get-M365PropValue $p 'displayName'
            Description = Get-M365PropValue $p 'description'
            IsHidden = $hidden
            CatalogName = Get-M365PropPath $p 'catalog.displayName'
            CatalogId = Get-M365PropPath $p 'catalog.id'
            CreatedDateTime = Get-M365PropValue $p 'createdDateTime'
            ModifiedDateTime = Get-M365PropValue $p 'modifiedDateTime'
            PackageId = Get-M365PropValue $p 'id'
        })
    }

    Write-Progress -Activity "Processing Access Packages" -Completed

    $hiddenCount = @($rows | Where-Object { $_.IsHidden }).Count
    $visibleCount = $rows.Count - $hiddenCount
    $catalogCount = @($rows | Select-Object -ExpandProperty CatalogId -Unique).Count

    $notes = @(
        'Erişim paketleri, onay akışları ve süre sınırlarıyla misafir/çalışan erişimini yönetir; paket sahiplerini güncel tutun.',
        'Gizli paketler yalnızca doğrudan bağlantıyla erişilebilir; kullanım amaçlarını belgeleyin.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ HiddenCount = $hiddenCount; VisibleCount = $visibleCount; CatalogCount = $catalogCount }) `
        -Notes $notes
}
