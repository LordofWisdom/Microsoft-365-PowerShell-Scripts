function Get-M365UnusedLicense {
    <#
    .SYNOPSIS
        Satin alinmis ama atanmamis lisanslari ve istege bagli tahmini maliyeti toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "LicenseAssignment.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalUnused, TotalWaste.
    #>
    [CmdletBinding()]
    param(
        [switch]$ShowCostEstimates,
        [int]$MinimumUnused = 1
    )
    Clear-M365ReadError
    # Sabit, yaklasik aylik USD tahminleri; guncel fiyatla karsilastirilmadi (rapor notunda yazar).
    $licenseCosts = @{
        "O365_BUSINESS_ESSENTIALS" = 6
        "O365_BUSINESS_PREMIUM"    = 12.50
        "SPB"                      = 22
        "O365_BUSINESS"            = 8.25
        "SPE_E3"                   = 36
        "SPE_E5"                   = 57
        "ENTERPRISEPREMIUM"        = 57
        "ENTERPRISEPACK"           = 23
        "STANDARDPACK"             = 12.50
        "POWER_BI_PRO"             = 10
        "DESKLESSPACK"             = 10
    }

    Write-Host "Retrieving license subscriptions..." -ForegroundColor Cyan
    $rows = New-Object System.Collections.Generic.List[object]
    $totalUnused = 0
    $totalWaste = 0

    $subscriptions = @(Get-MgSubscribedSku -All)

    Write-Host "Found $($subscriptions.Count) license SKU(s).`n" -ForegroundColor Green

    foreach ($sku in $subscriptions) {
        $enabled = $sku.PrepaidUnits.Enabled
        $consumed = $sku.ConsumedUnits
        $unused = $enabled - $consumed

        if ($unused -lt $MinimumUnused) {
            continue
        }

        $percentUnused = if ($enabled -gt 0) { [math]::Round(($unused / $enabled) * 100, 2) } else { 0 }

        # Estimate cost
        $monthlyCost = 0
        $estimatedWaste = 0

        if ($ShowCostEstimates -and $licenseCosts.ContainsKey($sku.SkuPartNumber)) {
            $monthlyCost = $licenseCosts[$sku.SkuPartNumber]
            $estimatedWaste = $unused * $monthlyCost
            $totalWaste += $estimatedWaste
        }

        $totalUnused += $unused

        $friendlyName = Get-M365SkuName $sku.SkuPartNumber
        $rows.Add([PSCustomObject]@{
            LicenseName = $friendlyName
            LicenseSku = $sku.SkuPartNumber
            TotalLicenses = $enabled
            AssignedLicenses = $consumed
            UnusedLicenses = $unused
            PercentUnused = $percentUnused
            EstimatedMonthlyCost = if ($monthlyCost -gt 0) { $monthlyCost } else { "N/A" }
            EstimatedWaste = if ($estimatedWaste -gt 0) { [math]::Round($estimatedWaste, 2) } else { "N/A" }
            SkuId = $sku.SkuId
            Status = if ($percentUnused -gt 50) { "High Waste" } elseif ($percentUnused -gt 25) { "Moderate Waste" } else { "Low Waste" }
        })
    }

    $notes = @()
    if ($ShowCostEstimates) { $notes += 'Tahmini maliyetler script içindeki sabit, yaklaşık aylık USD değerleridir; Microsoft''un güncel fiyatları ve sözleşmenizdeki fiyatla karşılaştırılmamıştır. Bütçe için kendi birim fiyatlarınızı kullanın. Fiyatı listede olmayan lisanslar toplama girmez.' }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ TotalUnused = $totalUnused; TotalWaste = $totalWaste }) `
        -Notes $notes
}
