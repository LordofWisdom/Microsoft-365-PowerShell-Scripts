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
    # License cost estimates (approximate monthly USD, per user)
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

    # SKU kodu -> urun adi (O365_BUSINESS_PREMIUM = Business STANDARD!)
    $skuDisplayNames = @{
        "O365_BUSINESS_ESSENTIALS" = "Microsoft 365 Business Basic"
        "O365_BUSINESS_PREMIUM"    = "Microsoft 365 Business Standard"
        "SPB"                      = "Microsoft 365 Business Premium"
        "O365_BUSINESS"            = "Microsoft 365 Apps for business"
        "SMB_BUSINESS"             = "Microsoft 365 Business (eski)"
        "SMB_BUSINESS_ESSENTIALS"  = "Microsoft 365 Business Basic (eski)"
        "SMB_BUSINESS_PREMIUM"     = "Microsoft 365 Business Premium (eski)"
        "SPE_E3"                   = "Microsoft 365 E3"
        "SPE_E5"                   = "Microsoft 365 E5"
        "DESKLESSPACK"             = "Microsoft 365 F3"
        "ENTERPRISEPREMIUM"        = "Office 365 E5"
        "ENTERPRISEPACK"           = "Office 365 E3"
        "STANDARDPACK"             = "Office 365 E1"
        "AAD_PREMIUM"              = "Microsoft Entra ID P1"
        "AAD_PREMIUM_P2"           = "Microsoft Entra ID P2"
        "EMS"                      = "Enterprise Mobility + Security E3"
        "EMSPREMIUM"               = "Enterprise Mobility + Security E5"
        "INTUNE_A"                 = "Microsoft Intune Plan 1"
        "EXCHANGESTANDARD"         = "Exchange Online (Plan 1)"
        "EXCHANGEENTERPRISE"       = "Exchange Online (Plan 2)"
        "SHAREPOINTSTANDARD"       = "SharePoint Online (Plan 1)"
        "SHAREPOINTENTERPRISE"     = "SharePoint Online (Plan 2)"
        "TEAMS_EXPLORATORY"        = "Microsoft Teams Exploratory"
        "POWER_BI_PRO"             = "Power BI Pro"
        "POWER_BI_PREMIUM_PER_USER" = "Power BI Premium Per User"
        "POWER_BI_STANDARD"        = "Power BI Free"
        "PROJECTPROFESSIONAL"      = "Project Plan 3"
        "PROJECTPREMIUM"           = "Project Plan 5"
        "PROJECTESSENTIALS"        = "Project Plan 1"
        "VISIOCLIENT"              = "Visio Plan 2"
        "VISIONLINE"               = "Visio Plan 1"
        "STREAM"                   = "Microsoft Stream"
        "FLOW_FREE"                = "Power Automate Free"
        "POWERAPPS_VIRAL"          = "Power Apps Trial"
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

        $friendlyName = if ($skuDisplayNames.ContainsKey($sku.SkuPartNumber)) { $skuDisplayNames[$sku.SkuPartNumber] } else { $sku.SkuPartNumber }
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

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ TotalUnused = $totalUnused; TotalWaste = $totalWaste }) `
        -Notes @()
}
