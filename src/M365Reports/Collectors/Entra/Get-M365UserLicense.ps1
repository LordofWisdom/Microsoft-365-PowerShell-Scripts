function Get-M365UserLicense {
    <#
    .SYNOPSIS
        Kullanicilara atanmis lisanslari SKU bilgisiyle toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "User.Read.All", "LicenseAssignment.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: DisabledWithLicense.
    #>
    [CmdletBinding()]
    param(
        [string]$UserPrincipalName,
        [string]$LicenseSkuId,
        [switch]$IncludeDisabledUsers,
        [switch]$ShowServicePlans
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $SkuLookup = @{}
    # License SKU friendly name mapping
    # NOT: SKU kodlari her zaman urun adiyla ayni degildir!
    #   O365_BUSINESS_PREMIUM  = Microsoft 365 Business STANDARD (eski ad; icinde PREMIUM gecer)
    #   SPB                    = Microsoft 365 Business PREMIUM
    $skuMappings = @{
        # --- Isletme (Business) paketleri ---
        "O365_BUSINESS_ESSENTIALS" = "Microsoft 365 Business Basic"
        "O365_BUSINESS_PREMIUM"    = "Microsoft 365 Business Standard"
        "SPB"                      = "Microsoft 365 Business Premium"
        "O365_BUSINESS"            = "Microsoft 365 Apps for business"
        "SMB_BUSINESS"             = "Microsoft 365 Business (eski)"
        "SMB_BUSINESS_ESSENTIALS"  = "Microsoft 365 Business Basic (eski)"
        "SMB_BUSINESS_PREMIUM"     = "Microsoft 365 Business Premium (eski)"

        # --- Kurumsal (Enterprise) paketleri ---
        "SPE_E3"                   = "Microsoft 365 E3"
        "SPE_E5"                   = "Microsoft 365 E5"
        "SPE_F1"                   = "Microsoft 365 F1"
        "DESKLESSPACK"             = "Microsoft 365 F3"
        "ENTERPRISEPREMIUM"        = "Office 365 E5"
        "ENTERPRISEPACK"           = "Office 365 E3"
        "STANDARDPACK"             = "Office 365 E1"

        # --- Guvenlik / kimlik ---
        "AAD_PREMIUM"              = "Microsoft Entra ID P1"
        "AAD_PREMIUM_P2"           = "Microsoft Entra ID P2"
        "EMS"                      = "Enterprise Mobility + Security E3"
        "EMSPREMIUM"               = "Enterprise Mobility + Security E5"
        "INTUNE_A"                 = "Microsoft Intune Plan 1"
        "ATP_ENTERPRISE"           = "Microsoft Defender for Office 365 P1"
        "THREAT_INTELLIGENCE"      = "Microsoft Defender for Office 365 P2"

        # --- Tekil servis paketleri ---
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

    # Retrieve organization license SKUs ONCE (critical: no API calls in loops)
    Write-Host "Retrieving organization license SKUs..." -ForegroundColor Cyan

    try {
        $subscribedSkus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
        Write-Host "Retrieved $($subscribedSkus.Count) license SKU(s)." -ForegroundColor Green

        # Create hashtable for FAST lookups (no API calls in user loop)
        foreach ($sku in $subscribedSkus) {
            $SkuLookup[$sku.SkuId] = $sku
        }

        Write-Host "SKU lookup table created for optimized processing.`n" -ForegroundColor Green
    }
    catch {
        throw "License SKUs could not be read (LicenseAssignment.Read.All required): $($_.Exception.Message)"
    }

    # Retrieve users
    Write-Host "Retrieving user license information..." -ForegroundColor Cyan

    $users = @()

    if ($UserPrincipalName) {
        $users = @(Get-MgUser -UserId $UserPrincipalName `
            -Property DisplayName, UserPrincipalName, AccountEnabled, AssignedLicenses, LicenseAssignmentStates `
            -ErrorAction Stop)
        Write-Host "Retrieved specific user: $UserPrincipalName" -ForegroundColor Green
    }
    else {
        $filter = "assignedLicenses/`$count ne 0"
        if (-not $IncludeDisabledUsers) {
            $filter += " and accountEnabled eq true"
        }

        $users = Get-MgUser -Filter $filter `
            -ConsistencyLevel eventual `
            -CountVariable userCount `
            -All `
            -Property DisplayName, UserPrincipalName, AccountEnabled, AssignedLicenses, LicenseAssignmentStates `
            -ErrorAction Stop

        Write-Host "Retrieved $(@($users).Count) licensed user(s)." -ForegroundColor Green
    }

    Write-Host "Processing users...`n" -ForegroundColor Cyan

    $progressCounter = 0

    foreach ($user in $users) {
        $progressCounter++
        Write-Progress -Activity "Processing Users" `
            -Status "User $progressCounter of $(@($users).Count): $($user.UserPrincipalName)" `
            -PercentComplete (($progressCounter / @($users).Count) * 100)

        if ($user.AssignedLicenses.Count -gt 0) {
            foreach ($license in $user.AssignedLicenses) {
                $skuId = $license.SkuId

                # Lookup SKU from hashtable (FAST - no API call)
                if ($SkuLookup.ContainsKey($skuId)) {
                    $subscribedSku = $SkuLookup[$skuId]
                    $skuPartNumber = $subscribedSku.SkuPartNumber
                    $friendlyName = if ($skuMappings.ContainsKey($skuPartNumber)) {
                        $skuMappings[$skuPartNumber]
                    } else {
                        $skuPartNumber
                    }

                    # Apply license filter if specified
                    # Accept either the SKU GUID (SkuId) or the SkuPartNumber (e.g. SPE_E5)
                    if ($LicenseSkuId -and ([string]$skuId -ne $LicenseSkuId) -and ($skuPartNumber -ne $LicenseSkuId)) {
                        continue
                    }

                    $servicePlans = ""
                    if ($ShowServicePlans -and $subscribedSku.ServicePlans) {
                        $servicePlans = ($subscribedSku.ServicePlans |
                            ForEach-Object { $_.ServicePlanName }) -join "; "
                    }

                    $obj = [PSCustomObject]@{
                        DisplayName = $user.DisplayName
                        UserPrincipalName = $user.UserPrincipalName
                        AccountEnabled = $user.AccountEnabled
                        LicenseName = $friendlyName
                        LicenseSKU = $skuPartNumber
                        SkuId = $skuId
                        ServicePlans = $servicePlans
                        ConsumedUnits = $subscribedSku.ConsumedUnits
                        TotalUnits = if ($subscribedSku.PrepaidUnits) { $subscribedSku.PrepaidUnits.Enabled } else { 0 }
                        AvailableUnits = if ($subscribedSku.PrepaidUnits) {
                            $subscribedSku.PrepaidUnits.Enabled - $subscribedSku.ConsumedUnits
                        } else { 0 }
                        ReportDate = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
                    }

                    $rows.Add($obj)
                }
                else {
                    Write-Warning "Unknown SKU ID for user $($user.UserPrincipalName): $skuId"
                }
            }
        }
    }

    Write-Progress -Activity "Processing Users" -Completed

    Write-Host "`nProcessing completed successfully." -ForegroundColor Green

    $disabledWithLicense = @($rows | Where-Object { -not $_.AccountEnabled }).Count

    $notes = @()
    if ($disabledWithLicense -gt 0) { $notes += "Devre dışı $disabledWithLicense hesapta lisans atanmış görünüyor; lisans geri alınarak maliyet azaltılabilir." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ DisabledWithLicense = $disabledWithLicense }) `
        -Notes $notes
}
