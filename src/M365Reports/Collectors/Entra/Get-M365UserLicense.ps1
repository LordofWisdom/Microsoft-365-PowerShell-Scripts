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
                    $friendlyName = Get-M365SkuName $skuPartNumber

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
                    # Kiraci SKU listesinde olmayan atama rapordan dusmez; adi ve adetleri bilinmez.
                    if ($LicenseSkuId -and [string]$skuId -ne $LicenseSkuId) { continue }
                    Write-Warning "Unknown SKU ID for user $($user.UserPrincipalName): $skuId"
                    $rows.Add([PSCustomObject]@{
                        DisplayName = $user.DisplayName
                        UserPrincipalName = $user.UserPrincipalName
                        AccountEnabled = $user.AccountEnabled
                        LicenseName = 'Bilinmeyen lisans'
                        LicenseSKU = [string]$skuId
                        SkuId = $skuId
                        ServicePlans = ''
                        ConsumedUnits = $null
                        TotalUnits = $null
                        AvailableUnits = $null
                        ReportDate = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
                    })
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
