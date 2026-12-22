function Get-M365InactiveUser {
    <#
    .SYNOPSIS
        Belirtilen gun sayisindan uzun suredir oturum acmayan etkin hesaplari toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "User.Read.All", "AuditLog.Read.All", "LicenseAssignment.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: InactiveCount, NeverSignedInCount, LicensedInactive.
    #>
    [CmdletBinding()]
    param(
        [ValidateRange(1, 365)]
        [int]$InactiveDays = 90,
        [string]$Department,
        [switch]$LicensedOnly,
        [switch]$IncludeNeverSignedIn
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $SkuLookup = @{}
    $InactiveCount = 0
    $NeverSignedInCount = 0
    # Calculate threshold date
    $thresholdDate = (Get-Date).AddDays(-$InactiveDays)
    Write-Host "Identifying users inactive since: $($thresholdDate.ToString('yyyy-MM-dd'))" -ForegroundColor Cyan
    Write-Host "Threshold: $InactiveDays days`n" -ForegroundColor Cyan

    # Retrieve all SKUs ONCE (critical: no API calls in loops)
    Write-Host "Retrieving organization license SKUs..." -ForegroundColor Cyan

    try {
        $skuReadFailed = $false
        $subscribedSkus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
        Write-Host "Retrieved $($subscribedSkus.Count) license SKU(s)." -ForegroundColor Green

        # Create hashtable for FAST lookups
        foreach ($sku in $subscribedSkus) {
            $SkuLookup[$sku.SkuId] = $sku
        }

        Write-Host "SKU lookup table created for optimized processing.`n" -ForegroundColor Green
    }
    catch {
        Write-Host "Error retrieving license SKUs: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "Continuing without license information..." -ForegroundColor Yellow
        $skuReadFailed = $true
        Add-M365ReadError -Source 'Lisans listesi (Get-MgSubscribedSku)' -Message $_.Exception.Message
    }

    # Build user filter
    $filter = "accountEnabled eq true"
    if ($Department) {
        $filter += " and department eq $(ConvertTo-M365ODataLiteral $Department)"
    }
    if ($LicensedOnly) {
        $filter += " and assignedLicenses/`$count ne 0"
    }

    # Retrieve users
    Write-Host "Retrieving user accounts..." -ForegroundColor Cyan

    $properties = @(
        "DisplayName",
        "UserPrincipalName",
        "AccountEnabled",
        "SignInActivity",
        "CreatedDateTime",
        "AssignedLicenses",
        "Department",
        "JobTitle",
        "OfficeLocation",
        "Mail"
    )

    $users = Get-MgUser -Filter $filter `
        -ConsistencyLevel eventual `
        -CountVariable userCount `
        -All `
        -Property $properties `
        -ErrorAction Stop

    Write-Host "Retrieved $(@($users).Count) user account(s)." -ForegroundColor Green
    Write-Host "Analyzing activity...`n" -ForegroundColor Cyan

    $progressCounter = 0

    foreach ($user in $users) {
        $progressCounter++
        Write-Progress -Activity "Analyzing User Activity" `
            -Status "User $progressCounter of $(@($users).Count): $($user.UserPrincipalName)" `
            -PercentComplete (($progressCounter / @($users).Count) * 100)

        $lastSignIn = $null
        $lastNonInteractiveSignIn = $null
        $daysSinceSignIn = $null
        $status = "Active"
        $mostRecentSignIn = $null

        if ($user.SignInActivity) {
            $lastSignIn = ConvertFrom-M365ServiceTime $user.SignInActivity.LastSignInDateTime
            $lastNonInteractiveSignIn = ConvertFrom-M365ServiceTime $user.SignInActivity.LastNonInteractiveSignInDateTime

            # Determine most recent sign-in
            if ($lastSignIn -and $lastNonInteractiveSignIn) {
                $mostRecentSignIn = if ($lastSignIn -gt $lastNonInteractiveSignIn) { $lastSignIn } else { $lastNonInteractiveSignIn }
            }
            elseif ($lastSignIn) {
                $mostRecentSignIn = $lastSignIn
            }
            elseif ($lastNonInteractiveSignIn) {
                $mostRecentSignIn = $lastNonInteractiveSignIn
            }

            if ($mostRecentSignIn) {
                $daysSinceSignIn = (New-TimeSpan -Start $mostRecentSignIn -End (Get-Date)).Days

                if ($mostRecentSignIn -lt $thresholdDate) {
                    $status = "Inactive"
                    $InactiveCount++
                }
            }
            else {
                $status = "Never Signed In"
                $NeverSignedInCount++
                $daysSinceSignIn = (New-TimeSpan -Start (ConvertFrom-M365ServiceTime $user.CreatedDateTime) -End (Get-Date)).Days
            }
        }
        else {
            $status = "Never Signed In"
            $NeverSignedInCount++
            if ($user.CreatedDateTime) {
                $daysSinceSignIn = (New-TimeSpan -Start (ConvertFrom-M365ServiceTime $user.CreatedDateTime) -End (Get-Date)).Days
            }
        }

        # Filter based on status
        if ($status -eq "Inactive" -or ($status -eq "Never Signed In" -and $IncludeNeverSignedIn)) {
            $licenseCount = if ($user.AssignedLicenses) { $user.AssignedLicenses.Count } else { 0 }
            $licenseNames = @()

            # Use hashtable lookup (FAST - no API call)
            if ($licenseCount -gt 0 -and $SkuLookup.Count -gt 0) {
                foreach ($license in $user.AssignedLicenses) {
                    if ($SkuLookup.ContainsKey($license.SkuId)) {
                        $licenseNames += $SkuLookup[$license.SkuId].SkuPartNumber
                    }
                }
            }

            $obj = [PSCustomObject]@{
                DisplayName = $user.DisplayName
                UserPrincipalName = $user.UserPrincipalName
                Mail = $user.Mail
                Department = $user.Department
                JobTitle = $user.JobTitle
                OfficeLocation = $user.OfficeLocation
                Status = $status
                LastInteractiveSignIn = if ($lastSignIn) { $lastSignIn.ToString('yyyy-MM-dd HH:mm:ss') } else { "Never" }
                LastNonInteractiveSignIn = if ($lastNonInteractiveSignIn) { $lastNonInteractiveSignIn.ToString('yyyy-MM-dd HH:mm:ss') } else { "Never" }
                DaysSinceLastActivity = $daysSinceSignIn
                AccountCreated = if ($user.CreatedDateTime) { (ConvertFrom-M365ServiceTime $user.CreatedDateTime).ToString('yyyy-MM-dd') } else { "Unknown" }
                LicenseCount = $licenseCount
                AssignedLicenses = if ($skuReadFailed -and $licenseCount -gt 0) { 'Okunamadı' } elseif ($licenseNames.Count -gt 0) { $licenseNames -join "; " } else { "None" }
                ReportDate = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            }

            $rows.Add($obj)
        }
    }

    Write-Progress -Activity "Analyzing User Activity" -Completed

    Write-Host "`nAnalysis completed successfully." -ForegroundColor Green

    $licensedInactive = @($rows | Where-Object { $_.LicenseCount -gt 0 }).Count

    $notes = @()
    if ($licensedInactive -gt 0) { $notes += "Lisanslı $licensedInactive pasif hesap var; lisanslar geri alınarak maliyet azaltılabilir." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ InactiveCount = $inactiveCount; NeverSignedInCount = $neverSignedInCount; LicensedInactive = $licensedInactive }) `
        -Notes $notes
}
