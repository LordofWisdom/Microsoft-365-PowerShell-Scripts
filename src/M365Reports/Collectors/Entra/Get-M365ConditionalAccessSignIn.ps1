function Get-M365ConditionalAccessSignIn {
    <#
    .SYNOPSIS
        Oturum acma kayitlarini uygulanan kosullu erisim ilkeleriyle toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes "AuditLog.Read.All", "Policy.Read.All"
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: SignInTotal, SuccessCount, FailureCount, CaAppliedCount.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [string]$UserPrincipalName,
        [ValidateSet("Success","Failure","All")]
        [string]$SignInStatus = "All",
        [switch]$FailedOnly
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $successCount = 0
    $failureCount = 0
    $caAppliedCount = 0

    # 'Z' in a format string only labels the value as UTC; convert local time first
    $startUtc = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $endUtc = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $filter = "createdDateTime ge $startUtc and createdDateTime le $endUtc"

    if ($UserPrincipalName) {
        $filter += " and userPrincipalName eq $(ConvertTo-M365ODataLiteral $UserPrincipalName)"
    }

    $signIns = Get-MgAuditLogSignIn -Filter $filter -All -ErrorAction Stop

    Write-Host "Found $(@($signIns).Count) sign-in record(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($signIn in $signIns) {
        $progressCounter++
        Write-Progress -Activity "Processing Sign-Ins" -Status "Record $progressCounter of $(@($signIns).Count)" -PercentComplete (($progressCounter / @($signIns).Count) * 100)

        $errorCode = $null
        $failureReason = ''
        if ($signIn.Status) {
            $errorCode = $signIn.Status.ErrorCode
            $failureReason = [string]$signIn.Status.FailureReason
        }
        $status = if ($errorCode -eq 0) { "Success" } else { "Failure" }

        if ($status -eq "Success") { $successCount++ } else { $failureCount++ }

        if ($FailedOnly -and $status -eq "Success") { continue }
        if ($SignInStatus -ne "All" -and $status -ne $SignInStatus) { continue }

        # Parse Conditional Access details
        $caPolicies = @()
        $caResult = "Not Applied"

        # Graph signIn kaynaginda alan adi appliedConditionalAccessPolicies'tir (SDK: AppliedConditionalAccessPolicies).
        # Yalnizca uygulama Policy.Read.All (veya Policy.Read.ConditionalAccess) iznine, oturum acan kullanici da
        # kosullu erisim verisini okuyabilen bir role sahipse doldurulur (Learn: signIn kaynagi).
        $appliedPolicies = @(Get-M365PropValue $signIn 'AppliedConditionalAccessPolicies' | Where-Object { $null -ne $_ })
        if ($appliedPolicies.Count -gt 0) {
            # Liste, kosulu tutmayan (notApplied), kapali (notEnabled) ve yalnizca rapor modundaki ilkeleri de
            # icerir; "uygulandi" yalnizca success / failure demektir (Learn: appliedConditionalAccessPolicy).
            if (@($appliedPolicies | Where-Object { [string](Get-M365PropValue $_ 'Result') -in @('success', 'failure') }).Count -gt 0) { $caAppliedCount++ }
            foreach ($policy in $appliedPolicies) {
                $caPolicies += "$(Get-M365PropValue $policy 'DisplayName') ($(Get-M365PropValue $policy 'Result'))"
            }
            $caResult = $caPolicies -join "; "
        }

        $browser = ''
        $os = ''
        if ($signIn.DeviceDetail) {
            $browser = [string]$signIn.DeviceDetail.Browser
            $os = [string]$signIn.DeviceDetail.OperatingSystem
        }
        $city = ''
        $country = ''
        if ($signIn.Location) {
            $city = [string]$signIn.Location.City
            $country = [string]$signIn.Location.CountryOrRegion
        }

        $obj = [PSCustomObject]@{
            CreatedDateTime = $signIn.CreatedDateTime
            UserPrincipalName = $signIn.UserPrincipalName
            UserDisplayName = $signIn.UserDisplayName
            AppDisplayName = $signIn.AppDisplayName
            ClientAppUsed = $signIn.ClientAppUsed
            DeviceDetailBrowser = $browser
            DeviceDetailOS = $os
            Location = $city
            Country = $country
            IPAddress = $signIn.IpAddress
            SignInStatus = $status
            ErrorCode = $errorCode
            FailureReason = $failureReason
            ConditionalAccessPolicies = $caResult
            IsInteractive = $signIn.IsInteractive
            RiskLevel = $signIn.RiskLevelDuringSignIn
            RiskState = $signIn.RiskState
            CorrelationId = $signIn.CorrelationId
        }

        $rows.Add($obj)
    }

    Write-Progress -Activity "Processing Sign-Ins" -Completed

    $notes = @()
    if ($failureCount -gt 0) { $notes += "$failureCount başarısız giriş var; başarısızlık nedenlerini inceleyin." }

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ SignInTotal = @($signIns).Count; SuccessCount = $successCount; FailureCount = $failureCount; CaAppliedCount = $caAppliedCount }) `
        -Notes $notes
}
