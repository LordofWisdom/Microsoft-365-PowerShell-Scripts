function Get-M365RiskySignIn {
    <#
    .SYNOPSIS
        Entra ID oturum acma gunlugundeki (v1.0) riskli girisleri toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir: Connect-M365GraphService -Scopes 'AuditLog.Read.All'
        Entra ID P2 olmayan kiracida risk alanlari gizlidir; "riskli giris yok" yerine hata firlatir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: Total, High, Medium, Low.
    .EXAMPLE
        (Get-M365RiskySignIn -RiskLevel high).Rows
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-7),
        [datetime]$EndDate = (Get-Date),
        [ValidateSet('low', 'medium', 'high', 'All')][string]$RiskLevel = 'All',
        [string]$UserPrincipalName
    )
    if ($StartDate -ge $EndDate) { throw 'StartDate must be earlier than EndDate.' }
    if ($UserPrincipalName) {
        $UserPrincipalName = $UserPrincipalName.Trim()
        if (-not (Test-M365UserPrincipalName $UserPrincipalName)) { throw "Gecersiz UserPrincipalName: '$UserPrincipalName'." }
    }
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $highRiskCount = 0
    $mediumRiskCount = 0
    $lowRiskCount = 0

    # Graph createdDateTime degerlerini UTC olarak bekler; yerel saat once UTC'ye cevrilir.
    $startUtc = $StartDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $endUtc = $EndDate.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $baseFilter = "createdDateTime ge $startUtc and createdDateTime le $endUtc"

    if ($UserPrincipalName) {
        # Giris gunlugu UPN'leri kucuk harfle saklar.
        $baseFilter += " and userPrincipalName eq $(ConvertTo-M365ODataLiteral $UserPrincipalName.ToLowerInvariant())"
    }

    # Lisans kontrolu: Entra ID P2 olmayan kiracilarda risk alanlari 'hidden' doner.
    # Bu durumda "riskli giris yok" demek yaniltici olur; acik hata verilir.
    $probe = @(Get-MgAuditLogSignIn -Filter $baseFilter -Top 1 -ErrorAction Stop)
    if ($probe.Count -gt 0 -and [string](Get-M365PropValue $probe[0] 'RiskLevelDuringSignIn') -eq 'hidden') {
        throw "Risk data is hidden for this tenant (riskLevelDuringSignIn = 'hidden'). Microsoft Entra ID P2 is required; risky sign-ins cannot be reported."
    }

    # riskLevelDuringSignIn yalnizca 'eq' filtresini destekler; her duzey ayri sorgulanir.
    $levels = if ($RiskLevel -eq 'All') { @('high', 'medium', 'low') } else { @($RiskLevel.ToLowerInvariant()) }

    foreach ($level in $levels) {
        Write-Host "  Querying risk level '$level'..." -ForegroundColor Gray
        $signIns = @(Get-MgAuditLogSignIn -Filter "$baseFilter and riskLevelDuringSignIn eq $(ConvertTo-M365ODataLiteral $level)" -All -ErrorAction Stop)

        foreach ($signIn in $signIns) {
            switch ($level) {
                'high'   { $highRiskCount++ }
                'medium' { $mediumRiskCount++ }
                'low'    { $lowRiskCount++ }
            }

            $loc = Get-M365PropValue $signIn 'Location'
            $city = [string](Get-M365PropValue $loc 'City')
            $country = [string](Get-M365PropValue $loc 'CountryOrRegion')
            $location = (@($city, $country) | Where-Object { $_ }) -join ', '

            $eventTypes = @(Get-M365PropValue $signIn 'RiskEventTypesV2')
            if (@($eventTypes | Where-Object { $_ }).Count -eq 0) { $eventTypes = @(Get-M365PropValue $signIn 'RiskEventTypes') }

            $rows.Add([PSCustomObject]@{
                UserPrincipalName   = Get-M365PropValue $signIn 'UserPrincipalName'
                UserDisplayName     = Get-M365PropValue $signIn 'UserDisplayName'
                RiskLevel           = Get-M365PropValue $signIn 'RiskLevelDuringSignIn'
                RiskLevelAggregated = Get-M365PropValue $signIn 'RiskLevelAggregated'
                RiskState           = Get-M365PropValue $signIn 'RiskState'
                RiskDetail          = Get-M365PropValue $signIn 'RiskDetail'
                RiskEventTypes      = (@($eventTypes | Where-Object { $_ }) -join ', ')
                CreatedDateTime     = Get-M365PropValue $signIn 'CreatedDateTime'
                AppDisplayName      = Get-M365PropValue $signIn 'AppDisplayName'
                IPAddress           = Get-M365PropValue $signIn 'IPAddress'
                Location            = $location
                IsInteractive       = Get-M365PropValue $signIn 'IsInteractive'
                CorrelationId       = Get-M365PropValue $signIn 'CorrelationId'
                UserId              = Get-M365PropValue $signIn 'UserId'
            })
        }
    }

    $notes = @(
        'Yüksek riskli girişleri hemen inceleyin; ele geçirilmiş hesapları araştırın.',
        'Kaynak: Entra ID oturum açma günlüğü (v1.0, yalnızca etkileşimli kullanıcı girişleri). Saklama süresi lisansa bağlıdır.'
    )
    if ($highRiskCount -gt 0) { $notes += "Bu raporda $highRiskCount yüksek riskli giriş var." }

    return New-M365ReportResult -Rows @($rows | Sort-Object CreatedDateTime -Descending) `
        -Summary ([ordered]@{ Total = $rows.Count; High = $highRiskCount; Medium = $mediumRiskCount; Low = $lowRiskCount }) `
        -Notes $notes
}
