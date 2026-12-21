function Get-M365LicenseUsage {
    <#
    .SYNOPSIS
        SKU bazinda atanan, bos ve toplam koltuklari toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'LicenseAssignment.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: TotalAssigned, TotalSeats, OverallUtilization, FreeSeats.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    function Get-M365SkuFriendlyName {
        param([string]$PartNumber)
        switch ($PartNumber) {
            'SPB' { 'Microsoft 365 Business Premium' }
            'O365_BUSINESS_PREMIUM' { 'Microsoft 365 Business Standard' }
            'O365_BUSINESS_ESSENTIALS' { 'Microsoft 365 Business Basic' }
            'O365_BUSINESS' { 'Microsoft 365 Apps for Business' }
            'ENTERPRISEPACK' { 'Office 365 E3' }
            'ENTERPRISEPREMIUM' { 'Office 365 E5' }
            'SPE_E3' { 'Microsoft 365 E3' }
            'SPE_E5' { 'Microsoft 365 E5' }
            'EMSPREMIUM' { 'Enterprise Mobility + Security E5' }
            'ATP_ENTERPRISE' { 'Microsoft Defender for Office 365 P1' }
            'THREAT_INTELLIGENCE' { 'Microsoft Defender for Office 365 P2' }
            'POWER_BI_PRO' { 'Power BI Pro' }
            'POWER_BI_PREMIUM_PER_USER' { 'Power BI Premium Per User' }
            'TEAMS_EXPLORATORY' { 'Microsoft Teams Exploratory' }
            'FLOW_FREE' { 'Power Automate Free' }
            default { $PartNumber }
        }
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $totalAssigned = 0
    $totalSeats = 0

    Write-Host "Retrieving subscribed SKUs..." -ForegroundColor Cyan

    $skus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
    Write-Host "Found $($skus.Count) SKU(s). Processing...`n" -ForegroundColor Green

    foreach ($sku in $skus) {
        $partNumber = [string](Get-M365PropValue $sku 'SkuPartNumber')
        $consumed = [int](Get-M365PropValue $sku 'ConsumedUnits')
        $prepaid = Get-M365PropValue $sku 'PrepaidUnits'
        $enabled = [int](Get-M365PropValue $prepaid 'Enabled')
        $available = $enabled - $consumed
        if ($available -lt 0) { $available = 0 }

        $totalAssigned += $consumed
        $totalSeats += $enabled

        $utilization = if ($enabled -gt 0) { [math]::Round(($consumed / $enabled) * 100, 1) } else { 0 }
        $servicePlans = @(Get-M365PropValue $sku 'ServicePlans' | Where-Object { $null -ne $_ })

        $rows.Add([PSCustomObject]@{
            SkuPartNumber = $partNumber
            FriendlyName = Get-M365SkuFriendlyName $partNumber
            SkuId = Get-M365PropValue $sku 'SkuId'
            Assigned = $consumed
            EnabledSeats = $enabled
            AvailableSeats = $available
            Utilization = "$utilization%"
            ServicePlanCount = $servicePlans.Count
            Suspended = [int](Get-M365PropValue $prepaid 'Suspended')
            Warning = [int](Get-M365PropValue $prepaid 'Warning')
        })
    }

    $overallUtilization = if ($totalSeats -gt 0) { [math]::Round(($totalAssigned / $totalSeats) * 100, 1) } else { 0 }
    $freeSeats = $totalSeats - $totalAssigned

    $notes = @(
        'Boş koltuklar maliyet israfıdır; kullanılmayan lisansları azaltmayı veya yeniden atamayı değerlendirin.',
        'Bu rapor anlık lisans doluluk görüntüsüdür; geçmişe dönük trend için Microsoft 365 kullanım raporlarını kullanın.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ TotalAssigned = $totalAssigned; TotalSeats = $totalSeats; OverallUtilization = $overallUtilization; FreeSeats = $freeSeats }) `
        -Notes $notes
}
