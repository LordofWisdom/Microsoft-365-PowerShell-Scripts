function Get-M365EDiscoveryCase {
    <#
    .SYNOPSIS
        eDiscovery davalarini, uyelerini, aramalarini ve istege bagli bekletmelerini toplar.
    .DESCRIPTION
        Acik bir Security & Compliance oturumu gerekir: Connect-M365Compliance
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: CaseTotal, ActiveCount, ClosedCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Active","Closed","All")][string]$CaseStatus = "All",
        [switch]$IncludeHolds
    )
    Clear-M365ReadError
    $rows = @()
    $activeCount = 0
    $closedCount = 0
    $caseTotal = 0
    $premiumFailed = $false

    # Learn: -CaseType verilmezse yalnizca eDiscovery (Standard) davalari doner; Premium ayri okunur.
    $cases = @(Get-ComplianceCase -ErrorAction Stop)
    $cases += @(Invoke-M365Read -Source 'eDiscovery Premium davaları (Get-ComplianceCase -CaseType AdvancedEdiscovery)' -Failed ([ref]$premiumFailed) -ScriptBlock { Get-ComplianceCase -CaseType AdvancedEdiscovery } | Where-Object { $null -ne $_ })
    $caseTotal = $cases.Count

    Write-Host "Found $caseTotal case(s).`n" -ForegroundColor Green

    foreach ($case in $cases) {
        $status = [string](Get-M365PropValue $case 'Status')

        if ($status -eq "Active") { $activeCount++ } else { $closedCount++ }

        if ($CaseStatus -ne "All" -and $status -ne $CaseStatus) { continue }

        $caseName = [string](Get-M365PropValue $case 'Name')
        $membersFailed = $searchesFailed = $holdsFailed = $false
        $members = @(Invoke-M365Read -Source 'eDiscovery dava üyeleri (Get-ComplianceCaseMember)' -Failed ([ref]$membersFailed) -ScriptBlock { Get-ComplianceCaseMember -Case $caseName })
        # Learn: Get-ComplianceSearch -Case yalnizca Standard davalar icindir; Premium icin sayi bos kalir.
        $isPremium = [string](Get-M365PropValue $case 'CaseType') -eq 'AdvancedEdiscovery'
        $searches = if ($isPremium) { @() } else { @(Invoke-M365Read -Source 'eDiscovery aramaları (Get-ComplianceSearch)' -Failed ([ref]$searchesFailed) -ScriptBlock { Get-ComplianceSearch -Case $caseName }) }

        $holds = "Not Retrieved"
        $holdCount = $null

        if ($IncludeHolds) {
            $caseHolds = @(Invoke-M365Read -Source 'eDiscovery saklama tutmaları (Get-CaseHoldPolicy)' -Failed ([ref]$holdsFailed) -ScriptBlock { Get-CaseHoldPolicy -Case $caseName })
            $holdCount = if ($holdsFailed) { $null } else { $caseHolds.Count }
            $holds = if ($holdsFailed) { 'Okunamadı' } elseif ($holdCount -gt 0) { (@($caseHolds | ForEach-Object { Get-M365PropValue $_ 'Name' }) | Where-Object { $_ }) -join "; " } else { "None" }
        }

        $rows += [PSCustomObject]@{
            CaseName = $caseName
            Status = $status
            CaseType = Get-M365PropValue $case 'CaseType'
            CreatedDateTime = Get-M365PropValue $case 'CreatedDateTime'
            ClosedDateTime = Get-M365PropValue $case 'ClosedDateTime'
            CreatedBy = Get-M365PropValue $case 'CreatedBy'
            MemberCount = if ($membersFailed) { $null } else { $members.Count }
            SearchCount = if ($searchesFailed -or $isPremium) { $null } else { @($searches).Count }
            HoldCount = $holdCount
            Holds = $holds
            Description = Get-M365PropValue $case 'Description'
            CaseId = Get-M365PropValue $case 'Identity'
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ CaseTotal = $caseTotal; ActiveCount = $activeCount; ClosedCount = $closedCount })
}
