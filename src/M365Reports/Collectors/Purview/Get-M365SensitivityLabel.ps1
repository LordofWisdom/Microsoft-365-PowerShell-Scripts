function Get-M365SensitivityLabel {
    <#
    .SYNOPSIS
        Duyarlilik etiketlerini ve yayin durumlarini toplar.
    .DESCRIPTION
        Acik bir Security & Compliance oturumu gerekir: Connect-M365Compliance
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: LabelTotal, PoliciesFailed.
    #>
    [CmdletBinding()]
    param(
        [switch]$PublishedOnly
    )
    Clear-M365ReadError
    # Etiketin korumasi Get-Label ciktisinda ayri alan degildir; LabelActions icinde JSON metinleri olarak gelir:
    # {"Type":"encrypt","SubType":null,"Settings":[{"Key":"disabled","Value":"false"},...]}. "disabled=true" olan
    # eylem kapalidir. LabelActions hic yoksa ya da cozulemezse sonuc "Bilinmiyor" olur, "Hayir" degil.
    function Test-M365LabelAction {
        param($Label, [string[]]$ActionType)
        if (-not $Label.PSObject.Properties['LabelActions']) { return 'Bilinmiyor' }
        try {
            foreach ($json in @(Get-M365PropValue $Label 'LabelActions' | Where-Object { $_ })) {
                $parsed = [string]$json | ConvertFrom-Json -ErrorAction Stop
                foreach ($action in @($parsed)) {
                    if ($ActionType -notcontains [string](Get-M365PropValue $action 'Type')) { continue }
                    $off = @(Get-M365PropValue $action 'Settings' | Where-Object { [string](Get-M365PropValue $_ 'Key') -eq 'disabled' -and [string](Get-M365PropValue $_ 'Value') -eq 'true' })
                    if ($off.Count -eq 0) { return $true }
                }
            }
            return $false
        }
        catch { return 'Bilinmiyor' }
    }

    $rows = @()
    $labelTotal = 0
    $policiesFailed = $false

    $labels = @(Get-Label -ErrorAction Stop)
    $labelTotal = $labels.Count
    $labelPolicies = @(Invoke-M365Read -Source 'Duyarlılık etiketi ilkeleri (Get-LabelPolicy)' -Failed ([ref]$policiesFailed) -ScriptBlock { Get-LabelPolicy })
    Write-Host "Found $labelTotal label(s), $($labelPolicies.Count) label policy/policies.`n" -ForegroundColor Green

    foreach ($label in $labels) {
        $labelGuid = [string](Get-M365PropValue $label 'Guid')
        $labelKeys = @('Guid', 'ImmutableId', 'Name' | ForEach-Object { [string](Get-M365PropValue $label $_) } | Where-Object { $_ })

        $publishedBy = @(foreach ($p in $labelPolicies) {
            $policyLabels = @(Get-M365PropValue $p 'Labels' | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ })
            if (@($labelKeys | Where-Object { $policyLabels -contains $_ }).Count -gt 0) { [string](Get-M365PropValue $p 'Name') }
        })

        $isPublished = ($publishedBy.Count -gt 0)
        if ($policiesFailed) { $isPublished = 'Okunamadı' }
        if ($PublishedOnly -and -not $isPublished) { continue }

        $rows += [PSCustomObject]@{
            LabelName = Get-M365PropValue $label 'DisplayName'
            Description = Get-M365PropValue $label 'Comment'
            IsPublished = $isPublished
            PublishedBy = if ($policiesFailed) { 'Okunamadı' } elseif ($isPublished) { $publishedBy -join '; ' } else { "Not Published" }
            Priority = Get-M365PropValue $label 'Priority'
            EncryptionEnabled = Test-M365LabelAction -Label $label -ActionType 'encrypt'
            ContentMarkingEnabled = Test-M365LabelAction -Label $label -ActionType 'applycontentmarking', 'applywatermarking'
            SiteAndGroupProtectionEnabled = Test-M365LabelAction -Label $label -ActionType 'protectgroup', 'protectsite'
            ParentLabel = Get-M365PropValue $label 'ParentId'
            Tooltip = Get-M365PropValue $label 'Tooltip'
            CreatedBy = Get-M365PropValue $label 'CreatedBy'
            ModifiedBy = Get-M365PropValue $label 'LastModifiedBy'
            WhenCreated = Get-M365PropValue $label 'WhenCreatedUTC'
            LabelId = $labelGuid
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ LabelTotal = $labelTotal; PoliciesFailed = $policiesFailed })
}
