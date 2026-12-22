function Get-M365MailFlowRule {
    <#
    .SYNOPSIS
        Posta akisi (transport) kurallarini kosul, istisna ve eylemleriyle toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: EnabledCount, DisabledCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$EnabledOnly,
        [string]$RuleName,
        [switch]$SecurityRulesOnly
    )
    Clear-M365ReadError
    # Retrieve transport rules
    Write-Host "Retrieving mail flow (transport) rules..." -ForegroundColor Cyan
    $rows = @()
    $enabledCount = 0
    $disabledCount = 0

    $rules = Get-TransportRule

    if ($RuleName) {
        $rules = $rules | Where-Object { $_.Name -like "*$RuleName*" }
    }

    Write-Host "Found $(@($rules).Count) mail flow rule(s). Analyzing configurations...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($rule in $rules) {
        $progressCounter++
        Write-Progress -Activity "Processing Mail Flow Rules" -Status "Rule $progressCounter of $(@($rules).Count): $($rule.Name)" -PercentComplete (($progressCounter / @($rules).Count) * 100)

        # Filter by state
        if ($EnabledOnly -and $rule.State -ne "Enabled") {
            continue
        }

        # Count by state
        if ($rule.State -eq "Enabled") {
            $enabledCount++
        } else {
            $disabledCount++
        }

        # Determine rule category
        $category = "General"
        $isSecurityRule = $false

        if ($rule.Name -match "malware|spam|phish|encrypt|dlp|block|quarantine|reject") {
            $category = "Security"
            $isSecurityRule = $true
        }
        elseif ($rule.Name -match "disclaimer|signature|footer|header") {
            $category = "Disclaimer"
        }
        elseif ($rule.Name -match "forward|redirect") {
            $category = "Routing"
        }
        elseif ($rule.Name -match "compliance|retention|archive|legal") {
            $category = "Compliance"
        }

        # Skip if filtering for security rules only
        if ($SecurityRulesOnly -and -not $isSecurityRule) {
            continue
        }

        # Asagidaki sutunlar kosul/eylemlerin yalnizca yaygin olanlarini ayristirir. Kuralin tam metni
        # (Description) ayrica yazilir; ayristirilamayan bir kosul "None" gibi gosterilmez.
        $description = ([string](Get-M365PropValue $rule 'Description')).Trim()
        $hasDescription = $description -ne ''

        # Parse conditions
        $conditions = @()
        if ((Get-M365PropValue $rule 'From')) { $conditions += "From: $((Get-M365PropValue $rule 'From') -join ', ')" }
        if ((Get-M365PropValue $rule 'FromMemberOf')) { $conditions += "From Member Of: $((Get-M365PropValue $rule 'FromMemberOf') -join ', ')" }
        if ((Get-M365PropValue $rule 'SentTo')) { $conditions += "Sent To: $((Get-M365PropValue $rule 'SentTo') -join ', ')" }
        if ((Get-M365PropValue $rule 'SentToMemberOf')) { $conditions += "Sent To Member Of: $((Get-M365PropValue $rule 'SentToMemberOf') -join ', ')" }
        if ((Get-M365PropValue $rule 'SubjectContainsWords')) { $conditions += "Subject Contains: $((Get-M365PropValue $rule 'SubjectContainsWords') -join ', ')" }
        if ((Get-M365PropValue $rule 'SubjectOrBodyContainsWords')) { $conditions += "Subject/Body Contains: $((Get-M365PropValue $rule 'SubjectOrBodyContainsWords') -join ', ')" }
        if ((Get-M365PropValue $rule 'AttachmentExtensionMatchesWords')) { $conditions += "Attachment Ext: $((Get-M365PropValue $rule 'AttachmentExtensionMatchesWords') -join ', ')" }
        if ((Get-M365PropValue $rule 'FromScope')) { $conditions += "From Scope: $((Get-M365PropValue $rule 'FromScope'))" }
        if ((Get-M365PropValue $rule 'SentToScope')) { $conditions += "Sent To Scope: $((Get-M365PropValue $rule 'SentToScope'))" }

        $conditionsStr = if ($conditions.Count -gt 0) { $conditions -join "; " } elseif ($hasDescription) { "Kural metnine bakın" } else { "None" }

        # Parse exceptions
        $exceptions = @()
        if ((Get-M365PropValue $rule 'ExceptIfFrom')) { $exceptions += "Except From: $((Get-M365PropValue $rule 'ExceptIfFrom') -join ', ')" }
        if ((Get-M365PropValue $rule 'ExceptIfSentTo')) { $exceptions += "Except Sent To: $((Get-M365PropValue $rule 'ExceptIfSentTo') -join ', ')" }

        $exceptionsStr = if ($exceptions.Count -gt 0) { $exceptions -join "; " } elseif ($hasDescription) { "Kural metnine bakın" } else { "None" }

        # Parse actions
        $actions = @()
        if ((Get-M365PropValue $rule 'RejectMessageReasonText')) { $actions += "Reject: $((Get-M365PropValue $rule 'RejectMessageReasonText'))" }
        if ((Get-M365PropValue $rule 'DeleteMessage')) { $actions += "Delete Message" }
        if ((Get-M365PropValue $rule 'Quarantine')) { $actions += "Quarantine" }
        if ((Get-M365PropValue $rule 'RedirectMessageTo')) { $actions += "Redirect To: $((Get-M365PropValue $rule 'RedirectMessageTo') -join ', ')" }
        if ((Get-M365PropValue $rule 'BlindCopyTo')) { $actions += "BCC: $((Get-M365PropValue $rule 'BlindCopyTo') -join ', ')" }
        if ((Get-M365PropValue $rule 'PrependSubject')) { $actions += "Prepend Subject: $((Get-M365PropValue $rule 'PrependSubject'))" }
        if ((Get-M365PropValue $rule 'SetSCL')) { $actions += "Set SCL: $((Get-M365PropValue $rule 'SetSCL'))" }
        if ((Get-M365PropValue $rule 'ApplyClassification')) { $actions += "Apply Classification: $((Get-M365PropValue $rule 'ApplyClassification'))" }
        if ((Get-M365PropValue $rule 'ApplyHtmlDisclaimerText')) { $actions += "Add Disclaimer" }
        if ((Get-M365PropValue $rule 'SetHeaderName')) { $actions += "Set Header: $((Get-M365PropValue $rule 'SetHeaderName')) = $((Get-M365PropValue $rule 'SetHeaderValue'))" }
        # Kopya / yonlendirme eylemleri veri sizintisi acisindan onemli; onceden raporda gorunmuyordu.
        foreach ($extra in @(
                @{ Name = 'CopyTo'; Text = 'CC' }
                @{ Name = 'AddToRecipients'; Text = 'Add To' }
                @{ Name = 'AddManagerAsRecipientType'; Text = 'Add Manager As' }
                @{ Name = 'ModerateMessageByUser'; Text = 'Moderate By' }
                @{ Name = 'RouteMessageOutboundConnector'; Text = 'Route Via Connector' }
                @{ Name = 'SmtpRejectMessageRejectText'; Text = 'SMTP Reject' }
                @{ Name = 'GenerateIncidentReport'; Text = 'Incident Report To' }
                @{ Name = 'RemoveHeader'; Text = 'Remove Header' }
                @{ Name = 'ApplyRightsProtectionTemplate'; Text = 'Rights Protection' })) {
            $value = Get-M365PropValue $rule $extra.Name
            if ($value) { $actions += "$($extra.Text): $(@($value) -join ', ')" }
        }
        foreach ($flag in 'ModerateMessageByManager', 'ApplyOME', 'RemoveOME', 'RemoveOMEv2', 'RouteMessageOutboundRequireTls', 'StopRuleProcessing') {
            if ((Get-M365PropValue $rule $flag) -eq $true) { $actions += $flag }
        }

        $actionsStr = if ($actions.Count -gt 0) { $actions -join "; " } elseif ($hasDescription) { "Kural metnine bakın" } else { "None" }

        $obj = [PSCustomObject]@{
            RuleName = $rule.Name
            State = $rule.State
            Priority = $rule.Priority
            Category = $category
            Mode = $rule.Mode
            Conditions = $conditionsStr
            Exceptions = $exceptionsStr
            Actions = $actionsStr
            RuleText = $description
            Comments = (Get-M365PropValue $rule 'Comments')
            CreatedBy = (Get-M365PropValue $rule 'CreatedBy')
            WhenChanged = (Get-M365PropValue $rule 'WhenChanged')
            RuleVersion = (Get-M365PropValue $rule 'RuleVersion')
            IsSecurityRule = $isSecurityRule
            RuleIdentity = $rule.Identity
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Mail Flow Rules" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ EnabledCount = $enabledCount; DisabledCount = $disabledCount })
}
