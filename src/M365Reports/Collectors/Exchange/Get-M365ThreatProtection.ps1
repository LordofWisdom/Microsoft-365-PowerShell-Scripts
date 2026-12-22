function Get-M365ThreatProtection {
    <#
    .SYNOPSIS
        Defender for Office 365 algilamalarini; algilama yoksa ilke yapilandirmasini toplar.
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Rows bos ve ReadErrors dolu ise hicbir veri okunamamistir; 'tehdit yok' anlamina gelmez.
    .OUTPUTS
        M365Reports.ReportResult. Summary: SafeLinksCount, SafeAttachmentsCount, AntiPhishCount.
    #>
    [CmdletBinding()]
    param(
        [datetime]$StartDate = (Get-Date).AddDays(-30),
        [datetime]$EndDate = (Get-Date),
        [ValidateSet("SafeLinks","SafeAttachments","AntiPhish","All")][string]$ProtectionType = "All",
        [string]$RecipientAddress
    )
    if ($StartDate -gt $EndDate) { throw 'StartDate cannot be after EndDate.' }
    Clear-M365ReadError
    # Retrieve threat protection data
    Write-Host "Retrieving Microsoft Defender threat protection data..." -ForegroundColor Cyan
    Write-Host "Note: This requires Defender for Office 365 licensing.`n" -ForegroundColor Yellow

    $rows = @()
    $safeLinksCount = 0
    $safeAttachmentsCount = 0
    $antiPhishCount = 0

    # Get ATP policy information
    Write-Host "Checking ATP policies..." -ForegroundColor Cyan

    # Okunamayan ilke/kayit raporda gorunur (Faz 3.5); "ilke yok" sanilmasin.
    $safeLinksPolicy = @(Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { Get-SafeLinksPolicy } -Default @())
    $safeAttachmentPolicy = @(Invoke-M365Read -Source 'Safe Attachments ilkeleri' -ScriptBlock { Get-SafeAttachmentPolicy } -Default @())
    $antiPhishPolicy = @(Invoke-M365Read -Source 'Anti-Phish ilkeleri' -ScriptBlock { Get-AntiPhishPolicy } -Default @())

    Write-Host "Found $(@($safeLinksPolicy).Count) Safe Links policy/policies" -ForegroundColor Green
    Write-Host "Found $(@($safeAttachmentPolicy).Count) Safe Attachments policy/policies" -ForegroundColor Green
    Write-Host "Found $(@($antiPhishPolicy).Count) Anti-Phish policy/policies`n" -ForegroundColor Green

    # Get threat detections from audit log
    Write-Host "Searching for threat detections in audit log..." -ForegroundColor Cyan

    # Defender for Office 365 olaylari denetim gunlugunde ayri kayit turleridir (Learn: Management
    # Activity API schema, AuditLogRecordType 28/41/47). Onceden "Operations = AdvancedThreatProtection"
    # araniyordu; boyle bir islem adi yok, sonuc her zaman bos donerdi.
    #   AntiPhish       -> ThreatIntelligence          (e-posta: kimlik avi ve kotu amacli yazilim)
    #   SafeLinks       -> ThreatIntelligenceUrl       (Safe Links tiklama/engelleme)
    #   SafeAttachments -> ThreatIntelligenceAtpContent (SharePoint/OneDrive/Teams dosyalari)
    $recordTypeMap = [ordered]@{ AntiPhish = 'ThreatIntelligence'; SafeLinks = 'ThreatIntelligenceUrl'; SafeAttachments = 'ThreatIntelligenceAtpContent' }
    $urlClickActions = @{ '2' = 'Blockpage'; '3' = 'PendingDetonationPage'; '4' = 'BlockPageOverride'; '5' = 'PendingDetonationPageOverride' }
    $sourceWorkloads = @{ '0' = 'SharePoint Online'; '1' = 'OneDrive for Business'; '2' = 'Microsoft Teams' }
    $auditUnreadable = $false
    $auditRecordCount = 0

    foreach ($protection in @($recordTypeMap.Keys)) {
        if ($ProtectionType -ne 'All' -and $ProtectionType -ne $protection) { continue }
        $recordType = $recordTypeMap[$protection]
        $searchParams = @{ StartDate = $StartDate; EndDate = $EndDate; RecordType = $recordType }
        $src = "Birleşik denetim günlüğü ($recordType)"
        $errorsBefore = @(Get-M365ReadError).Count
        $records = @(Invoke-M365Read -Source $src -ScriptBlock { (Invoke-M365AuditLogSearch -Parameters $searchParams -Source $src).Records } -Default @())
        if (@(Get-M365ReadError).Count -gt $errorsBefore) { $auditUnreadable = $true }
        $auditRecordCount += $records.Count

        foreach ($record in $records) {
            try {
                $auditData = $record.AuditData | ConvertFrom-Json
                $row = [ordered]@{
                    DetectionTime = ConvertFrom-M365ServiceTime $record.CreationDate; ProtectionType = $protection
                    RecipientAddress = $null; SenderAddress = $null; Subject = $null; ThreatType = $null
                    Action = $null; FileName = $null; URL = $null
                    DetectionMethod = Get-M365PropValue $auditData 'DetectionMethod'
                    Verdict = $null; ClientIP = $null
                }
                switch ($protection) {
                    'AntiPhish' {
                        $row.RecipientAddress = (@(Get-M365PropValue $auditData 'Recipients') -join '; ')
                        $p2 = Get-M365PropValue $auditData 'P2Sender'
                        $row.SenderAddress = if ($p2) { $p2 } else { Get-M365PropValue $auditData 'P1Sender' }
                        $row.Subject = Get-M365PropValue $auditData 'Subject'
                        $row.ThreatType = Get-M365PropValue $auditData 'ThreatsAndDetectionTech'
                        $row.Action = Get-M365PropValue $auditData 'Delivery Action'
                        $row.Verdict = Get-M365PropValue $auditData 'Verdict'
                        $row.ClientIP = Get-M365PropValue $auditData 'SenderIp'
                        $mt = Get-M365PropValue $auditData 'MessageTime'
                        if ($mt) { $row.DetectionTime = ConvertFrom-M365ServiceTime $mt }
                    }
                    'SafeLinks' {
                        $row.RecipientAddress = Get-M365PropValue $auditData 'UserId'
                        $row.URL = Get-M365PropValue $auditData 'URL'
                        $act = [string](Get-M365PropValue $auditData 'URLClickAction')
                        $row.Action = if ($urlClickActions.ContainsKey($act)) { $urlClickActions[$act] } else { $act }
                        $row.ClientIP = Get-M365PropValue $auditData 'UserIp'
                        $toc = Get-M365PropValue $auditData 'TimeOfClick'
                        if ($toc) { $row.DetectionTime = ConvertFrom-M365ServiceTime $toc }
                    }
                    'SafeAttachments' {
                        $row.RecipientAddress = Get-M365PropValue $auditData 'LastModifiedBy'
                        $fd = Get-M365PropValue $auditData 'FileData'
                        # FileData alt alanlari semada listelenmiyor; ham icerik gosterilir (alan adi uydurulmaz)
                        $row.FileName = if ($null -ne $fd) { $fd | ConvertTo-Json -Compress -Depth 4 } else { $null }
                        $wl = [string](Get-M365PropValue $auditData 'SourceWorkload')
                        $row.ThreatType = if ($sourceWorkloads.ContainsKey($wl)) { $sourceWorkloads[$wl] } else { $wl }
                    }
                }

                # -RecipientAddress istemci tarafinda: e-posta olaylarinda alicilar, digerlerinde kullanici
                if ($RecipientAddress -and ([string]$row.RecipientAddress) -notlike "*$RecipientAddress*") { continue }

                switch ($protection) {
                    'SafeLinks' { $safeLinksCount++ }
                    'SafeAttachments' { $safeAttachmentsCount++ }
                    'AntiPhish' { $antiPhishCount++ }
                }
                $rows += [PSCustomObject]$row
            }
            catch {
                Write-Warning "Error parsing ATP record: $_"
            }
        }
    }
    $auditRecords = @($rows)

    if ($auditRecords) {
        Write-Host "Found $auditRecordCount Defender audit record(s)." -ForegroundColor Green
        Write-Progress -Activity "Processing ATP Detections" -Completed
    }
    else {
        if ($auditUnreadable) {
            Write-Host "Audit log could not be read; ATP detections are unknown (not 'none')." -ForegroundColor Yellow
        } else {
            Write-Host "No ATP detections found in audit log for the specified date range." -ForegroundColor Yellow
        }
        Write-Host "Generating policy configuration report instead...`n" -ForegroundColor Cyan

        # Create policy configuration report
        $slRulesFailed = $false
        $slRules = @(Invoke-M365Read -Source 'Safe Links kuralları (Get-SafeLinksRule)' -Failed ([ref]$slRulesFailed) -ScriptBlock { Get-SafeLinksRule })
        foreach ($policy in $safeLinksPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $slRules -PolicyProperty 'SafeLinksPolicy' -RulesFailed $slRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "SafeLinks"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'EnableSafeLinksForEmail'
                TrackClicks = Get-M365PropValue $policy 'TrackClicks'
                AllowClickThrough = Get-M365PropValue $policy 'AllowClickThrough'
                ScanUrls = Get-M365PropValue $policy 'ScanUrls'
                EnableForInternalSenders = Get-M365PropValue $policy 'EnableForInternalSenders'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $rows += $obj
        }

        $saRulesFailed = $false
        $saRules = @(Invoke-M365Read -Source 'Safe Attachments kuralları (Get-SafeAttachmentRule)' -Failed ([ref]$saRulesFailed) -ScriptBlock { Get-SafeAttachmentRule })
        foreach ($policy in $safeAttachmentPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $saRules -PolicyProperty 'SafeAttachmentPolicy' -RulesFailed $saRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "SafeAttachments"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'Enable'
                Action = Get-M365PropValue $policy 'Action'
                Redirect = Get-M365PropValue $policy 'Redirect'
                RedirectAddress = Get-M365PropValue $policy 'RedirectAddress'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $rows += $obj
        }

        $apRulesFailed = $false
        $apRules = @(Invoke-M365Read -Source 'Anti-Phish kuralları (Get-AntiPhishRule)' -Failed ([ref]$apRulesFailed) -ScriptBlock { Get-AntiPhishRule })
        foreach ($policy in $antiPhishPolicy) {
            $scope = Get-M365PolicyScope -Policy $policy -Rules $apRules -PolicyProperty 'AntiPhishPolicy' -RulesFailed $apRulesFailed
            $obj = [PSCustomObject]@{
                PolicyType = "AntiPhish"
                PolicyName = Get-M365PropValue $policy 'Name'
                Enabled = Get-M365PropValue $policy 'Enabled'
                EnableMailboxIntelligence = Get-M365PropValue $policy 'EnableMailboxIntelligence'
                EnableSpoofIntelligence = Get-M365PropValue $policy 'EnableSpoofIntelligence'
                PhishThresholdLevel = Get-M365PropValue $policy 'PhishThresholdLevel'
                TargetedUserProtectionAction = Get-M365PropValue $policy 'TargetedUserProtectionAction'
                Priority = $scope.Priority
                AppliedTo = $scope.AppliedTo
                RuleState = $scope.RuleState
            }
            $rows += $obj
        }
    }

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ SafeLinksCount = $safeLinksCount; SafeAttachmentsCount = $safeAttachmentsCount; AntiPhishCount = $antiPhishCount })
}
