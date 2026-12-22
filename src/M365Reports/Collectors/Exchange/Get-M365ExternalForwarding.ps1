function Get-M365ExternalForwarding {
    <#
    .SYNOPSIS
        Posta kutularindaki harici ve ic yonlendirmeleri toplar (kutu ayari ve gelen kutusu kurallari).
    .DESCRIPTION
        Acik bir Exchange Online oturumu gerekir: Connect-M365ExchangeOnline
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: RuleReadErrors, AcceptedDomains.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")][string]$MailboxType = "All",
        [string]$UserPrincipalName,
        [switch]$InboxRulesOnly,
        [switch]$AutoForwardOnly,
        [switch]$InternalOnly,
        [switch]$ExternalOnly
    )
    if ($UserPrincipalName) {
        $UserPrincipalName = $UserPrincipalName.Trim()
        if (-not (Test-M365UserPrincipalName $UserPrincipalName)) { throw "Gecersiz UserPrincipalName: '$UserPrincipalName'." }
    }
    Clear-M365ReadError
    $rows = @()
    $forwardingCount = 0
    $ruleCount = 0

    # --- Ic / harici siniflandirma yardimcilari ------------------------------------
    # Eski surum "-notlike *$domain" kullaniyordu: 'x@kotucontoso.com' adresi 'contoso.com'
    # ile bittigi icin IC sayiliyordu (taklit alan adi ile tespit atlatilabiliyordu).
    # Artik alan adi '@' isaretinden sonraki kisimla TAM eslesmeyle ve kiracinin kabul
    # edilen alan adlarina (Get-AcceptedDomain) gore karsilastirilir.
    $acceptedDomains = @()
    try {
        $acceptedDomains = @(Get-AcceptedDomain -ErrorAction Stop |
            ForEach-Object { ([string]$_.DomainName).Trim().ToLowerInvariant() } |
            Where-Object { $_ })
        Write-Host "Accepted domains: $($acceptedDomains -join ', ')" -ForegroundColor Gray
    }
    catch {
        # Okunamazsa yalnizca her kutunun kendi alan adi "ic" sayilir: diger kurum alan adlari Harici gorunebilir.
        Add-M365ReadError -Source 'Kabul edilen alan adları (Get-AcceptedDomain); kurumun diğer alan adları Harici görünebilir' -Message $_.Exception.Message
    }
    $recipientCache = @{}

    function Get-FwdAddressDomain {
        param([string]$Address)
        $a = ([string]$Address).Trim() -replace '^(?i)smtp:', ''
        $at = $a.LastIndexOf('@')
        if ($at -lt 0 -or $at -eq ($a.Length - 1)) { return '' }
        return $a.Substring($at + 1).Trim().TrimEnd('>').ToLowerInvariant()
    }

    function Get-FwdTargetKind {
        # Donus: 'Self' | 'Internal' | 'External' | 'Unknown'
        param([string]$Address, [string]$MailboxAddress)
        $a = ([string]$Address).Trim() -replace '^(?i)smtp:', ''
        if (-not $a) { return 'Unknown' }
        if ($MailboxAddress -and ($a -ieq $MailboxAddress)) { return 'Self' }
        $d = Get-FwdAddressDomain $a
        if (-not $d) { return 'Unknown' }
        if ($acceptedDomains.Count -gt 0) {
            if ($acceptedDomains -contains $d) { return 'Internal' } else { return 'External' }
        }
        if ($d -eq (Get-FwdAddressDomain $MailboxAddress)) { return 'Internal' }
        return 'External'
    }

    function Resolve-FwdRecipientAddress {
        # Bir alici kimligini (ad, DN, legacyExchangeDN) SMTP adresine cozer.
        # Posta kisisi (MailContact) / MailUser icin DIS adres (ExternalEmailAddress) kullanilir:
        # dahili bir kisi nesnesi uzerinden disariya yonlendirme de harici sayilmalidir.
        param([string]$Identity)
        if (-not $Identity) { return $null }
        if ($recipientCache.ContainsKey($Identity)) { return $recipientCache[$Identity] }
        $addr = $null
        try {
            $r = Get-Recipient -Identity $Identity -ErrorAction Stop | Select-Object -First 1
            $ext = [string](Get-M365PropValue $r 'ExternalEmailAddress')
            if ($ext) { $addr = $ext -replace '^(?i)smtp:', '' }
            else { $addr = [string](Get-M365PropValue $r 'PrimarySmtpAddress') }
        }
        catch {
            Write-Warning "Could not resolve forwarding recipient '$Identity': $($_.Exception.Message)"
        }
        $recipientCache[$Identity] = $addr
        return $addr
    }

    function Resolve-FwdRuleRecipient {
        # Get-InboxRule alici bicimleri: '"Ad" [SMTP:x@y]', '[EX:/o=...]' veya duz adres.
        param([string]$Recipient)
        $text = ([string]$Recipient).Trim()
        if ($text -match '\[SMTP:([^\]]+)\]') { return $Matches[1].Trim() }
        if ($text -match '\[EX:([^\]]+)\]') { return (Resolve-FwdRecipientAddress $Matches[1].Trim()) }
        if ($text -match '[^\s<"]+@[^\s>"]+') { return $Matches[0] }
        return (Resolve-FwdRecipientAddress ($text.Trim('"', ' ')))
    }

    # Retrieve mailboxes
    Write-Host "Retrieving mailbox information..." -ForegroundColor Cyan

    $mailboxFilter = $null

    if ($UserPrincipalName) {
        $mailboxFilter = "PrimarySmtpAddress -eq $(ConvertTo-M365OPathLiteral $UserPrincipalName)"
    }
    elseif ($MailboxType -ne "All") {
        $mailboxFilter = "RecipientTypeDetails -eq $(ConvertTo-M365OPathLiteral $MailboxType)"
    }

    if ($mailboxFilter) {
        $mailboxes = Get-Mailbox -Filter $mailboxFilter -ResultSize Unlimited -ErrorAction Stop
    }
    else {
        $mailboxes = Get-Mailbox -ResultSize Unlimited -ErrorAction Stop
    }

    Write-Host "Retrieved $(@($mailboxes).Count) mailbox(es)." -ForegroundColor Green
    Write-Host "Checking forwarding configurations...`n" -ForegroundColor Cyan

    $progressCounter = 0
    $ruleReadErrors = 0

    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Checking Mailbox Forwarding" `
            -Status "Mailbox $progressCounter of $(@($mailboxes).Count): $($mailbox.PrimarySmtpAddress)" `
            -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)

        $mbxAddress = [string]$mailbox.PrimarySmtpAddress
        $forwardingAddress = $null
        $forwardingAddressResolved = $null
        $forwardingSMTP = $null
        $deliverToMailbox = $null
        $externalRules = @()
        $hasInternalRule = $false
        $ruleReadError = $null

        # Check automatic forwarding
        if (-not $InboxRulesOnly) {
            if ($mailbox.ForwardingAddress) {
                $forwardingAddress = [string]$mailbox.ForwardingAddress
                # ForwardingAddress bir alici kimligidir (SMTP degil); gercek hedef cozulur.
                $forwardingAddressResolved = Resolve-FwdRecipientAddress $forwardingAddress
                $forwardingCount++
            }

            if ($mailbox.ForwardingSmtpAddress) {
                $forwardingSMTP = ([string]$mailbox.ForwardingSmtpAddress) -replace '^(?i)smtp:', ''
                $forwardingCount++
            }

            $deliverToMailbox = $mailbox.DeliverToMailboxAndForward
        }

        # Check inbox rules for external forwarding
        if (-not $AutoForwardOnly) {
            try {
                # Hata yutulmaz: okunamayan kural "yonlendirme yok" olarak raporlanmamali.
                $inboxRules = @(Get-InboxRule -Mailbox $mbxAddress -ErrorAction Stop)

                foreach ($rule in $inboxRules) {
                    $forwardTo = @()
                    $ruleRecipients = @(@($rule.ForwardTo) + @($rule.ForwardAsAttachmentTo) + @($rule.RedirectTo) | Where-Object { $_ })
                    foreach ($recipient in $ruleRecipients) {
                        $recipientAddress = Resolve-FwdRuleRecipient ([string]$recipient)
                        $kind = if ($recipientAddress) { Get-FwdTargetKind $recipientAddress $mbxAddress } else { 'Unknown' }
                        switch ($kind) {
                            'External' { $forwardTo += $recipientAddress }
                            'Unknown'  { $forwardTo += "$recipient (çözülemedi)" }
                            default    { $hasInternalRule = $true }
                        }
                    }

                    if ($forwardTo.Count -gt 0) {
                        $ruleCount++
                        $externalRules += [PSCustomObject]@{
                            RuleName = $rule.Name
                            Enabled = $rule.Enabled
                            ForwardTo = ($forwardTo -join "; ")
                        }
                    }
                }
            }
            catch {
                $ruleReadError = $_.Exception.Message
                $ruleReadErrors++
                Write-Warning "Could not retrieve inbox rules for $($mbxAddress): $ruleReadError"
            }
        }

        # Yonlendirme turu siniflandirmasi (ic / harici / kendine)
        $autoSelf = $false
        $autoInternal = $false
        $autoExternal = $false
        $autoTargets = @()
        if ($forwardingAddress) {
            # Cozulemeyen kimlik guvenli tarafta kalmak icin harici kabul edilir.
            if ($forwardingAddressResolved) { $autoTargets += $forwardingAddressResolved } else { $autoExternal = $true }
        }
        if ($forwardingSMTP) { $autoTargets += $forwardingSMTP }
        foreach ($t in $autoTargets) {
            switch (Get-FwdTargetKind $t $mbxAddress) {
                'Self'     { $autoSelf = $true }
                'Internal' { $autoInternal = $true }
                default    { $autoExternal = $true }
            }
        }
        $autoKind = if ($autoExternal) { 'Harici' } elseif ($autoInternal) { 'İç' } elseif ($autoSelf) { 'Kendine' } else { '' }

        $kindParts = @()
        if ($autoKind) { $kindParts += "Otomatik: $autoKind" }
        if ($hasInternalRule) { $kindParts += 'Kural: İç' }
        if ($externalRules.Count -gt 0) { $kindParts += 'Kural: Harici' }
        if ($ruleReadError) { $kindParts += 'Kurallar okunamadı' }
        $forwardingKind = ($kindParts -join ' + ')

        $hasExternal = $autoExternal -or ($externalRules.Count -gt 0)

        # Kurallari okunamayan kutu her iki filtrede de gosterilir (durumu bilinmiyor).
        if ($ExternalOnly -and -not $hasExternal -and -not $ruleReadError) { continue }
        if ($InternalOnly -and $hasExternal) { continue }

        # Create result object if forwarding detected (or rules could not be read)
        if ($forwardingAddress -or $forwardingSMTP -or $externalRules.Count -gt 0 -or $hasInternalRule -or $ruleReadError) {
            $activeRules = @($externalRules | Where-Object { $_.Enabled -eq $true }).Count
            $riskLevel = if ($hasExternal) { "High" } elseif ($ruleReadError) { "Unknown" } else { "Internal" }

            $obj = [PSCustomObject]@{
                DisplayName = $mailbox.DisplayName
                PrimarySmtpAddress = $mbxAddress
                MailboxType = $mailbox.RecipientTypeDetails
                ForwardingAddress = if ($forwardingAddress) { if ($forwardingAddressResolved) { "$forwardingAddress ($forwardingAddressResolved)" } else { "$forwardingAddress (çözülemedi)" } } else { "" }
                ForwardingSmtpAddress = if ($forwardingSMTP) { $forwardingSMTP } else { "" }
                DeliverToMailboxAndForward = $deliverToMailbox
                InboxRuleCount = $externalRules.Count
                InboxRuleNames = if ($externalRules.Count -gt 0) { (($externalRules | ForEach-Object { $_.RuleName }) -join "; ") } else { "" }
                InboxRuleForwardTo = if ($externalRules.Count -gt 0) { (($externalRules | ForEach-Object { $_.ForwardTo }) -join "; ") } else { "" }
                ActiveRulesOnly = $activeRules
                ForwardingKind = $forwardingKind
                InboxRuleStatus = if ($AutoForwardOnly) { 'Kontrol edilmedi' } elseif ($ruleReadError) { "Okunamadı: $ruleReadError" } else { 'Okundu' }
                RiskLevel = $riskLevel
                ReportDate = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            }

            $rows += $obj
        }
    }
    Write-Progress -Activity "Checking Mailbox Forwarding" -Completed

    Write-Host "`nForwarding check completed successfully." -ForegroundColor Green

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ RuleReadErrors = $ruleReadErrors; AcceptedDomains = $acceptedDomains })
}
