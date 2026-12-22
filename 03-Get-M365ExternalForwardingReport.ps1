<#
====================================================================================
Script Name: 3-Get-M365ExternalForwardingReport.ps1
Description: Identifies mailboxes with external email forwarding configured
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Detects external SMTP forwarding on mailboxes
• Identifies inbox rules forwarding to external domains
• Shows both automatic and manual forwarding configurations
• Highlights potential data exfiltration risks
• Supports filtering by mailbox type (User, Shared, Room)
• Generates security-focused recommendations
• Exports detailed CSV reports with forwarding destinations
• MFA-compatible Exchange Online authentication with -UseRPSSession
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• ExchangeOnlineManagement module
• Exchange Administrator role

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Filter by mailbox type")]
    [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")]
    [string]$MailboxType = "All",
    
    [Parameter(Mandatory=$false, HelpMessage="Specific user principal name")]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false, HelpMessage="Check inbox rules only")]
    [switch]$InboxRulesOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Check automatic forwarding only")]
    [switch]$AutoForwardOnly,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect,

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca iç (aynı alan adı) yönlendirmeleri göster")]
    [switch]$InternalOnly,

    [Parameter(Mandatory=$false, HelpMessage="Yalnızca harici (farklı alan adı) yönlendirmeleri göster")]
    [switch]$ExternalOnly
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Initialize script variables
$script:Results = @()
$script:ForwardingCount = 0
$script:RuleCount = 0

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 External Email Forwarding Report" -ForegroundColor Green
Write-Host "Pre-release (v0.x) - see README: Bilinen sorunlar" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation
Write-Host "Validating required module..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host ""

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# --- Ic / harici siniflandirma yardimcilari ------------------------------------
# Eski surum "-notlike *$domain" kullaniyordu: 'x@kotucontoso.com' adresi 'contoso.com'
# ile bittigi icin IC sayiliyordu (taklit alan adi ile tespit atlatilabiliyordu).
# Artik alan adi '@' isaretinden sonraki kisimla TAM eslesmeyle ve kiracinin kabul
# edilen alan adlarina (Get-AcceptedDomain) gore karsilastirilir.
$script:AcceptedDomains = @()
try {
    $script:AcceptedDomains = @(Get-AcceptedDomain -ErrorAction Stop |
        ForEach-Object { ([string]$_.DomainName).Trim().ToLowerInvariant() } |
        Where-Object { $_ })
    Write-Host "Accepted domains: $($script:AcceptedDomains -join ', ')" -ForegroundColor Gray
}
catch {
    # Okunamazsa yalnizca her kutunun kendi alan adi "ic" sayilir: diger kurum alan adlari Harici gorunebilir.
    Add-M365ReadError -Source 'Kabul edilen alan adları (Get-AcceptedDomain); kurumun diğer alan adları Harici görünebilir' -Message $_.Exception.Message
}
$script:RecipientCache = @{}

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
    if ($script:AcceptedDomains.Count -gt 0) {
        if ($script:AcceptedDomains -contains $d) { return 'Internal' } else { return 'External' }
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
    if ($script:RecipientCache.ContainsKey($Identity)) { return $script:RecipientCache[$Identity] }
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
    $script:RecipientCache[$Identity] = $addr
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

try {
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
    $script:RuleReadErrors = 0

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
                $script:ForwardingCount++
            }

            if ($mailbox.ForwardingSmtpAddress) {
                $forwardingSMTP = ([string]$mailbox.ForwardingSmtpAddress) -replace '^(?i)smtp:', ''
                $script:ForwardingCount++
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
                        $script:RuleCount++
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
                $script:RuleReadErrors++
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

            $script:Results += $obj
        }
    }
    Write-Progress -Activity "Checking Mailbox Forwarding" -Completed
    
    Write-Host "`nForwarding check completed successfully." -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving mailboxes or rules: $($_.Exception.Message)" -ForegroundColor Red
    Write-Progress -Activity "Checking Mailbox Forwarding" -Completed
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { Write-Verbose "yoksayilan hata (en iyi caba): $($_.Exception.Message)" }
    Stop-M365Script -Message "Error retrieving mailboxes or rules: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "External Forwarding Detection Summary:" -ForegroundColor Green
    Write-Host "  Mailboxes with External Forwarding: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Automatic SMTP Forwarding: $(@($script:Results | Where-Object { $_.ForwardingSmtpAddress }).Count)" -ForegroundColor Yellow
    Write-Host "  Inbox Rules with External Forwarding: $(@($script:Results | Where-Object { $_.InboxRuleCount -gt 0 }).Count)" -ForegroundColor Yellow
    Write-Host "  High Risk Configurations: $(@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count)" -ForegroundColor Red
    
    $fwdCols = @(
        @{ Name='DisplayName'; Label='Ad Soyad' },
        @{ Name='PrimarySmtpAddress'; Label='Birincil adres' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' },
        @{ Name='ForwardingAddress'; Label='Yönlendirme adresi' },
        @{ Name='ForwardingSmtpAddress'; Label='SMTP yönlendirme' },
        @{ Name='DeliverToMailboxAndForward'; Label='Kopyayı da tut' },
        @{ Name='InboxRuleCount'; Label='Gelen kuralı sayısı' },
        @{ Name='InboxRuleNames'; Label='Kural adları' },
        @{ Name='InboxRuleForwardTo'; Label='Kuralların yönlendirdiği' },
        @{ Name='ActiveRulesOnly'; Label='Etkin kural' },
        @{ Name='ForwardingKind'; Label='Yönlendirme türü' },
        @{ Name='InboxRuleStatus'; Label='Kural okuma durumu' },
        @{ Name='RiskLevel'; Label='Risk' }
    )
    $fwdSummary = @(
        @{ Label='Listelenen kutu'; Value=$script:Results.Count },
        @{ Label='Harici yönlendirme'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count; Tone=$(if (@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='İç yönlendirme (bilgi)'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'Internal' }).Count; Tone='info' },
        @{ Label='Harici yönlendiren kural'; Value=@($script:Results | Where-Object { $_.InboxRuleCount -gt 0 }).Count; Tone='warn' },
        @{ Label='Kuralı okunamayan kutu'; Value=$script:RuleReadErrors; Tone=$(if ($script:RuleReadErrors -gt 0) { 'warn' } else { 'ok' }) }
    )
    $domainNote = if ($script:AcceptedDomains.Count -gt 0) { "İç alan adları (kabul edilen alan adları): $($script:AcceptedDomains -join ', '). Bunların dışındaki her alan adı harici sayılır; alan adı tam eşleşmeyle karşılaştırılır." } else { 'Kabul edilen alan adları okunamadı; yalnızca posta kutusunun kendi alan adı iç sayıldı.' }
    $fwdNotes = @(
        'Harici yönlendirmeleri veri sızıntısı riski açısından gözden geçirin.',
        $domainNote,
        'Aynı kuruluşa yapılan iç yönlendirmeler (şef/müdür akışı gibi) normal iş akışı olabilir; bilgi amaçlı gösterilir.'
    )
    if ($script:RuleReadErrors -gt 0) {
        $fwdNotes += "$($script:RuleReadErrors) posta kutusunun gelen kutusu kuralları okunamadı (Risk = Unknown). Bu kutular için sonuç eksiktir; 'yönlendirme yok' anlamına gelmez."
    }

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Harici Yönlendirme Raporu' `
        -Subtitle 'Posta kutularında harici e-posta yönlendirmeleri' `
        -BaseName 'M365_Harici_Yonlendirme' `
        -Columns $fwdCols -Summary $fwdSummary -Notes $fwdNotes `
        -BadgeRules @{ RiskLevel = @{ 'High' = 'bad'; 'Internal' = 'info'; 'Unknown' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo external forwarding configurations detected." -ForegroundColor Green
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
