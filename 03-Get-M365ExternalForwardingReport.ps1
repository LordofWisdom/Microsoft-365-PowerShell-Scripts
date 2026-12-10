<#
====================================================================================
Script Name: 3-Get-M365ExternalForwardingReport.ps1
Description: Identifies mailboxes with external email forwarding configured
Version: 2.0 - Production Ready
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

# Initialize script variables
$script:Results = @()
$script:ForwardingCount = 0
$script:RuleCount = 0

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 External Email Forwarding Report" -ForegroundColor Green
Write-Host "Version 2.0 - Production Ready" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation
Write-Host "Validating required module..." -ForegroundColor Cyan
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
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
    exit 1
}

# Retrieve mailboxes
Write-Host "Retrieving mailbox information..." -ForegroundColor Cyan

try {
    $mailboxFilter = $null
    
    if ($UserPrincipalName) {
        $mailboxFilter = "PrimarySmtpAddress -eq '$UserPrincipalName'"
    }
    elseif ($MailboxType -ne "All") {
        $mailboxFilter = "RecipientTypeDetails -eq '$MailboxType'"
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
    
    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Checking Mailbox Forwarding" `
            -Status "Mailbox $progressCounter of $(@($mailboxes).Count): $($mailbox.PrimarySmtpAddress)" `
            -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)
        
        $forwardingAddress = $null
        $forwardingSMTP = $null
        $deliverToMailbox = $null
        $externalRules = @()
        $hasInternalRule = $false
        
        # Check automatic forwarding
        if (-not $InboxRulesOnly) {
            if ($mailbox.ForwardingAddress) {
                $forwardingAddress = $mailbox.ForwardingAddress
                $script:ForwardingCount++
            }
            
            if ($mailbox.ForwardingSmtpAddress) {
                $forwardingSMTP = $mailbox.ForwardingSmtpAddress -replace "smtp:", ""
                $script:ForwardingCount++
            }
            
            $deliverToMailbox = $mailbox.DeliverToMailboxAndForward
        }
        
        # Check inbox rules for external forwarding
        if (-not $AutoForwardOnly) {
            try {
                $inboxRules = Get-InboxRule -Mailbox $mailbox.PrimarySmtpAddress -ErrorAction SilentlyContinue
                
                foreach ($rule in $inboxRules) {
                    $isExternal = $false
                    $forwardTo = @()
                    $domain = $mailbox.PrimarySmtpAddress.Split('@')[1]
                    
                    # Check ForwardTo
                    if ($rule.ForwardTo) {
                        foreach ($recipient in $rule.ForwardTo) {
                            $recipientAddress = $recipient -replace ".*\[SMTP:", "" -replace "\].*", ""
                            if ($recipientAddress -and ($recipientAddress -notlike "*$domain")) {
                                $isExternal = $true
                                $forwardTo += $recipientAddress
                            }
                            elseif ($recipientAddress) {
                                $hasInternalRule = $true
                            }
                        }
                    }
                    
                    # Check ForwardAsAttachmentTo
                    if ($rule.ForwardAsAttachmentTo) {
                        foreach ($recipient in $rule.ForwardAsAttachmentTo) {
                            $recipientAddress = $recipient -replace ".*\[SMTP:", "" -replace "\].*", ""
                            if ($recipientAddress -and ($recipientAddress -notlike "*$domain")) {
                                $isExternal = $true
                                $forwardTo += $recipientAddress
                            }
                            elseif ($recipientAddress) {
                                $hasInternalRule = $true
                            }
                        }
                    }
                    
                    # Check RedirectTo
                    if ($rule.RedirectTo) {
                        foreach ($recipient in $rule.RedirectTo) {
                            $recipientAddress = $recipient -replace ".*\[SMTP:", "" -replace "\].*", ""
                            if ($recipientAddress -and ($recipientAddress -notlike "*$domain")) {
                                $isExternal = $true
                                $forwardTo += $recipientAddress
                            }
                            elseif ($recipientAddress) {
                                $hasInternalRule = $true
                            }
                        }
                    }
                    
                    if ($isExternal) {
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
                Write-Warning "Could not retrieve inbox rules for $($mailbox.PrimarySmtpAddress): $($_.Exception.Message)"
            }
        }
        
        # Yonlendirme turu siniflandirmasi (ic / harici / kendine)
        $domain = ''
        if ($mailbox.PrimarySmtpAddress -match '@(.+)$') { $domain = $matches[1] }
        $autoSelf = $false
        $autoInternal = $false
        $autoExternal = $false
        $autoTargets = @()
        if ($forwardingAddress) { $autoTargets += [string]$forwardingAddress }
        if ($forwardingSMTP) { $autoTargets += [string]$forwardingSMTP }
        foreach ($t in $autoTargets) {
            $addr = ([string]$t) -replace '^\s*smtp:', ''
            if (-not $addr) { continue }
            if ($mailbox.PrimarySmtpAddress -and ($addr -ieq [string]$mailbox.PrimarySmtpAddress)) {
                $autoSelf = $true
            }
            elseif ($addr -match '@(.+)$' -and $domain -and ($matches[1] -ieq $domain)) {
                $autoInternal = $true
            }
            else {
                $autoExternal = $true
            }
        }
        $autoKind = if ($autoExternal) { 'Harici' } elseif ($autoInternal) { 'İç' } elseif ($autoSelf) { 'Kendine' } else { '' }

        $kindParts = @()
        if ($autoKind) { $kindParts += "Otomatik: $autoKind" }
        if ($hasInternalRule) { $kindParts += 'Kural: İç' }
        if ($externalRules.Count -gt 0) { $kindParts += 'Kural: Harici' }
        $forwardingKind = ($kindParts -join ' + ')

        $hasExternal = $autoExternal -or ($externalRules.Count -gt 0)

        if ($ExternalOnly -and -not $hasExternal) { continue }
        if ($InternalOnly -and $hasExternal) { continue }

        # Create result object if forwarding detected
        if ($forwardingAddress -or $forwardingSMTP -or $externalRules.Count -gt 0 -or $hasInternalRule) {
            $activeRules = @($externalRules | Where-Object { $_.Enabled -eq $true }).Count
            $riskLevel = if ($hasExternal) { "High" } else { "Internal" }
            
            $obj = [PSCustomObject]@{
                DisplayName = $mailbox.DisplayName
                PrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                MailboxType = $mailbox.RecipientTypeDetails
                ForwardingAddress = if ($forwardingAddress) { $forwardingAddress } else { "" }
                ForwardingSmtpAddress = if ($forwardingSMTP) { $forwardingSMTP } else { "" }
                DeliverToMailboxAndForward = $deliverToMailbox
                InboxRuleCount = $externalRules.Count
                InboxRuleNames = if ($externalRules.Count -gt 0) { (($externalRules | ForEach-Object { $_.RuleName }) -join "; ") } else { "" }
                InboxRuleForwardTo = if ($externalRules.Count -gt 0) { (($externalRules | ForEach-Object { $_.ForwardTo }) -join "; ") } else { "" }
                ActiveRulesOnly = $activeRules
                ForwardingKind = $forwardingKind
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
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
    exit 1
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
        @{ Name='RiskLevel'; Label='Risk' }
    )
    $fwdSummary = @(
        @{ Label='Yönlendirmeli kutu'; Value=$script:Results.Count },
        @{ Label='Harici yönlendirme'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count; Tone=$(if (@($script:Results | Where-Object { $_.RiskLevel -eq 'High' }).Count -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='İç yönlendirme (bilgi)'; Value=@($script:Results | Where-Object { $_.RiskLevel -eq 'Internal' }).Count; Tone='info' },
        @{ Label='Harici yönlendiren kural'; Value=@($script:Results | Where-Object { $_.InboxRuleCount -gt 0 }).Count; Tone='warn' }
    )
    $fwdNotes = @(
        'Harici (farklı alan adı) yönlendirmeleri veri sızıntısı riski açısından gözden geçirin.',
        'Aynı alan adına yapılan iç yönlendirmeler (şef/müdür akışı gibi) normal iş akışı olabilir; bilgi amaçlı gösterilir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Harici Yönlendirme Raporu' `
        -Subtitle 'Posta kutularında harici e-posta yönlendirmeleri' `
        -BaseName 'M365_Harici_Yonlendirme' `
        -Columns $fwdCols -Summary $fwdSummary -Notes $fwdNotes `
        -BadgeRules @{ RiskLevel = @{ 'High' = 'bad'; 'Internal' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "`nNo external forwarding configurations detected." -ForegroundColor Green
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect

Write-Host "`nScript completed successfully.`n" -ForegroundColor Green
exit 0
