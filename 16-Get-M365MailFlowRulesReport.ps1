<#
====================================================================================
Script Name: 16-Get-M365MailFlowRulesReport.ps1
Description: M365 reporting script (pre-release)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (will be validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]

param(
    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,
    
    [Parameter(Mandatory=$false)]
    [string]$RuleName,
    
    [Parameter(Mandatory=$false)]
    [switch]$SecurityRulesOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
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

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Mail Flow Rules Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan

try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: Ensure ExchangeOnlineManagement module is up to date: Update-Module ExchangeOnlineManagement" -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Retrieve transport rules
Write-Host "Retrieving mail flow (transport) rules..." -ForegroundColor Cyan
$results = @()
$enabledCount = 0
$disabledCount = 0

try {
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
        
        $results += $obj
    }
    
    Write-Progress -Activity "Processing Mail Flow Rules" -Completed
}
catch {
    Stop-M365Script -Message "Error retrieving transport rules: $_" -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mail Flow Rules Summary:" -ForegroundColor Green
    Write-Host "  Total Rules: $($results.Count)" -ForegroundColor White
    Write-Host "  Enabled Rules: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled Rules: $disabledCount" -ForegroundColor Yellow
    Write-Host "  Security-Focused Rules: $(@($results | Where-Object { $_.IsSecurityRule -eq $true }).Count)" -ForegroundColor Cyan
    
    # Category breakdown
    Write-Host "`n  Rules by Category:" -ForegroundColor Cyan
    $results | Group-Object Category | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }
    
    $flowCols = @(
        @{ Name='RuleName'; Label='Kural adı' },
        @{ Name='State'; Label='Durum' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='Category'; Label='Kategori' },
        @{ Name='Mode'; Label='Mod' },
        @{ Name='Conditions'; Label='Koşullar' },
        @{ Name='Exceptions'; Label='İstisnalar' },
        @{ Name='Actions'; Label='Eylemler' },
        @{ Name='RuleText'; Label='Kural metni' },
        @{ Name='Comments'; Label='Açıklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenChanged'; Label='Son değişiklik' },
        @{ Name='IsSecurityRule'; Label='Güvenlik kuralı' }
    )
    $flowSummary = @(
        @{ Label='Toplam kural'; Value=$results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Güvenlik odaklı'; Value=@($results | Where-Object { $_.IsSecurityRule -eq $true }).Count; Tone='info' }
    )
    $flowNotes = @('Posta akışı kurallarını düzenli gözden geçirin; gereksiz/devre dışı kuralları temizleyin.',
        'Koşul, istisna ve eylem sütunları yalnızca yaygın ayarları gösterir; kuralın tamamı "Kural metni" sütunundadır. Kategori ve "güvenlik kuralı" bilgisi kural adındaki sözcüklere dayanır.')

    $null = Export-M365Report -Data $results `
        -Title 'Microsoft 365 Posta Akışı Kuralları Raporu' `
        -Subtitle 'Transport (mail flow) kuralları ve yapılandırma özeti' `
        -BaseName 'M365_Posta_Akisi_Kurallari' `
        -Columns $flowCols -Summary $flowSummary -Notes $flowNotes `
        -BadgeRules @{ State = @{ 'Enabled' = 'ok'; 'Disabled' = 'warn' }; IsSecurityRule = @{ 'True' = 'info'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mail flow rules found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
