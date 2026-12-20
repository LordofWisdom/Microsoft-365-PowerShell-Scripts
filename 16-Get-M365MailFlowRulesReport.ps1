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
        
        # Parse conditions
        $conditions = @()
        if ($rule.From) { $conditions += "From: $($rule.From -join ', ')" }
        if ($rule.FromMemberOf) { $conditions += "From Member Of: $($rule.FromMemberOf -join ', ')" }
        if ($rule.SentTo) { $conditions += "Sent To: $($rule.SentTo -join ', ')" }
        if ($rule.SentToMemberOf) { $conditions += "Sent To Member Of: $($rule.SentToMemberOf -join ', ')" }
        if ($rule.SubjectContainsWords) { $conditions += "Subject Contains: $($rule.SubjectContainsWords -join ', ')" }
        if ($rule.SubjectOrBodyContainsWords) { $conditions += "Subject/Body Contains: $($rule.SubjectOrBodyContainsWords -join ', ')" }
        if ($rule.AttachmentExtensionMatchesWords) { $conditions += "Attachment Ext: $($rule.AttachmentExtensionMatchesWords -join ', ')" }
        if ($rule.FromScope) { $conditions += "From Scope: $($rule.FromScope)" }
        if ($rule.SentToScope) { $conditions += "Sent To Scope: $($rule.SentToScope)" }
        
        $conditionsStr = if ($conditions.Count -gt 0) { $conditions -join "; " } else { "None" }
        
        # Parse exceptions
        $exceptions = @()
        if ($rule.ExceptIfFrom) { $exceptions += "Except From: $($rule.ExceptIfFrom -join ', ')" }
        if ($rule.ExceptIfSentTo) { $exceptions += "Except Sent To: $($rule.ExceptIfSentTo -join ', ')" }
        
        $exceptionsStr = if ($exceptions.Count -gt 0) { $exceptions -join "; " } else { "None" }
        
        # Parse actions
        $actions = @()
        if ($rule.RejectMessageReasonText) { $actions += "Reject: $($rule.RejectMessageReasonText)" }
        if ($rule.DeleteMessage) { $actions += "Delete Message" }
        if ($rule.Quarantine) { $actions += "Quarantine" }
        if ($rule.RedirectMessageTo) { $actions += "Redirect To: $($rule.RedirectMessageTo -join ', ')" }
        if ($rule.BlindCopyTo) { $actions += "BCC: $($rule.BlindCopyTo -join ', ')" }
        if ($rule.ModifySubject) { $actions += "Modify Subject: $($rule.ModifySubject)" }
        if ($rule.PrependSubject) { $actions += "Prepend Subject: $($rule.PrependSubject)" }
        if ($rule.SetSCL) { $actions += "Set SCL: $($rule.SetSCL)" }
        if ($rule.ApplyClassification) { $actions += "Apply Classification: $($rule.ApplyClassification)" }
        if ($rule.ApplyHtmlDisclaimerText) { $actions += "Add Disclaimer" }
        if ($rule.SetHeaderName) { $actions += "Set Header: $($rule.SetHeaderName) = $($rule.SetHeaderValue)" }
        
        $actionsStr = if ($actions.Count -gt 0) { $actions -join "; " } else { "None" }
        
        $obj = [PSCustomObject]@{
            RuleName = $rule.Name
            State = $rule.State
            Priority = $rule.Priority
            Category = $category
            Mode = $rule.Mode
            Conditions = $conditionsStr
            Exceptions = $exceptionsStr
            Actions = $actionsStr
            Comments = $rule.Comments
            CreatedBy = $rule.CreatedBy
            WhenChanged = $rule.WhenChanged
            RuleVersion = $rule.RuleVersion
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
    $flowNotes = @('Posta akışı kurallarını düzenli gözden geçirin; gereksiz/devre dışı kuralları temizleyin.')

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
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
