<#
====================================================================================
Script Name: 61-Get-EOPAdvancedConfigReport.ps1
Description: Exchange Online Protection (EOP) policy configuration report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Appropriate M365 administrator permissions
• Required modules (validated at runtime)

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Exchange oturumunu kapat")]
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

Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
Write-Host "EOP Advanced Configuration Report" -ForegroundColor Green
Write-Host "==================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

function New-M365EopRow {
    param([string]$PolicyType, $Policy, [string[]]$Properties, $Scope)
    $settings = @()
    foreach ($prop in $Properties) {
        $value = Get-M365PropValue $Policy $prop
        if ($null -eq $value -or "$value" -eq '') { continue }
        if ($value -is [array]) { $value = ($value -join ', ') }
        $settings += "$prop=$value"
    }

    # Safe Links ilkesinde "IsEnabled" yok; e-posta korumasi EnableSafeLinksForEmail (Learn, Set-SafeLinksPolicy).
    $isEnabled = Get-M365PropValue $Policy 'EnableSafeLinksForEmail'
    if ($null -eq $isEnabled) { $isEnabled = Get-M365PropValue $Policy 'Enabled' }
    if ($null -eq $isEnabled) { $isEnabled = Get-M365PropValue $Policy 'Enable' }

    [PSCustomObject]@{
        PolicyType = $PolicyType
        Name = Get-M365PropValue $Policy 'Name'
        IsDefault = Get-M365PropValue $Policy 'IsDefault'
        Enabled = $isEnabled
        Priority = if ($Scope) { $Scope.Priority } else { $null }
        AppliedTo = if ($Scope) { $Scope.AppliedTo } else { $null }
        RuleState = if ($Scope) { $Scope.RuleState } else { $null }
        KeySettings = if ($settings.Count -gt 0) { $settings -join '; ' } else { '' }
        Identity = Get-M365PropValue $Policy 'Identity'
    }
}

$script:Results = @()

try {
    Write-Host "Retrieving EOP policies..." -ForegroundColor Cyan

    $contentPolicies = @(Invoke-M365Read -Source 'İstenmeyen posta (gelen) ilkeleri' -ScriptBlock { Get-HostedContentFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'İstenmeyen posta (gelen) kuralları (Get-HostedContentFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-HostedContentFilterRule })
    foreach ($p in $contentPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'HostedContentFilterPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'İçerik filtresi (spam)' -Policy $p -Scope $scope -Properties @('SpamAction', 'HighConfidenceSpamAction', 'PhishSpamAction', 'HighConfidencePhishAction', 'BulkSpamAction', 'BulkThreshold', 'QuarantineRetentionPeriod')
    }

    $outboundPolicies = @(Invoke-M365Read -Source 'İstenmeyen posta (giden) ilkeleri' -ScriptBlock { Get-HostedOutboundSpamFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'İstenmeyen posta (giden) kuralları (Get-HostedOutboundSpamFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-HostedOutboundSpamFilterRule })
    foreach ($p in $outboundPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'HostedOutboundSpamFilterPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'Giden spam filtresi' -Policy $p -Scope $scope -Properties @('RecipientLimitExternalPerHour', 'RecipientLimitInternalPerHour', 'ActionWhenThresholdReached', 'AutoForwardingMode')
    }

    $malwarePolicies = @(Invoke-M365Read -Source 'Kötü amaçlı yazılım ilkeleri' -ScriptBlock { Get-MalwareFilterPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Kötü amaçlı yazılım kuralları (Get-MalwareFilterRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-MalwareFilterRule })
    foreach ($p in $malwarePolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'MalwareFilterPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'Kötü amaçlı yazılım filtresi' -Policy $p -Scope $scope -Properties @('EnableFileFilter', 'FileTypeAction', 'FileTypes', 'ZapEnabled')
    }

    $safeLinksPolicies = @(Invoke-M365Read -Source 'Safe Links ilkeleri' -ScriptBlock { Get-SafeLinksPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Safe Links kuralları (Get-SafeLinksRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-SafeLinksRule })
    foreach ($p in $safeLinksPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'SafeLinksPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'Güvenli Bağlantılar' -Policy $p -Scope $scope -Properties @('EnableSafeLinksForTeams', 'EnableSafeLinksForOffice', 'TrackClicks', 'AllowClickThrough', 'ScanUrls', 'EnableForInternalSenders')
    }

    $safeAttachPolicies = @(Invoke-M365Read -Source 'Safe Attachments ilkeleri' -ScriptBlock { Get-SafeAttachmentPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Safe Attachments kuralları (Get-SafeAttachmentRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-SafeAttachmentRule })
    foreach ($p in $safeAttachPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'SafeAttachmentPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'Güvenli Ekler' -Policy $p -Scope $scope -Properties @('Action', 'Redirect', 'RedirectAddress')
    }

    $antiPhishPolicies = @(Invoke-M365Read -Source 'Anti-Phish ilkeleri' -ScriptBlock { Get-AntiPhishPolicy })
    $rulesFailed = $false
    $rules = @(Invoke-M365Read -Source 'Anti-Phish kuralları (Get-AntiPhishRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-AntiPhishRule })
    foreach ($p in $antiPhishPolicies) {
        $scope = Get-M365PolicyScope -Policy $p -Rules $rules -PolicyProperty 'AntiPhishPolicy' -RulesFailed $rulesFailed
        $script:Results += New-M365EopRow -PolicyType 'Kimlik avı önleme' -Policy $p -Scope $scope -Properties @('PhishThresholdLevel', 'EnableMailboxIntelligence', 'EnableSpoofIntelligence', 'TargetedUserProtectionAction')
    }

    $transportConfig = Invoke-M365Read -Source 'Taşıma (transport) yapılandırması' -ScriptBlock { Get-TransportConfig }
    if ($transportConfig) {
        $script:Results += New-M365EopRow -PolicyType 'Taşıma yapılandırması' -Policy $transportConfig -Properties @('SmtpClientAuthenticationDisabled', 'ExternalPostmasterAddress')
    }

    # RejectDirectSend tasima degil kurulus ayaridir (Learn, Set-OrganizationConfig).
    $orgConfig = Invoke-M365Read -Source 'Kuruluş yapılandırması (Get-OrganizationConfig)' -ScriptBlock { Get-OrganizationConfig }
    if ($orgConfig) {
        $script:Results += New-M365EopRow -PolicyType 'Kuruluş yapılandırması' -Policy $orgConfig -Properties @('RejectDirectSend')
    }

    Write-Host "Found $($script:Results.Count) policy/configuration record(s).`n" -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving EOP configuration: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving EOP configuration: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $policyTypes = @($script:Results | Group-Object PolicyType)

    Write-Host "`n==================================================================================`n" -ForegroundColor Cyan
    Write-Host "EOP Configuration Summary:" -ForegroundColor Green
    Write-Host "  Total Records: $($script:Results.Count)" -ForegroundColor White
    $policyTypes | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    $eopCols = @(
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='Name'; Label='Ad' },
        @{ Name='IsDefault'; Label='Varsayılan' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='AppliedTo'; Label='Uygulanan' },
        @{ Name='RuleState'; Label='Kural durumu' },
        @{ Name='KeySettings'; Label='Önemli ayarlar' },
        @{ Name='Identity'; Label='Kimlik' }
    )
    $eopSummary = @(
        @{ Label='Kayıt'; Value=$script:Results.Count },
        @{ Label='İlke türü'; Value=$policyTypes.Count; Tone='info' }
    )
    foreach ($t in $policyTypes) {
        $eopSummary += @{ Label=$t.Name; Value=$t.Count; Tone='info' }
    }
    $eopNotes = @(
        'EOP ayarlarını kurumsal güvenlik politikasına göre düzenli gözden geçirin; değişiklikleri test kiracısında deneyin.',
        'Varsayılan ilkeler tüm alıcılara uygulanır; özel ilkelerin öncelik sırasını doğrulayın.',
        'Öncelik ve kapsam, ilkeye bağlı kuraldan okunur. Hazır (preset) güvenlik ilkelerinin kuralları bu raporda okunmaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Protection Yapılandırma Raporu' `
        -Subtitle 'Spam, kötü amaçlı yazılım, kimlik avı ve güvenli bağlantı ilkeleri' `
        -BaseName 'EOP_Yapilandirma' `
        -Columns $eopCols -Summary $eopSummary -Notes $eopNotes `
        -BadgeRules @{ PolicyType = @{ 'İçerik filtresi (spam)' = 'info'; 'Giden spam filtresi' = 'info'; 'Kötü amaçlı yazılım filtresi' = 'warn'; 'Güvenli Bağlantılar' = 'ok'; 'Güvenli Ekler' = 'ok'; 'Kimlik avı önleme' = 'warn'; 'Taşıma yapılandırması' = 'info'; 'Kuruluş yapılandırması' = 'info' }; Enabled = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No EOP configuration found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
