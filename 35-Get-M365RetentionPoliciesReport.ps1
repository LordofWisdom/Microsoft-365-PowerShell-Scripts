<#
====================================================================================
Script Name: 35-Get-M365RetentionPoliciesReport.ps1
Description: Retention policies and retention labels configuration report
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
    [Parameter(Mandatory=$false)]
    [ValidateSet("Exchange","SharePoint","OneDrive","Teams","All")]
    [string]$Workload = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeLabels,

    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "M365 Retention Policies and Labels Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance Center..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

function Test-M365RetentionLocation {
    param($Policy, [string]$Name)
    $value = Get-M365PropValue $Policy $Name
    if ($null -eq $value) { return $false }
    if ($value -is [string]) { return -not [string]::IsNullOrWhiteSpace($value) }
    return (@($value).Count -gt 0)
}

$script:Results = @()
$policyCount = 0
$labelCount = 0
$labelsFailed = $false
$enabledCount = 0
$disabledCount = 0

try {
    # Learn: -DistributionDetail verilmezse *Location degerleri dogru gelmez.
    $policies = @(Get-RetentionCompliancePolicy -DistributionDetail -ErrorAction Stop)
    $policyTotal = $policies.Count
    Write-Host "Found $policyTotal retention policy/policies.`n" -ForegroundColor Green

    foreach ($policy in $policies) {
        $isEnabled = [bool](Get-M365PropValue $policy 'Enabled')

        if ($EnabledOnly -and -not $isEnabled) { continue }

        $locations = @()
        if (Test-M365RetentionLocation $policy 'ExchangeLocation') { $locations += "Exchange" }
        if (Test-M365RetentionLocation $policy 'SharePointLocation') { $locations += "SharePoint" }
        if (Test-M365RetentionLocation $policy 'OneDriveLocation') { $locations += "OneDrive" }
        if ((Test-M365RetentionLocation $policy 'TeamsChannelLocation') -or (Test-M365RetentionLocation $policy 'TeamsChatLocation')) { $locations += "Teams" }
        if (Test-M365RetentionLocation $policy 'ModernGroupLocation') { $locations += "Microsoft 365 Groups" }
        if (Test-M365RetentionLocation $policy 'PublicFolderLocation') { $locations += "Public Folders" }
        if (Test-M365RetentionLocation $policy 'SkypeLocation') { $locations += "Skype" }
        $isAdaptive = Test-M365RetentionLocation $policy 'AdaptiveScopeLocation'

        $locationsStr = $locations -join ", "

        if ($Workload -ne "All" -and -not ($locations -contains $Workload)) { continue }
        if ($isEnabled) { $enabledCount++ } else { $disabledCount++ }

        $policyName = [string](Get-M365PropValue $policy 'Name')
        $rulesFailed = $false
        $rules = @(Invoke-M365Read -Source 'Saklama ilkesi kuralları (Get-RetentionComplianceRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-RetentionComplianceRule -Policy $policyName } | Where-Object { $null -ne $_ })
        $firstRule = if ($rules.Count -gt 0) { $rules[0] } else { $null }

        $retentionDuration = if ($firstRule) { Get-M365PropValue $firstRule 'RetentionDuration' } else { $null }
        $retentionAction = if ($firstRule) { Get-M365PropValue $firstRule 'RetentionComplianceAction' } else { $null }

        $script:Results += [PSCustomObject]@{
            PolicyName = $policyName
            RecordType = "Policy"
            Enabled = $isEnabled
            Mode = Get-M365PropValue $policy 'Mode'
            Workloads = if ($locationsStr) { $locationsStr } elseif ($isAdaptive) { 'Adaptive scope' } else { '' }
            RetentionDuration = if ($rulesFailed) { 'Okunamadı' } elseif ($null -ne $retentionDuration) { $retentionDuration } else { "Not Set" }
            RetentionAction = if ($rulesFailed) { 'Okunamadı' } elseif ($retentionAction) { $retentionAction } else { "Not Set" }
            IsAdaptive = $isAdaptive
            CreatedBy = Get-M365PropValue $policy 'CreatedBy'
            WhenCreated = Get-M365PropValue $policy 'WhenCreatedUTC'
            WhenChanged = Get-M365PropValue $policy 'WhenChangedUTC'
        }
        $policyCount++
    }

    if ($IncludeLabels) {
        $labels = @(Invoke-M365Read -Source 'Saklama etiketleri (Get-ComplianceTag)' -Failed ([ref]$labelsFailed) -ScriptBlock { Get-ComplianceTag } | Where-Object { $null -ne $_ })
        Write-Host "Found $($labels.Count) retention label(s).`n" -ForegroundColor Green

        foreach ($label in $labels) {
            $script:Results += [PSCustomObject]@{
                PolicyName = Get-M365PropValue $label 'Name'
                RecordType = "Label"
                Enabled = "N/A"
                Mode = "Label"
                Workloads = "Label"
                RetentionDuration = Get-M365PropValue $label 'RetentionDuration'
                RetentionAction = Get-M365PropValue $label 'RetentionAction'
                IsAdaptive = $false
                CreatedBy = Get-M365PropValue $label 'CreatedBy'
                WhenCreated = Get-M365PropValue $label 'WhenCreatedUTC'
                WhenChanged = Get-M365PropValue $label 'WhenChangedUTC'
            }
            $labelCount++
        }
    }
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Retention Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $policyCount" -ForegroundColor White
    Write-Host "  Enabled Policies: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled Policies: $disabledCount" -ForegroundColor Yellow
    if ($IncludeLabels) {
        Write-Host "  Total Labels: $labelCount" -ForegroundColor White
    }

    $retCols = @(
        @{ Name='PolicyName'; Label='İlke / etiket adı' },
        @{ Name='RecordType'; Label='Tür' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Mode'; Label='Mod' },
        @{ Name='Workloads'; Label='İş yükleri' },
        @{ Name='RetentionDuration'; Label='Saklama süresi' },
        @{ Name='RetentionAction'; Label='Saklama eylemi' },
        @{ Name='IsAdaptive'; Label='Uyarlanabilir' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='WhenChanged'; Label='Son değişiklik' }
    )
    $retSummary = @(
        @{ Label='İlke'; Value=$policyCount },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($IncludeLabels) { $retSummary += @{ Label='Etiket'; Value=$(if ($labelsFailed) { 'Okunamadı' } else { $labelCount }); Tone=$(if ($labelsFailed) { 'warn' } else { 'info' }) } }
    $retNotes = @(
        'Saklama ilkelerinin kapsamını ve sürelerini kurumsal uyumluluk gereksinimlerine göre düzenli doğrulayın.',
        'Uyarlanabilir (adaptive) ilkeler dinamik kapsam kullanır; kapsam sorgularını ayrıca inceleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Saklama İlkeleri ve Etiketleri Raporu' `
        -Subtitle 'Saklama ilkeleri, kurallar ve isteğe bağlı saklama etiketleri' `
        -BaseName 'M365_Saklama_Ilkeleri' `
        -Columns $retCols -Summary $retSummary -Notes $retNotes `
        -BadgeRules @{ RecordType = @{ 'Policy' = 'info'; 'Label' = 'info' }; Enabled = @{ 'True' = 'ok'; 'False' = 'warn'; 'N/A' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No retention policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
