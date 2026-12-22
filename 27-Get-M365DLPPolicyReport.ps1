<#
====================================================================================
Script Name: 27-Get-M365DLPPolicyReport.ps1
Description: Data Loss Prevention policy configuration and incidents report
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
    [ValidateSet("Exchange","SharePoint","OneDriveForBusiness","Teams","All")]
    [string]$Workload = "All",

    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeIncidents,

    [Parameter(Mandatory=$false)]
    [datetime]$IncidentStartDate = (Get-Date).AddDays(-7),

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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
Write-Host "Microsoft 365 Data Loss Prevention Policy Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Security & Compliance Center
Write-Host "Connecting to Security & Compliance Center..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

function Test-M365DlpLocation {
    param($Policy, [string]$Name)
    $value = Get-M365PropValue $Policy $Name
    if ($null -eq $value) { return $false }
    if ($value -is [string]) { return -not [string]::IsNullOrWhiteSpace($value) }
    return (@($value).Count -gt 0)
}

# Learn (New-DlpComplianceRule): kosul PswsHashtable[] turundedir. Basit bicim @{Name=...}, gruplu bicim
# @{operator; groups=@(@{operator; name; sensitivetypes=@(@{name=...}); labels=@(@{name=...})})}. Grup adi
# ("Default" gibi) bilgi turu degildir; yalnizca icindeki tur ve etiket adlari alinir.
function Get-M365DlpConditionName {
    param($Condition)
    foreach ($item in @($Condition | Where-Object { $null -ne $_ })) {
        $read = { param($Key) if ($item -is [System.Collections.IDictionary]) { foreach ($k in @($item.Keys)) { if ([string]$k -eq $Key) { return $item[$k] } } } else { Get-M365PropValue $item $Key } }
        $children = @('groups', 'sensitivetypes', 'labels' | ForEach-Object { & $read $_ } | Where-Object { $null -ne $_ })
        if ($children.Count -gt 0) { Get-M365DlpConditionName $children }
        else { $n = [string](& $read 'name'); if ($n) { $n } }
    }
}

# Retrieve DLP policies
Write-Host "Retrieving DLP policies..." -ForegroundColor Cyan
$script:Results = @()
$enabledCount = 0
$disabledCount = 0
$incidentCount = 0
$incidentsFailed = $false
$policyTotal = 0

try {
    $dlpPolicies = @(Get-DlpCompliancePolicy -ErrorAction Stop)
    $policyTotal = $dlpPolicies.Count

    Write-Host "Found $policyTotal DLP policy/policies. Analyzing configurations...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($policy in $dlpPolicies) {
        $progressCounter++
        if ($policyTotal -gt 0) {
            Write-Progress -Activity "Processing DLP Policies" -Status "Policy $progressCounter of $policyTotal" -PercentComplete (($progressCounter / $policyTotal) * 100)
        }

        $isEnabled = [bool](Get-M365PropValue $policy 'Enabled')

        # Filter by status
        if ($EnabledOnly -and -not $isEnabled) {
            continue
        }

        # Get policy rules
        $policyName = [string](Get-M365PropValue $policy 'Name')
        $rulesFailed = $false
        $policyRules = @(Invoke-M365Read -Source 'DLP ilke kuralları (Get-DlpComplianceRule)' -Failed ([ref]$rulesFailed) -ScriptBlock { Get-DlpComplianceRule -Policy $policyName })

        # Parse workload locations
        $locations = @()
        if (Test-M365DlpLocation $policy 'ExchangeLocation') { $locations += "Exchange" }
        if (Test-M365DlpLocation $policy 'SharePointLocation') { $locations += "SharePoint" }
        if (Test-M365DlpLocation $policy 'OneDriveLocation') { $locations += "OneDrive" }
        if (Test-M365DlpLocation $policy 'TeamsLocation') { $locations += "Teams" }
        if (Test-M365DlpLocation $policy 'EndpointDlpLocation') { $locations += "Endpoint" }
        if (Test-M365DlpLocation $policy 'ThirdPartyAppDlpLocation') { $locations += "Cloud Apps" }
        if (Test-M365DlpLocation $policy 'OnPremisesScannerDlpLocation') { $locations += "On-premises" }
        if (Test-M365DlpLocation $policy 'PowerBIDlpLocation') { $locations += "Power BI" }

        $locationsStr = $locations -join ", "

        # Filter by workload
        if ($Workload -ne "All") {
            if ($Workload -eq "OneDriveForBusiness") {
                if (-not (Test-M365DlpLocation $policy 'OneDriveLocation')) { continue }
            }
            elseif (-not ($locations -contains $Workload)) {
                continue
            }
        }

        # Sayilar rapordaki satirlarla ayni kumeyi saysin (-Workload filtresinden sonra)
        if ($isEnabled) { $enabledCount++ } else { $disabledCount++ }

        # Get sensitive information types
        $sensitiveTypes = @(foreach ($rule in $policyRules) { Get-M365DlpConditionName (Get-M365PropValue $rule 'ContentContainsSensitiveInformation') })
        $sensitiveTypesStr = ($sensitiveTypes | Select-Object -Unique) -join "; "

        # Parse actions
        $actions = @()
        foreach ($rule in $policyRules) {
            if (Get-M365PropValue $rule 'BlockAccess') { $actions += "BlockAccess" }
            if (Get-M365PropValue $rule 'NotifyUser') { $actions += "NotifyUser" }
            if (Get-M365PropValue $rule 'GenerateIncidentReport') { $actions += "GenerateIncidentReport" }
            if (Get-M365PropValue $rule 'GenerateAlert') { $actions += "GenerateAlert" }
        }
        $actionsStr = ($actions | Select-Object -Unique) -join "; "

        $script:Results += [PSCustomObject]@{
            PolicyName = $policyName
            Enabled = $isEnabled
            Mode = Get-M365PropValue $policy 'Mode'
            Workloads = $locationsStr
            RuleCount = if ($rulesFailed) { $null } else { $policyRules.Count }
            SensitiveInfoTypes = if ($rulesFailed) { 'Okunamadı' } else { $sensitiveTypesStr }
            Actions = if ($rulesFailed) { 'Okunamadı' } else { $actionsStr }
            Priority = Get-M365PropValue $policy 'Priority'
            CreatedBy = Get-M365PropValue $policy 'CreatedBy'
            ModifiedBy = Get-M365PropValue $policy 'LastModifiedBy'
            WhenCreated = Get-M365PropValue $policy 'WhenCreatedUTC'
            WhenChanged = Get-M365PropValue $policy 'WhenChangedUTC'
            Comment = Get-M365PropValue $policy 'Comment'
            PolicyGuid = Get-M365PropValue $policy 'Guid'
        }
    }

    Write-Progress -Activity "Processing DLP Policies" -Completed

    # Get DLP incidents if requested
    if ($IncludeIncidents) {
        Write-Host "`nRetrieving DLP policy match incidents..." -ForegroundColor Cyan

        try {
            # Learn: Get-DlpDetailReport kullanimdan kaldirildi; yerine Export-ActivityExplorerData.
            if (-not (Get-Command -Name 'Get-DlpDetailReport' -ErrorAction SilentlyContinue)) {
                throw 'Microsoft bu cmdlet''i kullanımdan kaldırdı. DLP olayları için Purview Etkinlik gezginini veya Export-ActivityExplorerData cmdlet''ini kullanın.'
            }
            $incidents = @(Invoke-M365Read -Source 'DLP olay ayrıntıları (Get-DlpDetailReport)' -Failed ([ref]$incidentsFailed) -ScriptBlock { Get-DlpDetailReport -StartDate $IncidentStartDate -EndDate (Get-Date) })
            $incidentCount = $incidents.Count

            if ($incidentCount -gt 0) {
                Write-Host "Found $incidentCount DLP incident(s) since $($IncidentStartDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Green

                foreach ($incident in $incidents) {
                    $script:Results += [PSCustomObject]@{
                        PolicyName = Get-M365PropValue $incident 'DLPPolicy'
                        EventType = Get-M365PropValue $incident 'EventType'
                        IncidentDate = Get-M365PropValue $incident 'Date'
                        User = Get-M365PropValue $incident 'Actor'
                        Workloads = Get-M365PropValue $incident 'Source'
                        FileName = Get-M365PropValue $incident 'Title'
                        Location = Get-M365PropValue $incident 'Location'
                        SensitiveInfoTypes = Get-M365PropValue $incident 'SensitiveInformationType'
                        Actions = Get-M365PropValue $incident 'Action'
                        IncidentId = Get-M365PropValue $incident 'ObjectId'
                    }
                }
            }
        }
        catch {
            $incidentsFailed = $true
            Add-M365ReadError -Source 'DLP olay ayrıntıları (Get-DlpDetailReport)' -Message $_.Exception.Message
        }
    }
}
catch {
    Write-Host "Error retrieving DLP policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving DLP policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "DLP Policy Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $policyTotal" -ForegroundColor White
    Write-Host "  Enabled Policies: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled Policies: $disabledCount" -ForegroundColor Yellow

    if ($IncludeIncidents) {
        Write-Host "  DLP Incidents Included: $(if ($incidentsFailed) { 'okunamadı' } else { $incidentCount })" -ForegroundColor Cyan
    }

    # Workload distribution
    Write-Host "`n  Policies by Workload:" -ForegroundColor Cyan
    $script:Results | Where-Object { $_.PolicyName -and (Get-M365PropValue $_ 'PolicyGuid') } | Group-Object {
        if ($_.Workloads -like "*Exchange*") { "Exchange" }
        elseif ($_.Workloads -like "*SharePoint*") { "SharePoint" }
        elseif ($_.Workloads -like "*OneDrive*") { "OneDrive" }
        elseif ($_.Workloads -like "*Teams*") { "Teams" }
        else { "Other" }
    } | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    $dlpCols = @(
        @{ Name='PolicyName'; Label='İlke / kural adı' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='Mode'; Label='Mod' },
        @{ Name='Workloads'; Label='İş yükleri' },
        @{ Name='RuleCount'; Label='Kural sayısı' },
        @{ Name='SensitiveInfoTypes'; Label='Hassas bilgi türleri' },
        @{ Name='Actions'; Label='Eylemler' },
        @{ Name='Priority'; Label='Öncelik' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='ModifiedBy'; Label='Değiştiren' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='WhenChanged'; Label='Son değişiklik' },
        @{ Name='Comment'; Label='Açıklama' },
        @{ Name='PolicyGuid'; Label='İlke kimliği' },
        @{ Name='EventType'; Label='Olay türü' },
        @{ Name='IncidentDate'; Label='Olay tarihi' },
        @{ Name='User'; Label='Kullanıcı' },
        @{ Name='FileName'; Label='Dosya / konu' },
        @{ Name='Location'; Label='Konum' },
        @{ Name='IncidentId'; Label='Nesne kimliği' }
    )
    $dlpSummary = @(
        @{ Label='İlke'; Value=$policyTotal },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    if ($IncludeIncidents) {
        $dlpSummary += @{ Label='Olay'; Value=$(if ($incidentsFailed) { 'Okunamadı' } else { $incidentCount }); Tone=$(if ($incidentsFailed -or $incidentCount -gt 0) { 'warn' } else { 'ok' }) }
    }
    $dlpNotes = @(
        'DLP ilkelerini ve hassas bilgi türlerini düzenli gözden geçirin; test modundaki ilkeleri uygun olduğunda zorunlu moda alın.',
        'Eylemler yalnızca ilke kurallarından türetilmiştir; ayrıntı için ilgili kuralı inceleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Veri Kaybı Önleme (DLP) Raporu' `
        -Subtitle 'DLP ilkeleri, kurallar ve isteğe bağlı olay kayıtları' `
        -BaseName 'M365_DLP_Ilkeleri' `
        -Columns $dlpCols -Summary $dlpSummary -Notes $dlpNotes `
        -BadgeRules @{ Enabled = @{ 'True' = 'ok'; 'False' = 'warn' }; Mode = @{ 'Enable' = 'ok'; 'TestWithNotifications' = 'info'; 'TestWithoutNotifications' = 'warn'; 'Disable' = 'bad' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No DLP policies found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
