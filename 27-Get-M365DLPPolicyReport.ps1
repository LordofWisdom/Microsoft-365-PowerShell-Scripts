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


try {
    $report = Get-M365DlpPolicy -Workload $Workload -EnabledOnly:$EnabledOnly -IncludeIncidents:$IncludeIncidents `
        -IncidentStartDate $IncidentStartDate
}
catch {
    Write-Host "Error retrieving DLP policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving DLP policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$policyTotal = $report.Summary.PolicyTotal
$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount
$incidentCount = $report.Summary.IncidentCount
$incidentsFailed = $report.Summary.IncidentsFailed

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
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No DLP policies found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
