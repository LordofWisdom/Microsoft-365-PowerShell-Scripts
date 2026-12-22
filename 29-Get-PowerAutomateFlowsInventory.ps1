<#
====================================================================================
Script Name: 29-Get-PowerAutomateFlowsInventory.ps1
Description: Power Automate cloud flows inventory and usage report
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
    [string]$EnvironmentName,

    [Parameter(Mandatory=$false)]
    [ValidateSet("Started","Stopped","Suspended","All")]
    [string]$FlowState = "All",

    [Parameter(Mandatory=$false)]
    [switch]$EnabledOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeConnections,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Power Automate Flows Inventory Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.PowerApps.Administration.PowerShell")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power Platform..." -ForegroundColor Cyan
try {
    Connect-M365PowerPlatform
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365PowerAutomateFlow -EnvironmentName $EnvironmentName -FlowState $FlowState `
        -EnabledOnly:$EnabledOnly -IncludeConnections:$IncludeConnections
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}
$script:Results = $report.Rows
$enabledCount = $report.Summary.EnabledCount
$disabledCount = $report.Summary.DisabledCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Flow Inventory Summary:" -ForegroundColor Green
    Write-Host "  Total Flows: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Enabled: $enabledCount" -ForegroundColor Green
    Write-Host "  Disabled: $disabledCount" -ForegroundColor Yellow

    $flowCols = @(
        @{ Name='FlowName'; Label='Akış adı' },
        @{ Name='FlowId'; Label='Akış kimliği' },
        @{ Name='Environment'; Label='Ortam' },
        @{ Name='Enabled'; Label='Etkin' },
        @{ Name='State'; Label='Durum' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedTime'; Label='Son değişiklik' },
        @{ Name='CreatedBy'; Label='Oluşturan (nesne kimliği)' },
        @{ Name='TriggerType'; Label='Tetikleyici' },
        @{ Name='Connections'; Label='Bağlantılar' }
    )
    $flowSummary = @(
        @{ Label='Toplam akış'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $flowNotes = @(
        'Oluşturanı kurumdan ayrılmış akışları düzenli gözden geçirin. Power Platform oluşturan için yalnızca Entra nesne kimliği döndürür; ad ve UPN bu kaynakta yoktur.',
        'Tetikleyici ve bağlantılar yalnızca -IncludeConnections ile, akış başına ayrı çağrıyla okunur; büyük ortamlarda uzun sürebilir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Automate Akış Envanteri' `
        -Subtitle 'Bulut akışları, oluşturanlar ve tetikleyiciler' `
        -BaseName 'PowerAutomate_Akislar' `
        -Columns $flowCols -Summary $flowSummary -Notes $flowNotes `
        -BadgeRules @{ Enabled = @{ 'True' = 'ok'; 'False' = 'warn' }; State = @{ 'Started' = 'ok'; 'Stopped' = 'warn'; 'Suspended' = 'bad' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No flows found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
