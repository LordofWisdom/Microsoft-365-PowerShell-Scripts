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

# Retrieve flows
Write-Host "Retrieving Power Automate flows..." -ForegroundColor Cyan
$script:Results = @()
$enabledCount = 0
$disabledCount = 0

try {
    if ($EnvironmentName) {
        $flows = @(Get-AdminFlow -EnvironmentName $EnvironmentName)
    }
    else {
        $environments = @(Get-AdminPowerAppEnvironment)
        $collected = New-Object System.Collections.ArrayList

        foreach ($environment in $environments) {
            $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
            Write-Host "Scanning environment: $($environment.DisplayName)" -ForegroundColor Cyan
            $envFlows = @(Invoke-M365Read -Source 'Ortam akışları (Get-AdminFlow)' -ScriptBlock { Get-AdminFlow -EnvironmentName $envId })
            foreach ($f in $envFlows) { $null = $collected.Add($f) }
        }
        $flows = @($collected)
    }

    $flowTotal = $flows.Count
    Write-Host "Found $flowTotal flow(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($flow in $flows) {
        $progressCounter++
        if ($flowTotal -gt 0) {
            Write-Progress -Activity "Processing Flows" -Status "Flow $progressCounter of $flowTotal" -PercentComplete (($progressCounter / $flowTotal) * 100)
        }

        $flowEnabled = [bool](Get-M365PropValue $flow 'Enabled')
        $stateValue = [string](Get-M365PropValue $flow 'FlowState')

        if ($flowEnabled) { $enabledCount++ } else { $disabledCount++ }

        if ($EnabledOnly -and -not $flowEnabled) { continue }
        if ($FlowState -ne "All" -and $stateValue -ne $FlowState) { continue }

        # Get connections if requested
        $connections = "Not Retrieved"
        if ($IncludeConnections) {
            try {
                $connProps = Get-M365PropPath $flow 'Internal.properties.connectionReferences'
                $connNames = @()
                if ($connProps) {
                    foreach ($conn in $connProps.PSObject.Properties) {
                        $dn = Get-M365PropValue $conn.Value 'displayName'
                        if ($dn) { $connNames += $dn }
                    }
                }
                $connections = if ($connNames.Count -gt 0) { $connNames -join "; " } else { "None" }
            }
            catch {
                $connections = "Error"
            }
        }

        $triggerType = ''
        $triggers = Get-M365PropPath $flow 'Internal.properties.definitionSummary.triggers'
        if (@($triggers).Count -gt 0) {
            $triggerType = [string](Get-M365PropValue @($triggers)[0] 'type')
        }

        $isManaged = [bool](Get-M365PropPath $flow 'Internal.properties.isManaged')

        $obj = [PSCustomObject]@{
            FlowName = Get-M365PropValue $flow 'DisplayName'
            FlowId = Get-M365PropValue $flow 'FlowName'
            Environment = Get-M365PropValue $flow 'EnvironmentName'
            Enabled = $flowEnabled
            State = $stateValue
            CreatedTime = Get-M365PropValue $flow 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $flow 'LastModifiedTime'
            CreatedBy = Get-M365PropPath $flow 'CreatedBy.DisplayName'
            Owner = Get-M365PropPath $flow 'Internal.properties.creator.userPrincipalName'
            TriggerType = $triggerType
            Connections = $connections
            FlowType = if ($isManaged) { "Managed" } else { "Unmanaged" }
        }

        $script:Results += $obj
    }

    Write-Progress -Activity "Processing Flows" -Completed
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}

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
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='Owner'; Label='Sahip' },
        @{ Name='TriggerType'; Label='Tetikleyici' },
        @{ Name='Connections'; Label='Bağlantılar' },
        @{ Name='FlowType'; Label='Tür' }
    )
    $flowSummary = @(
        @{ Label='Toplam akış'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$enabledCount; Tone='ok' },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $flowNotes = @('Sahibi ayrılmış (orphaned) akışları ve yönetilmeyen bağlantıları düzenli gözden geçirin.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Automate Akış Envanteri' `
        -Subtitle 'Bulut akışları, sahipler ve tetikleyiciler' `
        -BaseName 'PowerAutomate_Akislar' `
        -Columns $flowCols -Summary $flowSummary -Notes $flowNotes `
        -BadgeRules @{ Enabled = @{ 'True' = 'ok'; 'False' = 'warn' }; State = @{ 'Started' = 'ok'; 'Stopped' = 'warn'; 'Suspended' = 'bad' }; FlowType = @{ 'Managed' = 'info'; 'Unmanaged' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No flows found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
