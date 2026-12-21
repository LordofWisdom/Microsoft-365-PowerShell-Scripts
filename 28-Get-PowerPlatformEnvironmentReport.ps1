<#
====================================================================================
Script Name: 28-Get-PowerPlatformEnvironmentReport.ps1
Description: Power Platform environments and resource inventory report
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
    [ValidateSet("Production","Sandbox","Trial","Default","All")]
    [string]$EnvironmentType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeResourceCounts,

    [Parameter(Mandatory=$false)]
    [switch]$ShowDLPPolicies,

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
Write-Host "Power Platform Environment Report Generator" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.PowerApps.Administration.PowerShell")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Power Platform (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power Platform..." -ForegroundColor Cyan
try {
    Connect-M365PowerPlatform
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect to Power Platform: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve environments
Write-Host "Retrieving Power Platform environments..." -ForegroundColor Cyan
$script:Results = @()
$productionCount = 0
$sandboxCount = 0
$trialCount = 0

try {
    $environments = @(Get-AdminPowerAppEnvironment)
    $environmentTotal = $environments.Count

    Write-Host "Found $environmentTotal environment(s). Analyzing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($environment in $environments) {
        $progressCounter++
        Write-Progress -Activity "Processing Environments" -Status "Environment $progressCounter of $environmentTotal`: $($environment.DisplayName)" -PercentComplete (($progressCounter / $environmentTotal) * 100)

        $envType = [string](Get-M365PropValue $environment 'EnvironmentType')

        # Count by type
        switch ($envType) {
            "Production" { $productionCount++ }
            "Sandbox" { $sandboxCount++ }
            "Trial" { $trialCount++ }
        }

        # Filter by type
        if ($EnvironmentType -ne "All" -and $envType -ne $EnvironmentType) {
            continue
        }

        # Get resource counts if requested
        # Istenmeyen veya okunamayan sayi bos kalir (0 degil).
        $appCount = $null
        $flowCount = $null
        $connectorCount = $null

        if ($IncludeResourceCounts) {
            try {
                $appsFailed = $flowsFailed = $connectorsFailed = $false
                $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
                $apps = @(Invoke-M365Read -Source 'Ortam uygulamaları (Get-AdminPowerApp)' -Failed ([ref]$appsFailed) -ScriptBlock { Get-AdminPowerApp -EnvironmentName $envId })
                $flows = @(Invoke-M365Read -Source 'Ortam akışları (Get-AdminFlow)' -Failed ([ref]$flowsFailed) -ScriptBlock { Get-AdminFlow -EnvironmentName $envId })
                $connectors = @(Invoke-M365Read -Source 'Ortam bağlayıcıları (Get-AdminPowerAppConnector)' -Failed ([ref]$connectorsFailed) -ScriptBlock { Get-AdminPowerAppConnector -EnvironmentName $envId })

                if (-not $appsFailed) { $appCount = $apps.Count }
                if (-not $flowsFailed) { $flowCount = $flows.Count }
                if (-not $connectorsFailed) { $connectorCount = $connectors.Count }
            }
            catch {
                Add-M365ReadError -Source 'Ortam kaynak sayıları' -Message $_.Exception.Message
            }
        }

        # Get DLP policies if requested
        $dlpPolicies = "Not Retrieved"
        if ($ShowDLPPolicies) {
            try {
                $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
                $dlpFailed = $false
                $policies = @(Invoke-M365Read -Source 'Ortam DLP ilkeleri (Get-AdminDlpPolicy)' -Failed ([ref]$dlpFailed) -ScriptBlock { Get-AdminDlpPolicy -EnvironmentName $envId })
                $dlpPolicies = if ($dlpFailed) { 'Okunamadı' } elseif ($policies.Count -gt 0) { ($policies | ForEach-Object { Get-M365PropValue $_ 'DisplayName' }) -join "; " } else { "None" }
            }
            catch {
                $dlpPolicies = 'Okunamadı'
                Add-M365ReadError -Source 'Ortam DLP ilkeleri (Get-AdminDlpPolicy)' -Message $_.Exception.Message
            }
        }

        # Parse security settings
        $securityGroup = Get-M365PropValue $environment 'SecurityGroupId'
        if (-not $securityGroup) { $securityGroup = "None" }

        $obj = [PSCustomObject]@{
            EnvironmentName = Get-M365PropValue $environment 'DisplayName'
            EnvironmentId = Get-M365PropValue $environment 'EnvironmentName'
            Type = $envType
            Region = Get-M365PropPath $environment 'Location.Name'
            CreatedTime = Get-M365PropValue $environment 'CreatedTime'
            CreatedBy = Get-M365PropPath $environment 'CreatedBy.DisplayName'
            IsDefault = Get-M365PropValue $environment 'IsDefault'
            SecurityGroupId = $securityGroup
            PowerAppsCount = $appCount
            FlowsCount = $flowCount
            ConnectorsCount = $connectorCount
            DLPPolicies = $dlpPolicies
            InternalState = Get-M365PropPath $environment 'States.Management.Id'
            RuntimeState = Get-M365PropPath $environment 'States.Runtime.Id'
            LinkedEnvironmentUrl = Get-M365PropPath $environment 'LinkedEnvironmentMetadata.InstanceUrl'
        }

        $script:Results += $obj
    }

    Write-Progress -Activity "Processing Environments" -Completed
}
catch {
    Stop-M365Script -Message "Error retrieving environments: $($_.Exception.Message)" -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power Platform Environment Summary:" -ForegroundColor Green
    Write-Host "  Total Environments: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Production Environments: $productionCount" -ForegroundColor Green
    Write-Host "  Sandbox Environments: $sandboxCount" -ForegroundColor Yellow
    Write-Host "  Trial Environments: $trialCount" -ForegroundColor Cyan

    if ($IncludeResourceCounts) {
        Write-Host "`n  Total Resources:" -ForegroundColor Cyan
        Write-Host "    Power Apps: $(($script:Results | Measure-Object -Property PowerAppsCount -Sum).Sum)" -ForegroundColor White
        Write-Host "    Flows: $(($script:Results | Measure-Object -Property FlowsCount -Sum).Sum)" -ForegroundColor White
        Write-Host "    Connectors: $(($script:Results | Measure-Object -Property ConnectorsCount -Sum).Sum)" -ForegroundColor White
    }

    $ppCols = @(
        @{ Name='EnvironmentName'; Label='Ortam adı' },
        @{ Name='EnvironmentId'; Label='Ortam kimliği' },
        @{ Name='Type'; Label='Tür' },
        @{ Name='Region'; Label='Bölge' },
        @{ Name='CreatedTime'; Label='Oluşturulma' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='IsDefault'; Label='Varsayılan' },
        @{ Name='SecurityGroupId'; Label='Güvenlik grubu' },
        @{ Name='PowerAppsCount'; Label='Uygulama sayısı' },
        @{ Name='FlowsCount'; Label='Akış sayısı' },
        @{ Name='ConnectorsCount'; Label='Bağlayıcı sayısı' },
        @{ Name='DLPPolicies'; Label='DLP ilkeleri' },
        @{ Name='InternalState'; Label='Yönetim durumu' },
        @{ Name='RuntimeState'; Label='Çalışma durumu' },
        @{ Name='LinkedEnvironmentUrl'; Label='Bağlı ortam URL' }
    )
    $ppSummary = @(
        @{ Label='Ortam'; Value=$script:Results.Count },
        @{ Label='Production'; Value=$productionCount; Tone='ok' },
        @{ Label='Sandbox'; Value=$sandboxCount; Tone='info' },
        @{ Label='Trial'; Value=$trialCount; Tone=$(if ($trialCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $ppNotes = @('Ortamları düzenli gözden geçirin; gereksiz Trial/Sandbox ortamlarını kapatın ve güvenlik gruplarını doğrulayın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power Platform Ortam Raporu' `
        -Subtitle 'Ortamlar, kaynak sayıları ve DLP ilkeleri' `
        -BaseName 'PowerPlatform_Ortamlar' `
        -Columns $ppCols -Summary $ppSummary -Notes $ppNotes `
        -BadgeRules @{ Type = @{ 'Production' = 'ok'; 'Sandbox' = 'info'; 'Trial' = 'warn'; 'Default' = 'info' }; IsDefault = @{ 'True' = 'warn'; 'False' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

    Write-Host "GOVERNANCE NOTE:" -ForegroundColor Cyan
    Write-Host "Review environments regularly for compliance and security best practices.`n" -ForegroundColor Yellow
}
else {
    Write-Host "No Power Platform environments found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
