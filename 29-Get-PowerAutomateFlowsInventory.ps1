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
        $stateValue = [string](Get-M365PropPath $flow 'Internal.properties.state')

        if ($flowEnabled) { $enabledCount++ } else { $disabledCount++ }

        if ($EnabledOnly -and -not $flowEnabled) { continue }
        if ($FlowState -ne "All" -and $stateValue -ne $FlowState) { continue }

        # Liste yaniti yalnizca kimlik, durum ve tarihleri icerir (Learn: List Flows as Admin V2).
        # Baglantilar, tetikleyici ve olusturan icin akis tek tek okunur.
        $connections = "Not Retrieved"
        $triggerType = "Not Retrieved"
        $detail = $flow
        if ($IncludeConnections) {
            $flowId = [string](Get-M365PropValue $flow 'FlowName')
            $flowEnv = [string](Get-M365PropValue $flow 'EnvironmentName')
            if (-not $flowEnv) { $flowEnv = $EnvironmentName }
            $detailFailed = $false
            $read = Invoke-M365Read -Source 'Akış ayrıntısı (Get-AdminFlow -FlowName)' -Failed ([ref]$detailFailed) -ScriptBlock { Get-AdminFlow -FlowName $flowId -EnvironmentName $flowEnv }
            if ($detailFailed -or $null -eq $read) {
                $connections = 'Okunamadı'
                $triggerType = 'Okunamadı'
            }
            else {
                $detail = $read
                # connectionReferences dizi (Learn) veya ad -> baglanti sozlugu olabilir.
                $refs = Get-M365PropPath $detail 'Internal.properties.connectionReferences'
                # Tek elemanli dizi PowerShell'de tek nesneye acilir; kendi displayName'i varsa baglantinin kendisidir.
                $items = @(foreach ($ref in @($refs)) {
                    if ($null -eq $ref) { continue }
                    if ($null -ne (Get-M365PropValue $ref 'displayName')) { $ref }
                    else { $ref.PSObject.Properties | ForEach-Object { $_.Value } }
                })
                $connNames = @($items | ForEach-Object { Get-M365PropValue $_ 'displayName' } | Where-Object { $_ })
                $connections = if ($connNames.Count -gt 0) { $connNames -join "; " } else { "None" }

                $triggers = @(Get-M365PropPath $detail 'Internal.properties.definitionSummary.triggers' | Where-Object { $null -ne $_ })
                $triggerType = if ($triggers.Count -gt 0) { [string](Get-M365PropValue $triggers[0] 'type') } else { '' }
            }
        }

        # Olusturan nesnesi ad veya UPN icermez; yalnizca objectId / userId (Learn: UserIdentity).
        $creatorId = Get-M365PropPath $detail 'CreatedBy.objectId'
        if (-not $creatorId) { $creatorId = Get-M365PropPath $detail 'CreatedBy.userId' }

        $obj = [PSCustomObject]@{
            FlowName = Get-M365PropValue $flow 'DisplayName'
            FlowId = Get-M365PropValue $flow 'FlowName'
            Environment = Get-M365PropValue $flow 'EnvironmentName'
            Enabled = $flowEnabled
            State = $stateValue
            CreatedTime = Get-M365PropValue $flow 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $flow 'LastModifiedTime'
            CreatedBy = $creatorId
            TriggerType = $triggerType
            Connections = $connections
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
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No flows found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
