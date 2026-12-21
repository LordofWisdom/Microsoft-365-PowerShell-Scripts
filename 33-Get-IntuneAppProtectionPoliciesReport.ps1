<#
====================================================================================
Script Name: 33-Get-IntuneAppProtectionPoliciesReport.ps1
Description: Intune app protection policies (MAM) configuration report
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
    [ValidateSet("iOS","Android","Windows","All")]
    [string]$Platform = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeAssignments,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph oturumunu kapat")]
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
Write-Host "Intune App Protection Policies Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementApps.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

$graphBase = 'https://graph.microsoft.com/v1.0/deviceAppManagement'

function Get-M365PlatformPolicies {
    param([string]$Kind)
    $uri = "$graphBase/$Kind"
    return @(Get-M365GraphAll -Uri $uri)
}

function Get-M365AppProtectionAssignments {
    param([string]$Kind, [string]$PolicyId)
    try {
        $uri = "$graphBase/$Kind/$PolicyId/assignments"
        $assign = @(Get-M365GraphAll -Uri $uri)
        $targets = @()
        foreach ($a in $assign) {
            $target = Get-M365PropValue $a 'target'
            $groupId = Get-M365PropValue $target 'groupId'
            $targetType = [string](Get-M365PropValue $target '@odata.type')
            if ($groupId) { $targets += $groupId }
            elseif ($targetType) { $targets += ($targetType -replace '^#microsoft\.graph\.', '') }
        }
        if ($targets.Count -gt 0) { return ($targets -join "; ") }
        return "None"
    }
    catch {
        Add-M365ReadError -Source 'Uygulama koruma ilkesi atamaları' -Message $_.Exception.Message
        return 'Okunamadı'
    }
}

# Retrieve policies
Write-Host "Retrieving app protection policies..." -ForegroundColor Cyan
$script:Results = @()
$iosCount = 0
$androidCount = 0
$windowsCount = 0

try {
    # Get iOS policies
    if ($Platform -eq "All" -or $Platform -eq "iOS") {
        $iosPolicies = @(Get-M365PlatformPolicies -Kind 'iosManagedAppProtections')
        $iosCount = $iosPolicies.Count
        foreach ($policy in $iosPolicies) {
            $assignments = "Not Retrieved"
            if ($IncludeAssignments) {
                $assignments = Get-M365AppProtectionAssignments -Kind 'iosManagedAppProtections' -PolicyId ([string](Get-M365PropValue $policy 'id'))
            }

            $script:Results += [PSCustomObject]@{
                PolicyName = Get-M365PropValue $policy 'displayName'
                Platform = "iOS"
                CreatedDateTime = Get-M365PropValue $policy 'createdDateTime'
                LastModifiedDateTime = Get-M365PropValue $policy 'lastModifiedDateTime'
                DataBackup = Get-M365PropValue $policy 'dataBackupBlocked'
                DeviceCompliance = Get-M365PropValue $policy 'deviceComplianceRequired'
                PINRequired = Get-M365PropValue $policy 'pinRequired'
                ManagedBrowser = Get-M365PropValue $policy 'managedBrowserToOpenLinksRequired'
                SaveAsBlocked = Get-M365PropValue $policy 'saveAsBlocked'
                Assignments = $assignments
                PolicyId = Get-M365PropValue $policy 'id'
            }
        }
    }

    # Get Android policies
    if ($Platform -eq "All" -or $Platform -eq "Android") {
        $androidPolicies = @(Get-M365PlatformPolicies -Kind 'androidManagedAppProtections')
        $androidCount = $androidPolicies.Count
        foreach ($policy in $androidPolicies) {
            $assignments = "Not Retrieved"
            if ($IncludeAssignments) {
                $assignments = Get-M365AppProtectionAssignments -Kind 'androidManagedAppProtections' -PolicyId ([string](Get-M365PropValue $policy 'id'))
            }

            $script:Results += [PSCustomObject]@{
                PolicyName = Get-M365PropValue $policy 'displayName'
                Platform = "Android"
                CreatedDateTime = Get-M365PropValue $policy 'createdDateTime'
                LastModifiedDateTime = Get-M365PropValue $policy 'lastModifiedDateTime'
                DataBackup = Get-M365PropValue $policy 'dataBackupBlocked'
                DeviceCompliance = Get-M365PropValue $policy 'deviceComplianceRequired'
                PINRequired = Get-M365PropValue $policy 'pinRequired'
                ManagedBrowser = Get-M365PropValue $policy 'managedBrowserToOpenLinksRequired'
                SaveAsBlocked = Get-M365PropValue $policy 'saveAsBlocked'
                Assignments = $assignments
                PolicyId = Get-M365PropValue $policy 'id'
            }
        }
    }

    # Get Windows policies
    if ($Platform -eq "All" -or $Platform -eq "Windows") {
        $windowsPolicies = @(Get-M365PlatformPolicies -Kind 'windowsManagedAppProtections')
        $windowsCount = $windowsPolicies.Count
        foreach ($policy in $windowsPolicies) {
            $assignments = "Not Retrieved"
            if ($IncludeAssignments) {
                $assignments = Get-M365AppProtectionAssignments -Kind 'windowsManagedAppProtections' -PolicyId ([string](Get-M365PropValue $policy 'id'))
            }

            $script:Results += [PSCustomObject]@{
                PolicyName = Get-M365PropValue $policy 'displayName'
                Platform = "Windows"
                CreatedDateTime = Get-M365PropValue $policy 'createdDateTime'
                LastModifiedDateTime = Get-M365PropValue $policy 'lastModifiedDateTime'
                DataBackup = Get-M365PropValue $policy 'dataRecoverBlocked'
                DeviceCompliance = "N/A"
                PINRequired = Get-M365PropValue $policy 'pinRequired'
                ManagedBrowser = "N/A"
                SaveAsBlocked = "N/A"
                Assignments = $assignments
                PolicyId = Get-M365PropValue $policy 'id'
            }
        }
    }

    Write-Host "Found $($script:Results.Count) app protection policy/policies.`n" -ForegroundColor Green
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "App Protection Policy Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  iOS Policies: $iosCount" -ForegroundColor Cyan
    Write-Host "  Android Policies: $androidCount" -ForegroundColor Cyan
    Write-Host "  Windows Policies: $windowsCount" -ForegroundColor Cyan

    $mamCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Platform'; Label='Platform' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='DataBackup'; Label='Yedekleme engelli' },
        @{ Name='DeviceCompliance'; Label='Cihaz uyumluluğu gerekli' },
        @{ Name='PINRequired'; Label='PIN gerekli' },
        @{ Name='ManagedBrowser'; Label='Yönetilen tarayıcı' },
        @{ Name='SaveAsBlocked'; Label='Farklı kaydet engelli' },
        @{ Name='Assignments'; Label='Atamalar' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $mamSummary = @(
        @{ Label='Toplam ilke'; Value=$script:Results.Count },
        @{ Label='iOS'; Value=$iosCount; Tone='info' },
        @{ Label='Android'; Value=$androidCount; Tone='info' },
        @{ Label='Windows'; Value=$windowsCount; Tone='info' }
    )
    $mamNotes = @('Uygulama koruma ilkelerinin atamalarını düzenli kontrol edin; atanmamış ilkeler koruma sağlamaz.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Uygulama Koruma İlkeleri Raporu' `
        -Subtitle 'iOS / Android / Windows MAM ilkeleri ve atamaları' `
        -BaseName 'Intune_Uygulama_Koruma' `
        -Columns $mamCols -Summary $mamSummary -Notes $mamNotes `
        -BadgeRules @{ Platform = @{ 'iOS' = 'info'; 'Android' = 'info'; 'Windows' = 'info' }; PINRequired = @{ 'True' = 'ok'; 'False' = 'warn' }; DeviceCompliance = @{ 'True' = 'ok'; 'False' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No app protection policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
