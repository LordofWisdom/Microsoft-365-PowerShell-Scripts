<#
====================================================================================
Script Name: 44-Get-IntuneConfigurationProfilesReport.ps1
Description: Intune device configuration profiles inventory report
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

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Intune Configuration Profiles Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementConfiguration.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$windowsCount = 0
$otherCount = 0

Write-Host "Retrieving Intune configuration profiles..." -ForegroundColor Cyan

try {
    $profiles = @(Get-MgDeviceManagementDeviceConfiguration -All -ErrorAction Stop)
    $profileTotal = $profiles.Count
    Write-Host "Found $profileTotal configuration profile(s). Processing...`n" -ForegroundColor Green

    foreach ($configProfile in $profiles) {
        $odataType = [string](Get-M365GraphField $configProfile '@odata.type')
        $profileType = if ($odataType) { $odataType -replace '^#microsoft\.graph\.', '' } else { 'unknown' }

        if ($profileType -like 'windows*') { $windowsCount++ } else { $otherCount++ }

        $assignmentCount = $null
        $assignments = "Not Retrieved"
        if ($IncludeAssignments) {
            try {
                $profileId = [string](Get-M365PropValue $configProfile 'Id')
                $assignFailed = $false
                $assign = @(Invoke-M365Read -Source 'Yapılandırma profili atamaları' -Failed ([ref]$assignFailed) -ScriptBlock { Get-MgDeviceManagementDeviceConfigurationAssignment -DeviceConfigurationId $profileId })
                if (-not $assignFailed) { $assignmentCount = $assign.Count }
                $targets = @()
                foreach ($a in $assign) {
                    $target = Get-M365PropValue $a 'Target'
                    $groupId = Get-M365GraphField $target 'groupId'
                    $targetType = [string](Get-M365GraphField $target '@odata.type')
                    if ($groupId -and $targetType -like '*exclusionGroup*') { $targets += "Hariç: $groupId" }
                    elseif ($groupId) { $targets += $groupId }
                    elseif ($targetType) { $targets += ($targetType -replace '^#microsoft\.graph\.', '') }
                }
                $assignments = if ($assignFailed) { 'Okunamadı' } elseif ($targets.Count -gt 0) { $targets -join "; " } else { "None" }
            }
            catch {
                $assignments = 'Okunamadı'
                Add-M365ReadError -Source 'Yapılandırma profili atamaları' -Message $_.Exception.Message
            }
        }

        $script:Results += [PSCustomObject]@{
            ProfileName = Get-M365PropValue $configProfile 'DisplayName'
            ProfileType = $profileType
            Description = Get-M365PropValue $configProfile 'Description'
            CreatedDateTime = Get-M365PropValue $configProfile 'CreatedDateTime'
            LastModifiedDateTime = Get-M365PropValue $configProfile 'LastModifiedDateTime'
            Version = Get-M365PropValue $configProfile 'Version'
            AssignmentCount = $assignmentCount
            Assignments = $assignments
            ProfileId = Get-M365PropValue $configProfile 'Id'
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
    Write-Host "Configuration Profiles Summary:" -ForegroundColor Green
    Write-Host "  Total Profiles: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Windows Profiles: $windowsCount" -ForegroundColor White
    Write-Host "  Other Profiles: $otherCount" -ForegroundColor White

    $profCols = @(
        @{ Name='ProfileName'; Label='Profil adı' },
        @{ Name='ProfileType'; Label='Tür' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='Version'; Label='Sürüm' },
        @{ Name='AssignmentCount'; Label='Atama sayısı' },
        @{ Name='Assignments'; Label='Atamalar' },
        @{ Name='ProfileId'; Label='Profil kimliği' }
    )
    $profSummary = @(
        @{ Label='Profil'; Value=$script:Results.Count },
        @{ Label='Windows'; Value=$windowsCount; Tone='info' },
        @{ Label='Diğer'; Value=$otherCount; Tone='info' }
    )
    $profNotes = @(
        'Yapılandırma profilleri cihaz ayarlarını merkezi olarak yönetir; atanmamış profiller etkisizdir.',
        'Atama sayıları yalnızca -IncludeAssignments ile toplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Yapılandırma Profilleri Raporu' `
        -Subtitle 'Cihaz yapılandırma profilleri, türleri ve atamaları' `
        -BaseName 'Intune_Yapilandirma_Profilleri' `
        -Columns $profCols -Summary $profSummary -Notes $profNotes `
        -BadgeRules @{ AssignmentCount = @{ '0' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No configuration profiles found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
