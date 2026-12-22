<#
====================================================================================
Script Name: 32-Get-IntuneDeviceComplianceReport.ps1
Description: Intune device compliance status and policy adherence report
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
    [ValidateSet("Compliant","NonCompliant","InGracePeriod","All")]
    [string]$ComplianceState = "All",

    [Parameter(Mandatory=$false)]
    [ValidateSet("Windows","iOS","Android","macOS","All")]
    [string]$DeviceOS = "All",

    [Parameter(Mandatory=$false)]
    [switch]$NonCompliantOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 30,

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
Write-Host "Intune Device Compliance Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect
Write-Host "Connecting to Microsoft Graph (Intune)..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementManagedDevices.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve devices
Write-Host "Retrieving Intune managed devices..." -ForegroundColor Cyan
$script:Results = @()
$compliantCount = 0
$nonCompliantCount = 0
$gracePeriodCount = 0

try {
    $devices = @(Get-MgDeviceManagementManagedDevice -All)
    $deviceTotal = $devices.Count

    Write-Host "Found $deviceTotal device(s). Checking compliance...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($device in $devices) {
        $progressCounter++
        if ($deviceTotal -gt 0) {
            Write-Progress -Activity "Processing Devices" -Status "Device $progressCounter of $deviceTotal" -PercentComplete (($progressCounter / $deviceTotal) * 100)
        }

        $deviceCompliance = [string](Get-M365PropValue $device 'ComplianceState')
        # Ad -DeviceOS parametresiyle ayni olmamali: degisken adlari buyuk/kucuk harf duyarsizdir.
        $osName = [string](Get-M365PropValue $device 'OperatingSystem')

        # Count by compliance state
        switch ($deviceCompliance) {
            "compliant" { $compliantCount++ }
            "noncompliant" { $nonCompliantCount++ }
            "inGracePeriod" { $gracePeriodCount++ }
        }

        # Filter by compliance state
        if ($ComplianceState -ne "All") {
            if ($ComplianceState -eq "Compliant" -and $deviceCompliance -ne "compliant") { continue }
            if ($ComplianceState -eq "NonCompliant" -and $deviceCompliance -ne "noncompliant") { continue }
            if ($ComplianceState -eq "InGracePeriod" -and $deviceCompliance -ne "inGracePeriod") { continue }
        }

        if ($NonCompliantOnly -and $deviceCompliance -eq "compliant") { continue }

        # Filter by OS
        if ($DeviceOS -ne "All" -and $osName -ne $DeviceOS) { continue }

        # Calculate days since last sync
        $lastSync = ConvertFrom-M365ServiceTime (Get-M365PropValue $device 'LastSyncDateTime')
        $daysSinceSync = if ($lastSync) {
            (New-TimeSpan -Start $lastSync -End (Get-Date)).Days
        } else {
            $null
        }

        $isInactive = ($null -eq $daysSinceSync -or $daysSinceSync -gt $InactiveDays)

        $obj = [PSCustomObject]@{
            DeviceName = Get-M365PropValue $device 'DeviceName'
            UserPrincipalName = Get-M365PropValue $device 'UserPrincipalName'
            ComplianceState = $deviceCompliance
            OperatingSystem = $osName
            OSVersion = Get-M365PropValue $device 'OsVersion'
            Model = Get-M365PropValue $device 'Model'
            Manufacturer = Get-M365PropValue $device 'Manufacturer'
            SerialNumber = Get-M365PropValue $device 'SerialNumber'
            LastSyncDateTime = $lastSync
            DaysSinceSync = $daysSinceSync
            IsInactive = $isInactive
            EnrollmentDate = Get-M365PropValue $device 'EnrolledDateTime'
            ManagementAgent = Get-M365PropValue $device 'ManagementAgent'
            IsEncrypted = Get-M365PropValue $device 'IsEncrypted'
            IsSupervised = Get-M365PropValue $device 'IsSupervised'
            JailBroken = Get-M365PropValue $device 'JailBroken'
            DeviceId = Get-M365PropValue $device 'Id'
        }

        $script:Results += $obj
    }

    Write-Progress -Activity "Processing Devices" -Completed
}
catch {
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Device Compliance Summary:" -ForegroundColor Green
    Write-Host "  Total Devices: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Compliant: $compliantCount" -ForegroundColor Green
    Write-Host "  Non-Compliant: $nonCompliantCount" -ForegroundColor Red
    Write-Host "  In Grace Period: $gracePeriodCount" -ForegroundColor Yellow
    Write-Host "  Inactive Devices (>$InactiveDays days): $(@($script:Results | Where-Object { $_.IsInactive -eq $true }).Count)" -ForegroundColor Yellow

    # OS breakdown
    Write-Host "`n  Devices by OS:" -ForegroundColor Cyan
    $script:Results | Group-Object OperatingSystem | Sort-Object Count -Descending | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count)" -ForegroundColor White
    }

    if ($nonCompliantCount -gt 0) {
        Write-Host "`nACTION REQUIRED: $nonCompliantCount non-compliant device(s)!" -ForegroundColor Red
    }

    $devCols = @(
        @{ Name='DeviceName'; Label='Cihaz adı' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı' },
        @{ Name='ComplianceState'; Label='Uyumluluk' },
        @{ Name='OperatingSystem'; Label='İşletim sistemi' },
        @{ Name='OSVersion'; Label='Sürüm' },
        @{ Name='Model'; Label='Model' },
        @{ Name='Manufacturer'; Label='Üretici' },
        @{ Name='SerialNumber'; Label='Seri no' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='DaysSinceSync'; Label='Eşitlemeden gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='EnrollmentDate'; Label='Kayıt tarihi' },
        @{ Name='ManagementAgent'; Label='Yönetim aracısı' },
        @{ Name='IsEncrypted'; Label='Şifreli' },
        @{ Name='IsSupervised'; Label='Denetimli' },
        @{ Name='JailBroken'; Label='Jailbreak' },
        @{ Name='DeviceId'; Label='Cihaz kimliği' }
    )
    $devSummary = @(
        @{ Label='Cihaz'; Value=$script:Results.Count },
        @{ Label='Uyumlu'; Value=$compliantCount; Tone='ok' },
        @{ Label='Uyumsuz'; Value=$nonCompliantCount; Tone=$(if ($nonCompliantCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Ek süre'; Value=$gracePeriodCount; Tone='warn' },
        @{ Label='Hareketsiz'; Value=@($script:Results | Where-Object { $_.IsInactive -eq $true }).Count; Tone='warn' }
    )
    $devNotes = @('Uyumsuz ve hareketsiz cihazları düzenli inceleyin; koşullu erişim ilkeleriyle uyumu zorunlu kılın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Intune Cihaz Uyumluluk Raporu' `
        -Subtitle "Uyumluluk durumu, işletim sistemi dağılımı ve eşitleme ($InactiveDays gün eşiği)" `
        -BaseName 'Intune_Cihaz_Uyumluluk' `
        -Columns $devCols -Summary $devSummary -Notes $devNotes `
        -BadgeRules @{ ComplianceState = @{ 'compliant' = 'ok'; 'noncompliant' = 'bad'; 'inGracePeriod' = 'warn'; 'unknown' = 'info'; 'error' = 'bad' }; IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No devices found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
