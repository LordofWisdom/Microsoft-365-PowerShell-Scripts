<#
====================================================================================
Script Name: 45-Get-MobileDeviceManagementReport.ps1
Description: Intune/MDM cihaz sahipliği, kayıt türü ve yönetim aracısı raporu
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.DeviceManagement modülü
• Graph izni: DeviceManagementManagedDevices.Read.All

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Cihaz sahipliği filtresi")]
    [ValidateSet("All","company","personal")]
    [string]$OwnerType = "All",

    [Parameter(Mandatory=$false, HelpMessage="Yönetim aracısı filtresi")]
    [ValidateSet("All","mdm","eas")]
    [string]$ManagementAgent = "All",

    [Parameter(Mandatory=$false, HelpMessage="Bu günden uzun süredir eşitlenmeyenleri hareketsiz say")]
    [ValidateRange(1, 365)]
    [int]$StaleDays = 30,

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
Write-Host "Mobile Device Management (MDM) Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.DeviceManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph (Intune)..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('DeviceManagementManagedDevices.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving managed devices..." -ForegroundColor Cyan
$script:Results = @()
$staleDate = (Get-Date).AddDays(-$StaleDays)

try {
    $devices = @(Get-MgDeviceManagementManagedDevice -All)
    Write-Host "Found $($devices.Count) managed device(s).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($device in $devices) {
        $progressCounter++
        if ($devices.Count -gt 0) {
            Write-Progress -Activity "Processing Devices" -Status "Device $progressCounter of $($devices.Count)" -PercentComplete (($progressCounter / $devices.Count) * 100)
        }

        $owner = [string](Get-M365PropValue $device 'ManagedDeviceOwnerType')
        $agent = [string](Get-M365PropValue $device 'ManagementAgent')

        if ($OwnerType -ne "All" -and $owner -ne $OwnerType) { continue }
        if ($ManagementAgent -ne "All" -and $agent -ne $ManagementAgent) { continue }

        $lastSync = ConvertFrom-M365ServiceTime (Get-M365PropValue $device 'LastSyncDateTime')
        $daysSinceSync = $null
        if ($lastSync) {
            try { $daysSinceSync = (New-TimeSpan -Start ([datetime]$lastSync) -End (Get-Date)).Days } catch { $daysSinceSync = $null }
        }
        $isStale = ($lastSync -and ([datetime]$lastSync -lt $staleDate))

        $script:Results += [PSCustomObject]@{
            DeviceName = Get-M365PropValue $device 'DeviceName'
            UserPrincipalName = Get-M365PropValue $device 'UserPrincipalName'
            OperatingSystem = Get-M365PropValue $device 'OperatingSystem'
            OSVersion = Get-M365PropValue $device 'OsVersion'
            OwnerType = $owner
            EnrollmentType = Get-M365PropValue $device 'DeviceEnrollmentType'
            ManagementAgent = $agent
            ComplianceState = Get-M365PropValue $device 'ComplianceState'
            IsEncrypted = Get-M365PropValue $device 'IsEncrypted'
            IsSupervised = Get-M365PropValue $device 'IsSupervised'
            JailBroken = Get-M365PropValue $device 'JailBroken'
            EnrolledDateTime = Get-M365PropValue $device 'EnrolledDateTime'
            LastSyncDateTime = $lastSync
            DaysSinceSync = $daysSinceSync
            IsStale = $isStale
            Model = Get-M365PropValue $device 'Model'
            Manufacturer = Get-M365PropValue $device 'Manufacturer'
            SerialNumber = Get-M365PropValue $device 'SerialNumber'
            DeviceId = Get-M365PropValue $device 'Id'
        }
    }

    Write-Progress -Activity "Processing Devices" -Completed
}
catch {
    Write-Host "Error retrieving devices: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving devices: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $companyCount = @($script:Results | Where-Object { $_.OwnerType -eq 'company' }).Count
    $personalCount = @($script:Results | Where-Object { $_.OwnerType -eq 'personal' }).Count
    $staleCount = @($script:Results | Where-Object { $_.IsStale -eq $true }).Count
    $unencrypted = @($script:Results | Where-Object { $_.IsEncrypted -eq $false }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "MDM Summary:" -ForegroundColor Green
    Write-Host "  Total Devices: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Company-owned: $companyCount" -ForegroundColor White
    Write-Host "  Personal: $personalCount" -ForegroundColor Yellow
    Write-Host "  Stale (>$StaleDays days): $staleCount" -ForegroundColor Yellow
    Write-Host "  Unencrypted: $unencrypted" -ForegroundColor Red

    $mdmCols = @(
        @{ Name='DeviceName'; Label='Cihaz adı' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı' },
        @{ Name='OperatingSystem'; Label='İşletim sistemi' },
        @{ Name='OSVersion'; Label='Sürüm' },
        @{ Name='OwnerType'; Label='Sahiplik' },
        @{ Name='EnrollmentType'; Label='Kayıt türü' },
        @{ Name='ManagementAgent'; Label='Yönetim aracısı' },
        @{ Name='ComplianceState'; Label='Uyumluluk' },
        @{ Name='IsEncrypted'; Label='Şifreli' },
        @{ Name='IsSupervised'; Label='Denetimli' },
        @{ Name='JailBroken'; Label='Jailbreak' },
        @{ Name='EnrolledDateTime'; Label='Kayıt tarihi' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='DaysSinceSync'; Label='Eşitlemeden gün' },
        @{ Name='IsStale'; Label='Hareketsiz' },
        @{ Name='Model'; Label='Model' },
        @{ Name='Manufacturer'; Label='Üretici' },
        @{ Name='SerialNumber'; Label='Seri no' },
        @{ Name='DeviceId'; Label='Cihaz kimliği' }
    )
    $mdmSummary = @(
        @{ Label='Cihaz'; Value=$script:Results.Count },
        @{ Label='Kurumsal'; Value=$companyCount; Tone='ok' },
        @{ Label='Kişisel'; Value=$personalCount; Tone='warn' },
        @{ Label='Hareketsiz'; Value=$staleCount; Tone='warn' },
        @{ Label='Şifresiz'; Value=$unencrypted; Tone=$(if ($unencrypted -gt 0) { 'bad' } else { 'ok' }) }
    )
    $mdmNotes = @(
        'Kişisel (BYOD) cihazlarda şirket verisi için uygulama koruma ilkeleri uygulayın.',
        "Hareketsiz cihazlar ($StaleDays günden uzun eşitlenmeyen) kayıttan düşürülmeyi veya kullanıcıyla iletişimi gerektirebilir.",
        'Şifrelenmemiş cihazlar uyumluluk ihlali sayılır; BitLocker/FileVault ilkeleriyle zorunlu kılın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Mobil Cihaz Yönetimi (MDM) Raporu' `
        -Subtitle 'Sahiplik, kayıt türü, uyumluluk ve eşitleme durumu' `
        -BaseName 'MDM_Cihaz_Raporu' `
        -Columns $mdmCols -Summary $mdmSummary -Notes $mdmNotes `
        -BadgeRules @{
            OwnerType = @{ 'company' = 'ok'; 'personal' = 'warn' }
            ComplianceState = @{ 'compliant' = 'ok'; 'noncompliant' = 'bad'; 'inGracePeriod' = 'warn' }
            IsEncrypted = @{ 'True' = 'ok'; 'False' = 'bad' }
            IsStale = @{ 'True' = 'warn'; 'False' = 'ok' }
        } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No managed devices found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
