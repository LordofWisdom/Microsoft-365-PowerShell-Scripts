function Get-M365ManagedDevice {
    <#
    .SYNOPSIS
        Yonetilen cihazlarin sahiplik, kayit ve esitleme bilgilerini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementManagedDevices.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("All","company","personal")][string]$OwnerType = "All",
        [ValidateSet("All","mdm","eas")][string]$ManagementAgent = "All",
        [ValidateRange(1, 365)][int]$StaleDays = 30
    )
    Clear-M365ReadError
    Write-Host "Retrieving managed devices..." -ForegroundColor Cyan
    $rows = @()
    $staleDate = (Get-Date).AddDays(-$StaleDays)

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

        $rows += [PSCustomObject]@{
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

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{})
}
