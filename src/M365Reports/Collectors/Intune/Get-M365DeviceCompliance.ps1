function Get-M365DeviceCompliance {
    <#
    .SYNOPSIS
        Intune cihazlarinin uyumluluk ve esitleme durumunu toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementManagedDevices.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: CompliantCount, NonCompliantCount, GracePeriodCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("Compliant","NonCompliant","InGracePeriod","All")][string]$ComplianceState = "All",
        [ValidateSet("Windows","iOS","Android","macOS","All")][string]$DeviceOS = "All",
        [switch]$NonCompliantOnly,
        [ValidateRange(1, 3650)][int]$InactiveDays = 30
    )
    Clear-M365ReadError
    # Retrieve devices
    Write-Host "Retrieving Intune managed devices..." -ForegroundColor Cyan
    $rows = @()
    $compliantCount = 0
    $nonCompliantCount = 0
    $gracePeriodCount = 0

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

        $rows += $obj
    }

    Write-Progress -Activity "Processing Devices" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ CompliantCount = $compliantCount; NonCompliantCount = $nonCompliantCount; GracePeriodCount = $gracePeriodCount })
}
