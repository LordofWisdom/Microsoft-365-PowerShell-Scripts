function Get-M365AppProtectionPolicy {
    <#
    .SYNOPSIS
        Intune uygulama koruma ilkelerini ve istege bagli atamalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementApps.Read.All'
        Windows ilkeleri yalnizca Graph beta'da bulundugu icin okunmaz; satirda 'Okunamadi' yazar.
    .OUTPUTS
        M365Reports.ReportResult. Summary: IosCount, AndroidCount.
    #>
    [CmdletBinding()]
    param(
        [ValidateSet("iOS","Android","Windows","All")][string]$Platform = "All",
        [switch]$IncludeAssignments
    )
    Clear-M365ReadError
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
    $rows = @()
    $iosCount = 0
    $androidCount = 0

    # Get iOS policies
    if ($Platform -eq "All" -or $Platform -eq "iOS") {
        $iosPolicies = @(Get-M365PlatformPolicies -Kind 'iosManagedAppProtections')
        $iosCount = $iosPolicies.Count
        foreach ($policy in $iosPolicies) {
            $assignments = "Not Retrieved"
            if ($IncludeAssignments) {
                $assignments = Get-M365AppProtectionAssignments -Kind 'iosManagedAppProtections' -PolicyId ([string](Get-M365PropValue $policy 'id'))
            }

            $rows += [PSCustomObject]@{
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

            $rows += [PSCustomObject]@{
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

    # Windows ilkeleri (windowsManagedAppProtections) yalnizca Graph beta'da (Learn ve SDK metadata'si).
    # v1.0 cagrisi hata verir ve onceden tum raporu durduruyordu. Beta kullanilmaz (D-018, D-023);
    # raporda "okunamadi" olarak gorunur.
    if ($Platform -eq "All" -or $Platform -eq "Windows") {
        Write-Host "Windows app protection policies are beta-only in Microsoft Graph; not read." -ForegroundColor Yellow
        $rows += [PSCustomObject]@{
            PolicyName = 'Okunamadı (yalnızca Graph beta)'
            Platform = "Windows"
            CreatedDateTime = $null
            LastModifiedDateTime = $null
            DataBackup = "N/A"
            DeviceCompliance = "N/A"
            PINRequired = "N/A"
            ManagedBrowser = "N/A"
            SaveAsBlocked = "N/A"
            Assignments = 'Okunamadı'
            PolicyId = $null
        }
    }

    Write-Host "Found $($iosCount + $androidCount) app protection policy/policies.`n" -ForegroundColor Green

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ IosCount = $iosCount; AndroidCount = $androidCount })
}
