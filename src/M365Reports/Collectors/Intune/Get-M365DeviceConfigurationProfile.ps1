function Get-M365DeviceConfigurationProfile {
    <#
    .SYNOPSIS
        Intune yapilandirma profillerini ve istege bagli atamalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementConfiguration.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: WindowsCount, OtherCount.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeAssignments
    )
    Clear-M365ReadError
    $rows = @()
    $windowsCount = 0
    $otherCount = 0

    Write-Host "Retrieving Intune configuration profiles..." -ForegroundColor Cyan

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

        $rows += [PSCustomObject]@{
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

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ WindowsCount = $windowsCount; OtherCount = $otherCount })
}
