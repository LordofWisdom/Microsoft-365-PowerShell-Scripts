function Get-M365MobileApp {
    <#
    .SYNOPSIS
        Intune uygulama envanterini ve atama sayilarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'DeviceManagementApps.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: AssignedCount, UnassignedCount, UnreadCount.
    #>
    [CmdletBinding()]
    param()
    Clear-M365ReadError
    # Retrieve managed apps
    Write-Host "Retrieving Intune managed apps..." -ForegroundColor Cyan
    $rows = @()
    $assignedCount = 0
    $unassignedCount = 0
    $unreadCount = 0

    $apps = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps')
    $appTotal = $apps.Count

    Write-Host "Found $appTotal app(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($app in $apps) {
        $progressCounter++
        if ($appTotal -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $appTotal" -PercentComplete (($progressCounter / $appTotal) * 100)
        }

        $odataType = [string](Get-M365PropValue $app '@odata.type')
        $appType = if ($odataType) { $odataType -replace '^#microsoft\.graph\.', '' } else { 'unknown' }

        # v1.0 mobileApp'ta 'isAssigned' yok (yalnizca beta). Atamalar uygulama basina okunur;
        # listede $expand=assignments kullanimi kaldirildi (Learn: mobileApp, mobileAppAssignment-list).
        $appId = [string](Get-M365PropValue $app 'id')
        $isAssigned = 'Okunamadı'
        $assignmentCount = $null
        try {
            $assignmentCount = @(Get-M365GraphAll -Uri "https://graph.microsoft.com/v1.0/deviceAppManagement/mobileApps/$appId/assignments").Count
            $isAssigned = $assignmentCount -gt 0
            if ($isAssigned) { $assignedCount++ } else { $unassignedCount++ }
        }
        catch {
            $unreadCount++
            Add-M365ReadError -Source 'Uygulama atamaları (mobileApps/assignments)' -Message $_.Exception.Message
        }

        $obj = [PSCustomObject]@{
            AppName = Get-M365PropValue $app 'displayName'
            AppType = $appType
            Publisher = Get-M365PropValue $app 'publisher'
            CreatedDateTime = Get-M365PropValue $app 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $app 'lastModifiedDateTime'
            IsAssigned = $isAssigned
            AssignmentCount = $assignmentCount
            AppId = Get-M365PropValue $app 'id'
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Apps" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ AssignedCount = $assignedCount; UnassignedCount = $unassignedCount; UnreadCount = $unreadCount })
}
