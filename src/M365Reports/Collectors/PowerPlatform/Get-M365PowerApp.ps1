function Get-M365PowerApp {
    <#
    .SYNOPSIS
        Power Apps uygulamalarini ve istege bagli paylasimlarini toplar.
    .DESCRIPTION
        Acik bir Power Platform oturumu gerekir (yalnizca Windows PowerShell 5.1): Connect-M365PowerPlatform
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: CanvasCount, ModelDrivenCount, TenantWideCount.
    #>
    [CmdletBinding()]
    param(
        [string]$EnvironmentName,
        [ValidateSet("Canvas","ModelDriven","SharePoint","All")][string]$AppType = "All",
        [switch]$PublishedOnly,
        [switch]$IncludeSharedUsers
    )
    Clear-M365ReadError
    # Retrieve apps
    Write-Host "Retrieving Power Apps..." -ForegroundColor Cyan
    $rows = @()
    $canvasCount = 0
    $modelDrivenCount = 0
    $tenantWideCount = 0

    if ($EnvironmentName) {
        $apps = @(Get-AdminPowerApp -EnvironmentName $EnvironmentName)
    }
    else {
        $environments = @(Get-AdminPowerAppEnvironment)
        $collected = New-Object System.Collections.ArrayList

        foreach ($environment in $environments) {
            $envId = [string](Get-M365PropValue $environment 'EnvironmentName')
            Write-Host "Scanning environment: $($environment.DisplayName)" -ForegroundColor Cyan
            $envApps = @(Invoke-M365Read -Source 'Ortam uygulamaları (Get-AdminPowerApp)' -ScriptBlock { Get-AdminPowerApp -EnvironmentName $envId })
            foreach ($a in $envApps) { $null = $collected.Add($a) }
        }
        $apps = @($collected)
    }

    $appTotal = $apps.Count
    Write-Host "Found $appTotal app(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($app in $apps) {
        $progressCounter++
        if ($appTotal -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $appTotal" -PercentComplete (($progressCounter / $appTotal) * 100)
        }

        # Determine app type
        $appTypeValue = [string](Get-M365PropPath $app 'Internal.properties.appType')
        if (-not $appTypeValue) { $appTypeValue = [string](Get-M365PropValue $app 'AppType') }
        if (-not $appTypeValue) { $appTypeValue = "Unknown" }

        # Count by type
        if ($appTypeValue -like "*Canvas*") {
            $canvasCount++
        }
        elseif ($appTypeValue -like "*ModelDriven*") {
            $modelDrivenCount++
        }

        # Filter by type
        if ($AppType -ne "All") {
            if ($AppType -eq "Canvas" -and $appTypeValue -notlike "*Canvas*") { continue }
            if ($AppType -eq "ModelDriven" -and $appTypeValue -notlike "*ModelDriven*") { continue }
            if ($AppType -eq "SharePoint" -and $appTypeValue -notlike "*SharePoint*") { continue }
        }

        # Check published status
        # Yanitta yayin durumu yoksa "yayinlanmadi" denmez; alan bos kalir.
        $lifeCycle = [string](Get-M365PropPath $app 'Internal.properties.lifeCycleId')
        $isPublished = if ($lifeCycle) { $lifeCycle -eq "Published" } else { $null }
        if ($PublishedOnly -and $isPublished -eq $false) { continue }

        # Get shared users if requested
        $sharedUsers = "Not Retrieved"
        $sharedCount = $null
        if ($IncludeSharedUsers) {
            try {
                $appId = [string](Get-M365PropValue $app 'AppName')
                $envId = [string](Get-M365PropValue $app 'EnvironmentName')
                $sharedFailed = $false
                $permissions = @(Invoke-M365Read -Source 'Uygulama paylaşım izinleri (Get-AdminPowerAppRoleAssignment)' -Failed ([ref]$sharedFailed) -ScriptBlock { Get-AdminPowerAppRoleAssignment -AppName $appId -EnvironmentName $envId })
                if ($sharedFailed) {
                    $sharedUsers = 'Okunamadı'
                }
                elseif ($permissions.Count -gt 0) {
                    $sharedCount = $permissions.Count
                    $userList = @()
                    foreach ($perm in $permissions) {
                        # Kiraci geneli paylasimda modul adi $null doner; satir atlanirsa en genis paylasim gizlenir.
                        $principalType = [string](Get-M365PropValue $perm 'PrincipalType')
                        $pn = [string](Get-M365PropValue $perm 'PrincipalDisplayName')
                        if (-not $pn) { $pn = [string](Get-M365PropValue $perm 'PrincipalObjectId') }
                        if ($principalType -eq 'Tenant') { $userList += 'Tüm kiracı (herkes)'; $tenantWideCount++ }
                        elseif ($principalType -eq 'Group') { $userList += "$pn (grup)" }
                        elseif ($pn) { $userList += $pn }
                    }
                    $sharedUsers = $userList -join "; "
                }
                else {
                    $sharedCount = 0
                    $sharedUsers = "None"
                }
            }
            catch {
                $sharedUsers = 'Okunamadı'
                Add-M365ReadError -Source 'Uygulama paylaşım izinleri (Get-AdminPowerAppRoleAssignment)' -Message $_.Exception.Message
            }
        }

        # Parse connections
        $connections = @()
        $connRefs = Get-M365PropPath $app 'Internal.properties.connectionReferences'
        if ($connRefs) {
            foreach ($conn in $connRefs.PSObject.Properties) {
                $dn = Get-M365PropValue $conn.Value 'displayName'
                if ($dn) { $connections += $dn }
            }
        }
        $connectionsStr = if ($connections.Count -gt 0) { $connections -join "; " } else { "None" }

        $obj = [PSCustomObject]@{
            AppName = Get-M365PropValue $app 'DisplayName'
            AppId = Get-M365PropValue $app 'AppName'
            Environment = Get-M365PropValue $app 'EnvironmentName'
            AppType = $appTypeValue
            Owner = Get-M365PropPath $app 'Owner.DisplayName'
            OwnerEmail = Get-M365PropPath $app 'Owner.Email'
            CreatedTime = Get-M365PropValue $app 'CreatedTime'
            LastModifiedTime = Get-M365PropValue $app 'LastModifiedTime'
            Published = $isPublished
            SharedWithCount = $sharedCount
            SharedWithUsers = $sharedUsers
            Connections = $connectionsStr
            AppVersion = Get-M365PropPath $app 'Internal.properties.appVersion'
            Description = Get-M365PropPath $app 'Internal.properties.description'
        }

        $rows += $obj
    }

    Write-Progress -Activity "Processing Apps" -Completed

    return New-M365ReportResult -Rows $rows -Summary ([ordered]@{ CanvasCount = $canvasCount; ModelDrivenCount = $modelDrivenCount; TenantWideCount = $tenantWideCount })
}
