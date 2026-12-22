function Get-M365HybridIdentity {
    <#
    .SYNOPSIS
        Dizin esitleme durumunu, esitlenen nesneleri ve esitleme hatalarini toplar.
    .DESCRIPTION
        Acik bir Microsoft Graph oturumu gerekir:
        Connect-M365GraphService -Scopes 'Directory.Read.All','Organization.Read.All'
        Ana kaynak okunamazsa hata firlatir; okunamayan yan kaynaklar ReadErrors alanindadir.
    .OUTPUTS
        M365Reports.ReportResult. Summary: SyncErrorCount, SyncSuccessCount, UsersFailed, GroupsFailed, DirectorySyncEnabled, LastDirSyncTime.
    #>
    [CmdletBinding()]
    param(
        [switch]$ErrorsOnly,
        [switch]$IncludeSyncDetails,
        [ValidateRange(1, 3650)]
        [int]$DaysBack = 7
    )
    Clear-M365ReadError
    $rows = New-Object System.Collections.Generic.List[object]
    $syncErrorCount = 0
    $syncSuccessCount = 0
    $usersFailed = $false
    $groupsFailed = $false
    $directorySyncEnabled = $false
    $lastDirSyncTime = $null

    Write-Host "Retrieving Entra ID Connect sync status..." -ForegroundColor Cyan

    function Get-M365SyncErrorText {
        param($Object)
        $errors = @(Get-M365PropValue $Object 'OnPremisesProvisioningErrors' | Where-Object { $null -ne $_ })
        if ($errors.Count -eq 0) { return "" }
        # Learn onPremisesProvisioningError: category, occurredDateTime, propertyCausingError, value.
        # Bilinmeyen bir hata da "hatasiz" sayilmasin diye bos alanlar yerine genel bir metin yazilir.
        return (@($errors | ForEach-Object {
            $category = Get-M365PropValue $_ 'Category'
            $property = Get-M365PropValue $_ 'PropertyCausingError'
            $value = Get-M365PropValue $_ 'Value'
            $text = if ($category) { [string]$category } else { 'Bilinmeyen eşitleme hatası' }
            if ($property) { $text += " - $property" }
            if ($value) { $text += ": $value" }
            $text
        })) -join "; "
    }

    # Get organization details for directory sync info
    $org = @(Get-MgOrganization -ErrorAction Stop) | Select-Object -First 1

    if ($org) {
        $syncValue = Get-M365PropValue $org 'OnPremisesSyncEnabled'
        $directorySyncEnabled = [bool]$syncValue
        $lastDirSyncTime = Get-M365PropValue $org 'OnPremisesLastSyncDateTime'

        Write-Host "Directory Sync Enabled: $directorySyncEnabled" -ForegroundColor $(if ($directorySyncEnabled) { "Green" } else { "Yellow" })

        if ($directorySyncEnabled) {
            Write-Host "Last Sync Time: $lastDirSyncTime`n" -ForegroundColor Green

            # Get on-premises synced objects
            Write-Host "Retrieving synced objects..." -ForegroundColor Cyan

            # Graph $select verilmezse kullanicida onPremises* alanlarini dondurmez (Learn: user-list).
            $userProperties = @('Id', 'DisplayName', 'UserPrincipalName', 'OnPremisesSyncEnabled', 'OnPremisesLastSyncDateTime', 'OnPremisesProvisioningErrors', 'OnPremisesDomainName', 'OnPremisesSamAccountName', 'OnPremisesDistinguishedName', 'OnPremisesImmutableId')
            $syncedUsers = @(Invoke-M365Read -Source 'Eşitlenen kullanıcılar (onPremisesSyncEnabled)' -Failed ([ref]$usersFailed) -ScriptBlock { Get-MgUser -Filter "onPremisesSyncEnabled eq true" -All -Property $userProperties })
            $syncedGroups = @(Invoke-M365Read -Source 'Eşitlenen gruplar (onPremisesSyncEnabled)' -Failed ([ref]$groupsFailed) -ScriptBlock { Get-MgGroup -Filter "onPremisesSyncEnabled eq true" -All })
            $userTotal = $syncedUsers.Count

            Write-Host "Found $userTotal synced users" -ForegroundColor White
            Write-Host "Found $($syncedGroups.Count) synced groups`n" -ForegroundColor White

            # Process synced users
            $progressCounter = 0
            $startDate = (Get-Date).AddDays(-$DaysBack)

            foreach ($user in $syncedUsers) {
                $progressCounter++

                if ($progressCounter % 100 -eq 0 -and $userTotal -gt 0) {
                    Write-Progress -Activity "Processing Synced Users" -Status "User $progressCounter of $userTotal" -PercentComplete (($progressCounter / $userTotal) * 100)
                }

                $syncErrors = Get-M365SyncErrorText -Object $user
                $hasSyncError = -not [string]::IsNullOrWhiteSpace($syncErrors)

                if ($hasSyncError) { $syncErrorCount++ } else { $syncSuccessCount++ }

                if ($ErrorsOnly -and -not $hasSyncError) {
                    continue
                }

                $lastSyncTime = ConvertFrom-M365ServiceTime (Get-M365PropValue $user 'OnPremisesLastSyncDateTime')
                # Hatali nesne -DaysBack disinda kalsa da listelenir; yoksa kartta sayilir ama satiri gorunmez.
                if (-not $hasSyncError -and $lastSyncTime -and $lastSyncTime -lt $startDate) {
                    continue
                }

                $rows.Add([PSCustomObject]@{
                    ObjectType = "User"
                    DisplayName = Get-M365PropValue $user 'DisplayName'
                    UserPrincipalName = Get-M365PropValue $user 'UserPrincipalName'
                    OnPremisesSyncEnabled = Get-M365PropValue $user 'OnPremisesSyncEnabled'
                    LastSyncDateTime = $lastSyncTime
                    HasSyncError = $hasSyncError
                    SyncErrors = $syncErrors
                    OnPremisesDomainName = Get-M365PropValue $user 'OnPremisesDomainName'
                    OnPremisesSamAccountName = Get-M365PropValue $user 'OnPremisesSamAccountName'
                    OnPremisesDistinguishedName = Get-M365PropValue $user 'OnPremisesDistinguishedName'
                    ImmutableId = Get-M365PropValue $user 'OnPremisesImmutableId'
                })
            }

            Write-Progress -Activity "Processing Synced Users" -Completed

            # Hatali gruplar her zaman, hatasiz gruplar yalnizca -IncludeSyncDetails ile listelenir.
            if ($syncedGroups.Count -gt 0) {
                Write-Host "Processing synced groups..." -ForegroundColor Cyan

                foreach ($group in $syncedGroups) {
                    $syncErrors = Get-M365SyncErrorText -Object $group
                    $hasSyncError = -not [string]::IsNullOrWhiteSpace($syncErrors)
                    if ($hasSyncError) { $syncErrorCount++ } else { $syncSuccessCount++ }

                    if (-not $hasSyncError -and ($ErrorsOnly -or -not $IncludeSyncDetails)) {
                        continue
                    }

                    $rows.Add([PSCustomObject]@{
                        ObjectType = "Group"
                        DisplayName = Get-M365PropValue $group 'DisplayName'
                        UserPrincipalName = "N/A"
                        OnPremisesSyncEnabled = Get-M365PropValue $group 'OnPremisesSyncEnabled'
                        LastSyncDateTime = Get-M365PropValue $group 'OnPremisesLastSyncDateTime'
                        HasSyncError = $hasSyncError
                        SyncErrors = $syncErrors
                        OnPremisesDomainName = Get-M365PropValue $group 'OnPremisesDomainName'
                        OnPremisesSamAccountName = Get-M365PropValue $group 'OnPremisesSamAccountName'
                        OnPremisesDistinguishedName = Get-M365PropValue $group 'OnPremisesDistinguishedName'
                        ImmutableId = Get-M365PropValue $group 'OnPremisesSecurityIdentifier'
                    })
                }
            }
        }
        else {
            Write-Host "Directory synchronization is not enabled for this tenant.`n" -ForegroundColor Yellow
            $rows.Add([PSCustomObject]@{
                ObjectType = "DirectorySync"
                DisplayName = "Kiracı"
                UserPrincipalName = "N/A"
                OnPremisesSyncEnabled = $false
                LastSyncDateTime = $null
                HasSyncError = $false
                SyncErrors = "Directory synchronization is not enabled"
                OnPremisesDomainName = "N/A"
                OnPremisesSamAccountName = "N/A"
                OnPremisesDistinguishedName = "N/A"
                ImmutableId = "N/A"
            })
        }
    }

    $notes = @(
        'Eşitleme hatalarını Entra Connect Health ve Synchronization Service Manager üzerinden inceleyin.',
        "Hatasız kullanıcılardan yalnızca son $DaysBack gün içinde eşitlenenler listelenir (-DaysBack ile artırılabilir). Eşitleme hatası olan kullanıcı ve gruplar her zaman listelenir.",
        'Hatasız gruplar yalnızca -IncludeSyncDetails ile listelenir.'
    )

    return New-M365ReportResult -Rows $rows.ToArray() `
        -Summary ([ordered]@{ SyncErrorCount = $syncErrorCount; SyncSuccessCount = $syncSuccessCount; UsersFailed = $usersFailed; GroupsFailed = $groupsFailed; DirectorySyncEnabled = $directorySyncEnabled; LastDirSyncTime = $lastDirSyncTime }) `
        -Notes $notes
}
