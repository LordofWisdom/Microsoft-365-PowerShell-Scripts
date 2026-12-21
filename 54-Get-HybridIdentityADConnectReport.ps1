<#
====================================================================================
Script Name: 54-Get-HybridIdentityADConnectReport.ps1
Description: Entra ID Connect sync status and hybrid identity configuration report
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
    [switch]$ErrorsOnly,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeSyncDetails,

    [Parameter(Mandatory=$false)]
    [ValidateRange(1, 3650)]
    [int]$DaysBack = 7,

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
Write-Host "Hybrid Identity & Entra ID Connect Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.DirectoryManagement","Microsoft.Graph.Users","Microsoft.Graph.Groups")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Directory.Read.All','Organization.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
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

try {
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

                $lastSyncTime = Get-M365PropValue $user 'OnPremisesLastSyncDateTime'
                # Hatali nesne -DaysBack disinda kalsa da listelenir; yoksa kartta sayilir ama satiri gorunmez.
                if (-not $hasSyncError -and $lastSyncTime -and $lastSyncTime -lt $startDate) {
                    continue
                }

                $script:Results += [PSCustomObject]@{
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
                }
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

                    $script:Results += [PSCustomObject]@{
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
                    }
                }
            }
        }
        else {
            Write-Host "Directory synchronization is not enabled for this tenant.`n" -ForegroundColor Yellow
            $script:Results += [PSCustomObject]@{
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
            }
        }
    }
}
catch {
    Write-Host "Error retrieving AD Connect data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving AD Connect data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Hybrid Identity Summary:" -ForegroundColor Green
    Write-Host "  Directory Sync Enabled: $directorySyncEnabled" -ForegroundColor White
    Write-Host "  Last Sync Time: $lastDirSyncTime" -ForegroundColor White
    Write-Host "  Total Synced Objects: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Objects with Sync Errors: $syncErrorCount" -ForegroundColor Red
    Write-Host "  Successfully Synced: $syncSuccessCount" -ForegroundColor Green

    if ($syncErrorCount -gt 0) {
        Write-Host "`nWARNING: Sync errors detected. Review immediately.`n" -ForegroundColor Red
    }

    $hybridCols = @(
        @{ Name='ObjectType'; Label='Nesne türü' },
        @{ Name='DisplayName'; Label='Ad' },
        @{ Name='UserPrincipalName'; Label='UPN' },
        @{ Name='OnPremisesSyncEnabled'; Label='Eşitleme etkin' },
        @{ Name='LastSyncDateTime'; Label='Son eşitleme' },
        @{ Name='HasSyncError'; Label='Eşitleme hatası' },
        @{ Name='SyncErrors'; Label='Hatalar' },
        @{ Name='OnPremisesDomainName'; Label='Alan adı' },
        @{ Name='OnPremisesSamAccountName'; Label='SAM hesabı' },
        @{ Name='OnPremisesDistinguishedName'; Label='DN' },
        @{ Name='ImmutableId'; Label='Immutable ID' }
    )
    $hybridSummary = @(
        @{ Label='Eşitleme etkin'; Value=$directorySyncEnabled; Tone=$(if ($directorySyncEnabled) { 'ok' } else { 'warn' }) },
        @{ Label='Son eşitleme'; Value=$(if ($lastDirSyncTime) { ([datetime]$lastDirSyncTime).ToString('dd.MM.yyyy HH:mm') } else { 'N/A' }); Tone='info' },
        @{ Label='Nesne'; Value=$script:Results.Count },
        @{ Label='Hatalı'; Value=$(if ($syncErrorCount -eq 0 -and ($usersFailed -or $groupsFailed)) { 'Okunamadı' } else { $syncErrorCount }); Tone=$(if ($syncErrorCount -gt 0) { 'bad' } elseif ($usersFailed -or $groupsFailed) { 'warn' } else { 'ok' }) }
    )
    $hybridNotes = @(
        'Eşitleme hatalarını Entra Connect Health ve Synchronization Service Manager üzerinden inceleyin.',
        "Hatasız kullanıcılardan yalnızca son $DaysBack gün içinde eşitlenenler listelenir (-DaysBack ile artırılabilir). Eşitleme hatası olan kullanıcı ve gruplar her zaman listelenir.",
        'Hatasız gruplar yalnızca -IncludeSyncDetails ile listelenir.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Hibrit Kimlik ve Entra ID Connect Raporu' `
        -Subtitle 'Dizin eşitleme durumu ve eşitlenen nesneler' `
        -BaseName 'Hibrit_Kimlik_EntraConnect' `
        -Columns $hybridCols -Summary $hybridSummary -Notes $hybridNotes `
        -BadgeRules @{ HasSyncError = @{ 'True' = 'bad'; 'False' = 'ok' }; ObjectType = @{ 'User' = 'info'; 'Group' = 'info'; 'DirectorySync' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No objects match the selected criteria (use -DaysBack to widen the window)." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
