<#
====================================================================================
Script Name: 52-Get-AzureADAppRegistrationsReport.ps1
Description: Microsoft Entra ID application registrations and credentials report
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
    [switch]$ExpiringCredentialsOnly,

    [Parameter(Mandatory=$false)]
    [ValidateRange(0, 3650)]
    [int]$ExpiringInDays = 30,

    [Parameter(Mandatory=$false)]
    [switch]$IncludePermissions,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedAppsOnly,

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
Write-Host "Microsoft Entra ID Application Registrations Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Applications")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Application.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$expiringCount = 0
$expiredCount = 0
$orphanedCount = 0
$totalApps = 0

function Get-M365OwnerName {
    param($Owner)
    $addl = Get-M365PropValue $Owner 'AdditionalProperties'
    $upn = $null
    $display = $null
    if ($addl) {
        if ($addl -is [System.Collections.IDictionary]) {
            $upn = $addl['userPrincipalName']
            $display = $addl['displayName']
        }
        else {
            $upn = Get-M365PropValue $addl 'userPrincipalName'
            $display = Get-M365PropValue $addl 'displayName'
        }
    }
    if ($upn) { return $upn }
    if ($display) { return $display }
    return [string](Get-M365PropValue $Owner 'Id')
}

Write-Host "Retrieving Entra ID app registrations..." -ForegroundColor Cyan

try {
    $apps = @(Get-MgApplication -All -ErrorAction Stop)
    $totalApps = $apps.Count

    Write-Host "Found $totalApps app registration(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0
    $thresholdDate = (Get-Date).AddDays($ExpiringInDays)

    foreach ($app in $apps) {
        $progressCounter++
        if ($totalApps -gt 0) {
            Write-Progress -Activity "Processing Apps" -Status "App $progressCounter of $totalApps" -PercentComplete (($progressCounter / $totalApps) * 100)
        }

        $appObjectId = [string](Get-M365PropValue $app 'Id')

        # Get owners
        $ownersFailed = $false
        $owners = @(Invoke-M365Read -Source 'Uygulama sahipleri (Get-MgApplicationOwner)' -Failed ([ref]$ownersFailed) -ScriptBlock { Get-MgApplicationOwner -ApplicationId $appObjectId })
        $ownerCount = $owners.Count
        $isOrphaned = $ownerCount -eq 0

        if ($ownersFailed) {
            $ownerCount = $null
            $isOrphaned = 'Okunamadı'
        }
        elseif ($isOrphaned) { $orphanedCount++ }
        if ($OrphanedAppsOnly -and -not $isOrphaned) { continue }

        # Check credential expiration
        $credentials = New-Object System.Collections.ArrayList
        foreach ($c in @(Get-M365PropValue $app 'PasswordCredentials')) { if ($null -ne $c) { $null = $credentials.Add($c) } }
        foreach ($c in @(Get-M365PropValue $app 'KeyCredentials')) { if ($null -ne $c) { $null = $credentials.Add($c) } }

        $hasExpiringCreds = $false
        $hasExpiredCreds = $false
        $nextExpiry = $null
        $credentialCount = $credentials.Count

        foreach ($cred in $credentials) {
            $endDate = Get-M365PropValue $cred 'EndDateTime'
            if ($endDate) {
                if ($endDate -lt (Get-Date)) {
                    $hasExpiredCreds = $true
                }
                elseif ($endDate -lt $thresholdDate) {
                    $hasExpiringCreds = $true
                }

                if (-not $nextExpiry -or $endDate -lt $nextExpiry) {
                    $nextExpiry = $endDate
                }
            }
        }

        if ($hasExpiredCreds) { $expiredCount++ }
        if ($hasExpiringCreds) { $expiringCount++ }

        if ($ExpiringCredentialsOnly -and -not $hasExpiringCreds -and -not $hasExpiredCreds) { continue }

        # Get permissions if requested
        $permissions = "Not Retrieved"
        $permissionCount = $null

        if ($IncludePermissions) {
            $permissionCount = 0
            $apiPermissions = @(Get-M365PropValue $app 'RequiredResourceAccess' | Where-Object { $null -ne $_ })
            if ($apiPermissions.Count -gt 0) {
                $permList = @()
                foreach ($api in $apiPermissions) {
                    $permCount = @(Get-M365PropValue $api 'ResourceAccess' | Where-Object { $null -ne $_ }).Count
                    $permissionCount += $permCount
                    $permList += "$(Get-M365PropValue $api 'ResourceAppId'): $permCount permission(s)"
                }
                $permissions = if ($permList.Count -gt 0) { $permList -join "; " } else { "None" }
            }
            else {
                $permissions = "None"
            }
        }

        # Get owner names
        $ownerNames = if ($ownersFailed) { 'Okunamadı' } else { 'None' }
        if ($owners.Count -gt 0) {
            $ownerNames = (@($owners | ForEach-Object { Get-M365OwnerName $_ }) | Where-Object { $_ }) -join "; "
        }

        $daysUntilExpiry = if ($nextExpiry) { (New-TimeSpan -Start (Get-Date) -End $nextExpiry).Days } else { "N/A" }

        $script:Results += [PSCustomObject]@{
            ApplicationName = Get-M365PropValue $app 'DisplayName'
            ApplicationId = Get-M365PropValue $app 'AppId'
            ObjectId = $appObjectId
            CreatedDateTime = Get-M365PropValue $app 'CreatedDateTime'
            Owners = $ownerNames
            OwnerCount = $ownerCount
            IsOrphaned = $isOrphaned
            CredentialCount = $credentialCount
            HasExpiringCredentials = $hasExpiringCreds
            HasExpiredCredentials = $hasExpiredCreds
            NextCredentialExpiry = $nextExpiry
            DaysUntilExpiry = $daysUntilExpiry
            SignInAudience = Get-M365PropValue $app 'SignInAudience'
            PermissionCount = $permissionCount
            APIPermissions = $permissions
            PublisherDomain = Get-M365PropValue $app 'PublisherDomain'
            Notes = Get-M365PropValue $app 'Notes'
        }
    }

    Write-Progress -Activity "Processing Apps" -Completed
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "App Registrations Summary:" -ForegroundColor Green
    Write-Host "  Total Apps: $totalApps" -ForegroundColor White
    Write-Host "  Apps in Report: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Orphaned Apps (no owners): $orphanedCount" -ForegroundColor Red
    Write-Host "  Apps with Expiring Credentials: $expiringCount" -ForegroundColor Yellow
    Write-Host "  Apps with Expired Credentials: $expiredCount" -ForegroundColor Red

    if ($IncludePermissions) {
        Write-Host "  Total Permissions Tracked: $(($script:Results | Measure-Object -Property PermissionCount -Sum).Sum)" -ForegroundColor Cyan
    }

    $appCols = @(
        @{ Name='ApplicationName'; Label='Uygulama adı' },
        @{ Name='ApplicationId'; Label='Uygulama (istemci) kimliği' },
        @{ Name='ObjectId'; Label='Nesne kimliği' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='Owners'; Label='Sahipler' },
        @{ Name='OwnerCount'; Label='Sahip sayısı' },
        @{ Name='IsOrphaned'; Label='Sahipsiz' },
        @{ Name='CredentialCount'; Label='Kimlik bilgisi sayısı' },
        @{ Name='HasExpiringCredentials'; Label='Süresi yaklaşan' },
        @{ Name='HasExpiredCredentials'; Label='Süresi geçmiş' },
        @{ Name='NextCredentialExpiry'; Label='Sonraki bitiş' },
        @{ Name='DaysUntilExpiry'; Label='Kalan gün' },
        @{ Name='SignInAudience'; Label='Oturum açma kitlesi' },
        @{ Name='PermissionCount'; Label='İzin sayısı' },
        @{ Name='APIPermissions'; Label='API izinleri' },
        @{ Name='PublisherDomain'; Label='Yayıncı alan adı' },
        @{ Name='Notes'; Label='Notlar' }
    )
    $appSummary = @(
        @{ Label='Uygulama'; Value=$script:Results.Count },
        @{ Label='Sahipsiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Süresi yaklaşan'; Value=$expiringCount; Tone=$(if ($expiringCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Süresi geçmiş'; Value=$expiredCount; Tone=$(if ($expiredCount -gt 0) { 'bad' } else { 'ok' }) }
    )
    $appNotes = @(
        'Sahipsiz uygulamalara sahip atayın; süresi geçmiş kimlik bilgilerini hemen yenileyin veya kaldırın.',
        "Kimlik bilgisi bitiş eşiği: $ExpiringInDays gün."
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Entra ID Uygulama Kayıtları Raporu' `
        -Subtitle 'Uygulama kayıtları, sahipler ve kimlik bilgisi süreleri' `
        -BaseName 'Entra_Uygulama_Kayitlari' `
        -Columns $appCols -Summary $appSummary -Notes $appNotes `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; HasExpiringCredentials = @{ 'True' = 'warn'; 'False' = 'ok' }; HasExpiredCredentials = @{ 'True' = 'bad'; 'False' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No apps found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
