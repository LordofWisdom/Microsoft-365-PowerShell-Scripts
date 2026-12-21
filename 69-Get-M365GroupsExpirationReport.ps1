<#
====================================================================================
Script Name: 69-Get-M365GroupsExpirationReport.ps1
Description: Microsoft 365 group expiration policy and group expiry report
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
    [ValidateRange(0, 3650)]
    [int]$ExpiringInDays = 30,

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
Write-Host "Microsoft 365 Groups Expiration Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Groups")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Group.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Read the Microsoft 365 group expiration policy (groupLifecyclePolicies, v1.0; one per tenant)
# Learn: https://learn.microsoft.com/graph/api/resources/grouplifecyclepolicy
$expirationEnabled = $false
$lifetimeDays = $null
$managedGroupTypes = $null

$policyFailed = $false
$policies = @(Invoke-M365Read -Source 'Grup süre sonu ilkesi (groupLifecyclePolicies)' -Failed ([ref]$policyFailed) -ScriptBlock { Get-MgGroupLifecyclePolicy -All })
$policy = $policies | Select-Object -First 1
if ($policy) {
    $managedGroupTypes = [string](Get-M365PropValue $policy 'ManagedGroupTypes')
    $parsed = 0
    if ([int]::TryParse([string](Get-M365PropValue $policy 'GroupLifetimeInDays'), [ref]$parsed)) { $lifetimeDays = $parsed }
    $expirationEnabled = ($managedGroupTypes -and $managedGroupTypes -ne 'None')
}

if ($policyFailed) { Write-Host "Group expiration policy could not be read." -ForegroundColor Red }
else { Write-Host "Group expiration enabled: $expirationEnabled (applies to: $managedGroupTypes; lifetime: $lifetimeDays days)" -ForegroundColor Cyan }

$script:Results = @()
$groupsTotal = 0
$expiredCount = 0
$expiringCount = 0
$noExpiryCount = 0

try {
    $groups = @(Get-MgGroup -All -Property Id, DisplayName, Description, Mail, MailEnabled, SecurityEnabled, Visibility, CreatedDateTime, ExpirationDateTime -ErrorAction Stop)
    $groupsTotal = $groups.Count
    Write-Host "Found $groupsTotal group(s). Processing...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($group in $groups) {
        $progressCounter++
        if ($groupsTotal -gt 0) {
            Write-Progress -Activity "Processing Groups" -Status "Group $progressCounter of $groupsTotal" -PercentComplete (($progressCounter / $groupsTotal) * 100)
        }

        $groupType = "Diğer"
        $mailEnabled = [bool](Get-M365PropValue $group 'MailEnabled')
        $securityEnabled = [bool](Get-M365PropValue $group 'SecurityEnabled')
        if ($mailEnabled -and -not $securityEnabled) { $groupType = "Microsoft 365" }
        elseif ($securityEnabled) { $groupType = "Güvenlik" }
        elseif ($mailEnabled) { $groupType = "Dağıtım" }

        $createdRaw = Get-M365PropValue $group 'CreatedDateTime'
        $expiryRaw = Get-M365PropValue $group 'ExpirationDateTime'

        # expirationDateTime is set by the service and moves on renewal; it is not derived from
        # createdDateTime (that would be wrong for renewed groups and for groups outside the policy)

        $daysLeft = $null
        $isExpired = $false
        $isExpiring = $false
        if ($expiryRaw) {
            $daysLeft = (New-TimeSpan -Start (Get-Date) -End ([datetime]$expiryRaw)).Days
            $isExpired = ($daysLeft -lt 0)
            $isExpiring = (-not $isExpired -and $daysLeft -le $ExpiringInDays)
            if ($isExpired) { $expiredCount++ } elseif ($isExpiring) { $expiringCount++ }
        }
        else {
            $noExpiryCount++
        }

        $script:Results += [PSCustomObject]@{
            GroupName = Get-M365PropValue $group 'DisplayName'
            GroupType = $groupType
            Mail = Get-M365PropValue $group 'Mail'
            Visibility = Get-M365PropValue $group 'Visibility'
            CreatedDateTime = $createdRaw
            ExpirationDateTime = $expiryRaw
            DaysLeft = if ($null -ne $daysLeft) { $daysLeft } else { "N/A" }
            IsExpired = $isExpired
            IsExpiring = $isExpiring
            HasExpiry = ($null -ne $expiryRaw)
            Description = Get-M365PropValue $group 'Description'
            GroupId = Get-M365PropValue $group 'Id'
        }
    }

    Write-Progress -Activity "Processing Groups" -Completed
}
catch {
    Write-Host "Error retrieving groups: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving groups: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Groups Expiration Summary:" -ForegroundColor Green
    Write-Host "  Total Groups: $groupsTotal" -ForegroundColor White
    Write-Host "  Expired Groups: $expiredCount" -ForegroundColor Red
    Write-Host "  Expiring in $ExpiringInDays days: $expiringCount" -ForegroundColor Yellow
    Write-Host "  Without Expiry: $noExpiryCount" -ForegroundColor White

    $grpCols = @(
        @{ Name='GroupName'; Label='Grup adı' },
        @{ Name='GroupType'; Label='Tür' },
        @{ Name='Mail'; Label='E-posta' },
        @{ Name='Visibility'; Label='Görünürlük' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ExpirationDateTime'; Label='Süre sonu' },
        @{ Name='DaysLeft'; Label='Kalan gün' },
        @{ Name='IsExpired'; Label='Süresi geçmiş' },
        @{ Name='IsExpiring'; Label='Yakında dolacak' },
        @{ Name='HasExpiry'; Label='Süre sonu tanımlı' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='GroupId'; Label='Grup kimliği' }
    )
    $grpSummary = @(
        @{ Label='Grup'; Value=$groupsTotal },
        @{ Label='Süresi geçmiş'; Value=$expiredCount; Tone=$(if ($expiredCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Yakında dolacak'; Value=$expiringCount; Tone=$(if ($expiringCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='İlke'; Value=$(if ($policyFailed) { 'Okunamadı' } elseif ($expirationEnabled) { "$lifetimeDays gün ($managedGroupTypes)" } else { 'Kapalı' }); Tone=$(if ($policyFailed) { 'warn' } elseif ($expirationEnabled) { 'ok' } else { 'info' }) }
    )
    $grpNotes = @(
        'Süresi dolan grupların içeriğini yedekleyin; sahipleriyle iletişime geçerek süreyi uzatın veya grubu kapatın.',
        'Süre sonu ilkesi groupLifecyclePolicies kaynağından okunur (Microsoft Graph v1.0). Süre sonu tarihi her grubun expirationDateTime değeridir; yenilemede hizmet tarafından ileri alınır.',
        'İlke yalnızca Microsoft 365 gruplarına uygulanır. "Selected" kapsamında yalnızca ilkeye eklenen grupların süre sonu vardır; güvenlik ve dağıtım gruplarında süre sonu olmaz.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Grup Süre Sonu Raporu' `
        -Subtitle 'Grup süre sonu ilkesi ve grup bazında kalan süre' `
        -BaseName 'M365_Grup_Sure_Sonu' `
        -Columns $grpCols -Summary $grpSummary -Notes $grpNotes `
        -BadgeRules @{ IsExpired = @{ 'True' = 'bad'; 'False' = 'ok' }; IsExpiring = @{ 'True' = 'warn'; 'False' = 'ok' }; GroupType = @{ 'Microsoft 365' = 'info'; 'Güvenlik' = 'info'; 'Dağıtım' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No groups found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
