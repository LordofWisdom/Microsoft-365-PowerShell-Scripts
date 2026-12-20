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

# Read group expiration policy (Group.Unified directory setting)
$expirationEnabled = $false
$lifetimeDays = $null

try {
    $settings = @(Invoke-M365Read -Source 'Grup ayarları (süre sonu ilkesi)' -ScriptBlock { Get-MgGroupSetting -All })
    foreach ($setting in $settings) {
        $settingName = [string](Get-M365PropValue $setting 'DisplayName')
        if ($settingName -ne 'Group.Unified') { continue }

        $values = @(Get-M365PropValue $setting 'Values' | Where-Object { $null -ne $_ })
        foreach ($v in $values) {
            $name = [string](Get-M365PropValue $v 'Name')
            $value = Get-M365PropValue $v 'Value'
            if ($name -eq 'ExpirationRequired') {
                $expirationEnabled = ("$value" -eq 'True' -or "$value" -eq 'true')
            }
            elseif ($name -eq 'GroupLifetimeInDays') {
                $parsed = 0
                if ([int]::TryParse([string]$value, [ref]$parsed)) { $lifetimeDays = $parsed }
            }
        }
        break
    }
}
catch {
    Write-Warning "Grup süre sonu ilkesi okunamadı: $($_.Exception.Message)"
}

Write-Host "Group expiration enabled: $expirationEnabled (lifetime: $lifetimeDays days)" -ForegroundColor Cyan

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

        # If the group has no explicit expiry, derive from policy + creation date
        if (-not $expiryRaw -and $createdRaw -and $lifetimeDays) {
            $expiryRaw = ([datetime]$createdRaw).AddDays([double]$lifetimeDays)
        }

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
        @{ Label='İlke'; Value=$(if ($expirationEnabled) { "$lifetimeDays gün" } else { 'Kapalı' }); Tone=$(if ($expirationEnabled) { 'ok' } else { 'info' }) }
    )
    $grpNotes = @(
        'Süresi dolan grupların içeriğini yedekleyin; sahipleriyle iletişime geçerek süreyi uzatın veya grubu kapatın.',
        'Süre sonu ilkesi Group.Unified dizin ayarından okunur; grup için açık bir son kullanma tarihi yoksa ilke süresinden hesaplanır.'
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
