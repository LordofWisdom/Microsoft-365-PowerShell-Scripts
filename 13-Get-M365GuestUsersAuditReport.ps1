<#
====================================================================================
Script Name: 13-Get-M365GuestUsersAuditReport.ps1
Description: Guest user access and activity audit report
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
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeGroupMemberships,

    [Parameter(Mandatory=$false)]
    [switch]$InactiveOnly,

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

# Initialize script variables
$script:Results = @()
$guestTotal = 0
$inactiveCount = 0
$disabledCount = 0

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Guest User Access and Activity Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation
$requiredModules = @("Microsoft.Graph.Users")
if ($IncludeGroupMemberships) {
    $requiredModules += "Microsoft.Graph.Groups"
}

try {
    Assert-M365Modules -Modules $requiredModules
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Microsoft Graph
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('User.Read.All','AuditLog.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving guest users..." -ForegroundColor Cyan

try {
    $guests = @(Get-MgUser -Filter "userType eq 'Guest'" -All -Property Id, DisplayName, UserPrincipalName, Mail, CreatedDateTime, SignInActivity, ExternalUserState, AccountEnabled, CompanyName -ErrorAction Stop)
    $guestTotal = $guests.Count

    Write-Host "Found $guestTotal guest user(s). Analyzing activity...`n" -ForegroundColor Green

    $progressCounter = 0

    foreach ($guest in $guests) {
        $progressCounter++
        if ($guestTotal -gt 0) {
            Write-Progress -Activity "Processing Guest Users" -Status "Guest $progressCounter of $guestTotal" -PercentComplete (($progressCounter / $guestTotal) * 100)
        }

        $signInRaw = Get-M365PropPath $guest 'SignInActivity.LastSignInDateTime'
        if (-not $signInRaw) { $signInRaw = Get-M365PropPath $guest 'SignInActivity.LastNonInteractiveSignInDateTime' }

        $daysSinceSignIn = if ($signInRaw) {
            (New-TimeSpan -Start $signInRaw -End (Get-Date)).Days
        } else {
            999
        }

        $isInactive = ($daysSinceSignIn -gt $InactiveDays)
        if ($isInactive) { $inactiveCount++ }

        $isEnabled = [bool](Get-M365PropValue $guest 'AccountEnabled')
        if (-not $isEnabled) { $disabledCount++ }

        if ($InactiveOnly -and -not $isInactive) { continue }

        # Optional group memberships
        $groupCount = 0
        $groupNames = "Not Retrieved"
        if ($IncludeGroupMemberships) {
            try {
                $userId = [string](Get-M365PropValue $guest 'Id')
                $memberships = @(Invoke-M365Read -Source 'Konuk kullanıcı grup üyelikleri (Get-MgUserMemberOf)' -ScriptBlock { Get-MgUserMemberOf -UserId $userId -All })
                $groupCount = $memberships.Count
                $names = @()
                foreach ($m in $memberships) {
                    $dn = Get-M365PropValue $m 'DisplayName'
                    if ($dn) { $names += $dn }
                }
                $groupNames = if ($names.Count -gt 0) { $names -join "; " } else { "None" }
            }
            catch {
                $groupNames = "Error"
            }
        }

        $script:Results += [PSCustomObject]@{
            DisplayName = Get-M365PropValue $guest 'DisplayName'
            UserPrincipalName = Get-M365PropValue $guest 'UserPrincipalName'
            Mail = Get-M365PropValue $guest 'Mail'
            CompanyName = Get-M365PropValue $guest 'CompanyName'
            AccountEnabled = $isEnabled
            ExternalUserState = Get-M365PropValue $guest 'ExternalUserState'
            CreatedDateTime = Get-M365PropValue $guest 'CreatedDateTime'
            LastSignInDateTime = $signInRaw
            DaysSinceSignIn = $daysSinceSignIn
            IsInactive = $isInactive
            GroupCount = $groupCount
            Groups = $groupNames
            UserId = Get-M365PropValue $guest 'Id'
        }
    }

    Write-Progress -Activity "Processing Guest Users" -Completed
}
catch {
    Write-Host "Error retrieving guest users: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving guest users: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

# Export and display results
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Guest User Summary:" -ForegroundColor Green
    Write-Host "  Total Guests: $guestTotal" -ForegroundColor White
    Write-Host "  Guests in Report: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Inactive Guests (>$InactiveDays days): $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Disabled Guests: $disabledCount" -ForegroundColor Red

    $guestCols = @(
        @{ Name='DisplayName'; Label='Görünen ad' },
        @{ Name='UserPrincipalName'; Label='Kullanıcı (UPN)' },
        @{ Name='Mail'; Label='E-posta' },
        @{ Name='CompanyName'; Label='Şirket' },
        @{ Name='AccountEnabled'; Label='Hesap etkin' },
        @{ Name='ExternalUserState'; Label='Davet durumu' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastSignInDateTime'; Label='Son oturum açma' },
        @{ Name='DaysSinceSignIn'; Label='Oturumdan gün' },
        @{ Name='IsInactive'; Label='Hareketsiz' },
        @{ Name='GroupCount'; Label='Grup sayısı' },
        @{ Name='Groups'; Label='Gruplar' },
        @{ Name='UserId'; Label='Kullanıcı kimliği' }
    )
    $guestSummary = @(
        @{ Label='Konuk'; Value=$guestTotal },
        @{ Label='Rapordaki'; Value=$script:Results.Count; Tone='info' },
        @{ Label='Hareketsiz'; Value=$inactiveCount; Tone=$(if ($inactiveCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Devre dışı'; Value=$disabledCount; Tone=$(if ($disabledCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $guestNotes = @(
        "Son $InactiveDays günden uzun süredir oturum açmayan konuklar hareketsiz sayılır; erişimlerini gözden geçirin.",
        'Kullanılmayan konuk hesaplarını kaldırın veya devre dışı bırakın; grup üyeliklerini düzenli denetleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Konuk Kullanıcı Denetim Raporu' `
        -Subtitle "Konuk hesaplar, son oturum açma ve üyelikler (>$InactiveDays gün eşiği)" `
        -BaseName 'M365_Konuk_Kullanicilar' `
        -Columns $guestCols -Summary $guestSummary -Notes $guestNotes `
        -BadgeRules @{ IsInactive = @{ 'True' = 'warn'; 'False' = 'ok' }; AccountEnabled = @{ 'True' = 'ok'; 'False' = 'bad' }; ExternalUserState = @{ 'Accepted' = 'ok'; 'PendingAcceptance' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No guest users found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Script completed successfully.`n" -ForegroundColor Green
