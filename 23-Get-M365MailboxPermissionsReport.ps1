<#
====================================================================================
Script Name: 23-Get-M365MailboxPermissionsReport.ps1
Description: Mailbox Delegation and Permissions Audit Report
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
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("FullAccess","SendAs","SendOnBehalf","All")]
    [string]$PermissionType = "All",
    
    [Parameter(Mandatory=$false)]
    [switch]$SharedMailboxesOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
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

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Mailbox Permissions Audit" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

# Retrieve mailboxes
Write-Host "Retrieving mailboxes..." -ForegroundColor Cyan
$script:Results = @()

try {
    $filter = if ($UserPrincipalName) {
        "PrimarySmtpAddress -eq $(ConvertTo-M365OPathLiteral $UserPrincipalName)"
    } elseif ($SharedMailboxesOnly) {
        "RecipientTypeDetails -eq 'SharedMailbox'"
    } else {
        $null
    }
    
    if ($filter) {
        $mailboxes = Get-Mailbox -Filter $filter -ResultSize Unlimited
    } else {
        $mailboxes = Get-Mailbox -ResultSize Unlimited
    }
    
    Write-Host "Found $(@($mailboxes).Count) mailbox(es). Checking permissions...`n" -ForegroundColor Green
    
    $progressCounter = 0
    
    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Checking Permissions" -Status "Mailbox $progressCounter of $(@($mailboxes).Count)" -PercentComplete (($progressCounter / @($mailboxes).Count) * 100)
        
        try {
            # FullAccess permissions
            if ($PermissionType -eq "All" -or $PermissionType -eq "FullAccess") {
                $fullAccessPerms = Get-MailboxPermission -Identity $mailbox.PrimarySmtpAddress | Where-Object {
                    $_.User -notlike "NT AUTHORITY\SELF" -and $_.User -notlike "S-1-5-*" -and $_.AccessRights -contains "FullAccess"
                }
                
                foreach ($perm in $fullAccessPerms) {
                    $script:Results += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $perm.User
                        PermissionType = "FullAccess"
                        AccessRights = ($perm.AccessRights -join ", ")
                        IsInherited = $perm.IsInherited
                        Deny = $perm.Deny
                    }
                }
            }
            
            # SendAs permissions
            if ($PermissionType -eq "All" -or $PermissionType -eq "SendAs") {
                $sendAsPerms = Get-RecipientPermission -Identity $mailbox.PrimarySmtpAddress | Where-Object {
                    $_.Trustee -notlike "NT AUTHORITY\SELF" -and $_.Trustee -notlike "S-1-5-*" -and $_.AccessRights -contains "SendAs"
                }
                
                foreach ($perm in $sendAsPerms) {
                    $script:Results += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $perm.Trustee
                        PermissionType = "SendAs"
                        AccessRights = ($perm.AccessRights -join ", ")
                        IsInherited = $perm.IsInherited
                        Deny = $false
                    }
                }
            }
            
            # SendOnBehalf permissions
            if (($PermissionType -eq "All" -or $PermissionType -eq "SendOnBehalf") -and $mailbox.GrantSendOnBehalfTo) {
                foreach ($delegate in $mailbox.GrantSendOnBehalfTo) {
                    $script:Results += [PSCustomObject]@{
                        Mailbox = $mailbox.PrimarySmtpAddress
                        MailboxType = $mailbox.RecipientTypeDetails
                        User = $delegate
                        PermissionType = "SendOnBehalf"
                        AccessRights = "SendOnBehalf"
                        IsInherited = $false
                        Deny = $false
                    }
                }
            }
        }
        catch {
            Add-M365ReadError -Source 'Posta kutusu izinleri (rapora eksik yansıyan kutular)' -Message "$($mailbox.PrimarySmtpAddress): $($_.Exception.Message)"
        }
    }
    
    Write-Progress -Activity "Checking Permissions" -Completed
}
catch {
    Stop-M365Script -Message "Error: $_" -ErrorRecord $_
}

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Permissions Summary:" -ForegroundColor Green
    Write-Host "  Total Permissions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  FullAccess: $(@($script:Results | Where-Object { $_.PermissionType -eq 'FullAccess' }).Count)" -ForegroundColor White
    Write-Host "  SendAs: $(@($script:Results | Where-Object { $_.PermissionType -eq 'SendAs' }).Count)" -ForegroundColor White
    Write-Host "  SendOnBehalf: $(@($script:Results | Where-Object { $_.PermissionType -eq 'SendOnBehalf' }).Count)" -ForegroundColor White
    
    $permCols = @(
        @{ Name='Mailbox'; Label='Posta kutusu' },
        @{ Name='MailboxType'; Label='Posta kutusu türü' },
        @{ Name='User'; Label='Yetkili kullanıcı' },
        @{ Name='PermissionType'; Label='İzin türü' },
        @{ Name='AccessRights'; Label='Erişim hakları' },
        @{ Name='IsInherited'; Label='Devralınan' },
        @{ Name='Deny'; Label='Reddet' }
    )
    $permSummary = @(
        @{ Label='Toplam izin'; Value=$script:Results.Count },
        @{ Label='FullAccess'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'FullAccess' }).Count; Tone='warn' },
        @{ Label='SendAs'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'SendAs' }).Count; Tone='warn' },
        @{ Label='SendOnBehalf'; Value=@($script:Results | Where-Object { $_.PermissionType -eq 'SendOnBehalf' }).Count; Tone='info' }
    )
    $permNotes = @('Posta kutusu delegasyonlarını gözden geçirin; gereksiz FullAccess/SendAs izinlerini kaldırın.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Posta Kutusu İzinleri Raporu' `
        -Subtitle 'Posta kutusu delegasyonu ve erişim izinleri' `
        -BaseName 'M365_Posta_Kutusu_Izinleri' `
        -Columns $permCols -Summary $permSummary -Notes $permNotes `
        -BadgeRules @{ PermissionType = @{ 'FullAccess' = 'warn'; 'SendAs' = 'warn'; 'SendOnBehalf' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mailbox permissions found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
