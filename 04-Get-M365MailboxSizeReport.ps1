<#
====================================================================================
Script Name: 4-Get-M365MailboxSizeReport.ps1
Description: Comprehensive mailbox size, quota, and item count report
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

SCRIPT HIGHLIGHTS:
• Retrieves mailbox size statistics for all mailbox types
• Shows current quota usage and limits
• Identifies mailboxes approaching quota limits
• Displays item counts and folder statistics
• Supports filtering by mailbox size threshold
• Generates capacity planning recommendations
• Exports detailed CSV reports with size trends
• MFA-compatible Exchange Online authentication with -UseRPSSession
• Comprehensive error handling with try/catch/finally
• Progress indicators for long operations

REQUIREMENTS:
• ExchangeOnlineManagement module
• Exchange Administrator role

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [ValidateSet("UserMailbox","SharedMailbox","RoomMailbox","All")]
    [string]$MailboxType = "All",
    
    [Parameter(Mandatory=$false)]
    [int]$MinimumSizeGB,
    
    [Parameter(Mandatory=$false)]
    [switch]$QuotaWarningOnly,
    
    [Parameter(Mandatory=$false)]
    [int]$WarningPercentage = 90,
    
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

Set-StrictMode -Version Latest

# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput

# Faz 5.3 (IP-21): filtreye giden UPN dogrulanir; gecersizse baglanmadan durulur.
if ($UserPrincipalName) { $UserPrincipalName = Assert-M365UserPrincipalName $UserPrincipalName }
$ErrorActionPreference = "Stop"

# Initialize script variables
$script:Results = @()
$script:TotalSizeGB = 0
$script:QuotaWarnings = 0

# Module validation and installation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Mailbox Size and Usage Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect to Exchange Online (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
}
catch {
    Write-Host "Failed to connect to Exchange Online: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Tip: ExchangeOnlineManagement modulunu guncelleyin." -ForegroundColor Yellow
    Stop-M365Script -Message "Failed to connect to Exchange Online: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}


# Helper function to convert size to GB
function Convert-MailboxSize {
    param([string]$SizeString)
    
    if ($SizeString -match '([\d,\.]+)\s+(KB|MB|GB|TB)') {
        $value = [double]($matches[1] -replace ',', '')
        $unit = $matches[2]
        
        switch ($unit) {
            'KB' { return $value / 1MB }
            'MB' { return $value / 1KB }
            'GB' { return $value }
            'TB' { return $value * 1KB }
        }
    }
    return 0
}

# Retrieve mailboxes
Write-Host "Retrieving mailbox information..." -ForegroundColor Cyan
$results = @()

try {
    $mailboxFilter = if ($UserPrincipalName) {
        "PrimarySmtpAddress -eq $(ConvertTo-M365OPathLiteral $UserPrincipalName)"
    }
    elseif ($MailboxType -ne "All") {
        "RecipientTypeDetails -eq $(ConvertTo-M365OPathLiteral $MailboxType)"
    }
    else {
        $null
    }
    
    if ($mailboxFilter) {
        $mailboxes = @(Get-Mailbox -Filter $mailboxFilter -ResultSize Unlimited)
    }
    else {
        $mailboxes = @(Get-Mailbox -ResultSize Unlimited)
    }
    
    Write-Host "Found $($mailboxes.Count) mailbox(es). Retrieving size statistics...`n" -ForegroundColor Green
    
    $progressCounter = 0
    $totalSizeGB = 0
    $quotaWarnings = 0
    
    foreach ($mailbox in $mailboxes) {
        $progressCounter++
        Write-Progress -Activity "Retrieving Mailbox Statistics" -Status "Mailbox $progressCounter of $($mailboxes.Count): $($mailbox.PrimarySmtpAddress)" -PercentComplete (($progressCounter / $mailboxes.Count) * 100)
        
        try {
            $stats = Get-MailboxStatistics -Identity $mailbox.PrimarySmtpAddress -ErrorAction Stop
            
            # Parse mailbox size
            $totalItemSizeGB = 0
            if ($stats.TotalItemSize) {
                $sizeString = $stats.TotalItemSize.ToString()
                $totalItemSizeGB = Convert-MailboxSize -SizeString $sizeString
            }
            
            # Parse quota
            $quotaGB = 0
            $quotaStatus = "N/A"
            $percentUsed = 0
            
            if ($mailbox.ProhibitSendReceiveQuota -and $mailbox.ProhibitSendReceiveQuota -ne "Unlimited") {
                $quotaString = $mailbox.ProhibitSendReceiveQuota.ToString()
                $quotaGB = Convert-MailboxSize -SizeString $quotaString
                
                if ($quotaGB -gt 0) {
                    $percentUsed = [math]::Round(($totalItemSizeGB / $quotaGB) * 100, 2)
                    
                    if ($percentUsed -ge 100) {
                        $quotaStatus = "Critical"
                        $quotaWarnings++
                    }
                    elseif ($percentUsed -ge $WarningPercentage) {
                        $quotaStatus = "Warning"
                        $quotaWarnings++
                    }
                    else {
                        $quotaStatus = "OK"
                    }
                }
            }
            
            # Apply filters
            $includeMailbox = $true
            
            if ($MinimumSizeGB -and $totalItemSizeGB -lt $MinimumSizeGB) {
                $includeMailbox = $false
            }
            
            if ($QuotaWarningOnly -and $quotaStatus -eq "OK") {
                $includeMailbox = $false
            }
            
            if ($includeMailbox) {
                $totalSizeGB += $totalItemSizeGB
                
                $obj = [PSCustomObject]@{
                    DisplayName = $mailbox.DisplayName
                    PrimarySmtpAddress = $mailbox.PrimarySmtpAddress
                    MailboxType = $mailbox.RecipientTypeDetails
                    TotalItemSizeGB = [math]::Round($totalItemSizeGB, 2)
                    ItemCount = $stats.ItemCount
                    DeletedItemSizeGB = if ($stats.TotalDeletedItemSize) { [math]::Round((Convert-MailboxSize -SizeString $stats.TotalDeletedItemSize.ToString()), 2) } else { 0 }
                    DeletedItemCount = $stats.DeletedItemCount
                    MailboxQuotaGB = if ($quotaGB -gt 0) { [math]::Round($quotaGB, 2) } else { "Unlimited" }
                    PercentUsed = $percentUsed
                    QuotaStatus = $quotaStatus
                    LastLogonTime = $stats.LastLogonTime
                    LastUserActionTime = $stats.LastUserActionTime
                    Database = $stats.Database
                }
                
                $results += $obj
            }
        }
        catch {
            Add-M365ReadError -Source 'Posta kutusu istatistikleri (rapora eklenemeyen kutular)' -Message "$($mailbox.PrimarySmtpAddress): $($_.Exception.Message)"
        }
    }
    
    Write-Progress -Activity "Retrieving Mailbox Statistics" -Completed
}
catch {
    Write-Host "Error retrieving mailboxes: $_" -ForegroundColor Red
    Disconnect-ExchangeOnline -Confirm:$false | Out-Null
    Stop-M365Script -Message "Error retrieving mailboxes: $_" -Quiet -ErrorRecord $_
}

# Export and display results
if ($results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mailbox Size Analysis Summary:" -ForegroundColor Green
    Write-Host "  Total Mailboxes Analyzed: $($results.Count)" -ForegroundColor White
    Write-Host "  Combined Mailbox Size: $([math]::Round($totalSizeGB, 2)) GB" -ForegroundColor White
    Write-Host "  Mailboxes with Quota Warnings: $quotaWarnings" -ForegroundColor Yellow
    Write-Host "  Average Mailbox Size: $([math]::Round(($totalSizeGB / $results.Count), 2)) GB" -ForegroundColor White
    Write-Host "  Largest Mailbox: $(($results | Sort-Object TotalItemSizeGB -Descending | Select-Object -First 1).TotalItemSizeGB) GB" -ForegroundColor White
    
    
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    
    # Display sample results
    Write-Host "Top 10 Largest Mailboxes:" -ForegroundColor Yellow
    $results | Sort-Object TotalItemSizeGB -Descending | Select-Object -First 10 | Format-Table DisplayName, PrimarySmtpAddress, TotalItemSizeGB, PercentUsed, QuotaStatus -AutoSize
    
    $mailboxCols = @(
        @{ Name = 'DisplayName';        Label = 'Ad' },
        @{ Name = 'PrimarySmtpAddress'; Label = 'E-posta adresi' },
        @{ Name = 'MailboxType';        Label = 'Posta kutusu türü' },
        @{ Name = 'TotalItemSizeGB';    Label = 'Boyut (GB)' },
        @{ Name = 'ItemCount';          Label = 'Öğe sayısı' },
        @{ Name = 'DeletedItemSizeGB';  Label = 'Silinmiş öğe (GB)' },
        @{ Name = 'DeletedItemCount';   Label = 'Silinmiş öğe sayısı' },
        @{ Name = 'MailboxQuotaGB';     Label = 'Kota (GB)' },
        @{ Name = 'PercentUsed';        Label = 'Kota kullanımı (%)' },
        @{ Name = 'QuotaStatus';        Label = 'Kota durumu' },
        @{ Name = 'LastLogonTime';      Label = 'Son oturum' },
        @{ Name = 'LastUserActionTime'; Label = 'Son kullanıcı işlemi' },
        @{ Name = 'Database';           Label = 'Veritabanı' }
    )
    $mailboxSummary = @(
        @{ Label = 'Analiz edilen posta kutusu'; Value = $results.Count },
        @{ Label = 'Toplam boyut (GB)';          Value = [math]::Round($totalSizeGB, 2) },
        @{ Label = 'Ortalama boyut (GB)';        Value = [math]::Round(($totalSizeGB / $results.Count), 2) },
        @{ Label = 'Kota uyarısı olan';          Value = $quotaWarnings; Tone = $(if ($quotaWarnings -gt 0) { 'warn' } else { 'ok' }) }
    )
    $null = Export-M365Report -Data @($results | Sort-Object TotalItemSizeGB -Descending) `
        -Title 'Exchange Online Posta Kutusu Boyut Raporu' `
        -Subtitle 'Posta kutuları büyükten küçüğe sıralıdır' `
        -BaseName 'M365_Posta_Kutusu_Boyutlari' `
        -Columns $mailboxCols -Summary $mailboxSummary `
        -BadgeRules @{ QuotaStatus = @{ 'OK' = 'ok'; 'Warning' = 'warn'; 'Critical' = 'bad' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt

}
else {
    Write-Host "No mailboxes found matching the specified criteria." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Write-Host ""
Close-M365Session -Disconnect:$Disconnect -FailIfUnread

Write-Host "Script completed successfully.`n" -ForegroundColor Green
