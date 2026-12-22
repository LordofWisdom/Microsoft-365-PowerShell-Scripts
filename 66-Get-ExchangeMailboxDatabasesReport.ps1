<#
====================================================================================
Script Name: 66-Get-ExchangeMailboxDatabasesReport.ps1
Description: Exchange Online posta kutusu dağılımı (veritabanı yerleşimi) özeti
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• ExchangeOnlineManagement modülü
• View-Only Recipients veya eşdeğer izinler

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca arşivi etkin posta kutuları sayılsın")]
    [switch]$ArchiveOnly,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Exchange oturumunu kapat")]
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
Write-Host "Exchange Online Mailbox Distribution Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    $null = Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving mailboxes..." -ForegroundColor Cyan
$script:Results = @()

try {
    $mailboxes = @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop)
    Write-Host "Found $($mailboxes.Count) mailbox(es). Aggregating by database...`n" -ForegroundColor Green

    $groups = $mailboxes | Group-Object -Property { [string](Get-M365PropValue $_ 'Database') }

    $progressCounter = 0
    foreach ($g in $groups) {
        $progressCounter++
        if ($groups.Count -gt 0) {
            Write-Progress -Activity "Processing Databases" -Status "Database $progressCounter of $($groups.Count)" -PercentComplete (($progressCounter / $groups.Count) * 100)
        }

        $dbName = if ($g.Name) { $g.Name } else { 'Exchange Online (atanmamış)' }
        $userMbx = 0; $sharedMbx = 0; $archiveEnabled = 0; $autoExpanding = 0; $total = 0

        foreach ($mbx in $g.Group) {
            $archiveStatus = [string](Get-M365PropValue $mbx 'ArchiveStatus')
            $isArchive = ($archiveStatus -and $archiveStatus -ne 'None')
            if ($ArchiveOnly -and -not $isArchive) { continue }

            $total++
            $type = [string](Get-M365PropValue $mbx 'RecipientTypeDetails')
            if ($type -eq 'UserMailbox') { $userMbx++ }
            if ($type -eq 'SharedMailbox') { $sharedMbx++ }
            if ($isArchive) { $archiveEnabled++ }
            if ([bool](Get-M365PropValue $mbx 'AutoExpandingArchiveEnabled')) { $autoExpanding++ }
        }

        if ($total -eq 0) { continue }

        $script:Results += [PSCustomObject]@{
            Database = $dbName
            MailboxCount = $total
            UserMailboxCount = $userMbx
            SharedMailboxCount = $sharedMbx
            ArchiveEnabledCount = $archiveEnabled
            AutoExpandingArchiveCount = $autoExpanding
            OtherMailboxCount = ($total - $userMbx - $sharedMbx)
        }
    }

    Write-Progress -Activity "Processing Databases" -Completed
}
catch {
    Write-Host "Error retrieving mailboxes: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving mailboxes: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $totalMailboxes = ($script:Results | Measure-Object -Property MailboxCount -Sum).Sum
    $totalArchive = ($script:Results | Measure-Object -Property ArchiveEnabledCount -Sum).Sum

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Mailbox Distribution Summary:" -ForegroundColor Green
    Write-Host "  Databases: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Total mailboxes: $totalMailboxes" -ForegroundColor White
    Write-Host "  Archive enabled: $totalArchive" -ForegroundColor White

    $mbxCols = @(
        @{ Name='Database'; Label='Veritabanı' },
        @{ Name='MailboxCount'; Label='Posta kutusu' },
        @{ Name='UserMailboxCount'; Label='Kullanıcı' },
        @{ Name='SharedMailboxCount'; Label='Paylaşılan' },
        @{ Name='OtherMailboxCount'; Label='Diğer' },
        @{ Name='ArchiveEnabledCount'; Label='Arşiv etkin' },
        @{ Name='AutoExpandingArchiveCount'; Label='Otomatik genişleyen arşiv' }
    )
    $mbxSummary = @(
        @{ Label='Veritabanı'; Value=$script:Results.Count },
        @{ Label='Posta kutusu'; Value=$totalMailboxes; Tone='info' },
        @{ Label='Arşiv'; Value=$totalArchive; Tone='ok' }
    )
    $mbxNotes = @(
        'Exchange Online bulut mimarisinde fiziksel veritabanı yönetimi Microsoft tarafından yapılır; bu rapor posta kutusu yerleşimini özetler.',
        'Arşiv etkin kullanıcı oranını ve otomatik genişleyen arşiv kullanımını düzenli izleyin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Exchange Online Posta Kutusu Dağılımı Raporu' `
        -Subtitle 'Posta kutularının veritabanı yerleşimi ve arşiv durumu' `
        -BaseName 'Exchange_PostaKutusu_Dagilimi' `
        -Columns $mbxCols -Summary $mbxSummary -Notes $mbxNotes `
        -BadgeRules @{ ArchiveEnabledCount = @{ '0' = '' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No mailboxes found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
