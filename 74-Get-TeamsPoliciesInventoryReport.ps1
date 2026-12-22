<#
====================================================================================
Script Name: 74-Get-TeamsPoliciesInventoryReport.ps1
Description: Microsoft Teams meeting, messaging and calling policy inventory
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
    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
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
Write-Host "Microsoft Teams Policies Inventory" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftTeams")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365TeamsPolicy
}
catch {
    Write-Host "Error retrieving Teams policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Teams policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$meetingCount = $report.Summary.MeetingCount
$messagingCount = $report.Summary.MessagingCount
$callingCount = $report.Summary.CallingCount

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Teams Policies Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Meeting: $meetingCount" -ForegroundColor White
    Write-Host "  Messaging: $messagingCount" -ForegroundColor White
    Write-Host "  Calling: $callingCount" -ForegroundColor White

    $teamPolCols = @(
        @{ Name='PolicyType'; Label='İlke türü' },
        @{ Name='Identity'; Label='Kimlik' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='KeySettings'; Label='Önemli ayarlar' }
    )
    $teamPolSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Toplantı'; Value=$meetingCount; Tone='info' },
        @{ Label='Mesajlaşma'; Value=$messagingCount; Tone='info' },
        @{ Label='Arama'; Value=$callingCount; Tone='info' }
    )
    $teamPolNotes = @(
        'Teams ilkeleri kullanıcı/gruplara atanır; atanmamış kullanıcılar Global (Org-wide default) ilkeyi kullanır.',
        'Anonim katılım, dış katılımcı kontrolü ve kayıt gibi ayarları kurumsal politikaya göre gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Teams İlkeleri Envanteri' `
        -Subtitle 'Toplantı, mesajlaşma ve arama ilkeleri' `
        -BaseName 'Teams_Ilkeleri' `
        -Columns $teamPolCols -Summary $teamPolSummary -Notes $teamPolNotes `
        -BadgeRules @{ PolicyType = @{ 'Toplantı' = 'info'; 'Mesajlaşma' = 'info'; 'Arama' = 'info' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Teams policies found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
