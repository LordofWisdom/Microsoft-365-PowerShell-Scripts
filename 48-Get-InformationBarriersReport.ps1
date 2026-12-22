<#
====================================================================================
Script Name: 48-Get-InformationBarriersReport.ps1
Description: Purview Bilgi Engelleri (Information Barriers) ilkeleri ve segmentleri
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• ExchangeOnlineManagement modülü
• Security & Compliance (IPPS) uygun yönetici izinleri

====================================================================================
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false, HelpMessage="Yalnızca etkin ilkeler")]
    [switch]$EnabledOnly,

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
Write-Host "Information Barriers Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    $null = Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving information barrier policies and segments..." -ForegroundColor Cyan
$script:Results = @()

try {
    $policies = @(Get-InformationBarrierPolicy -ErrorAction Stop)
    Write-Host "Found $($policies.Count) policy(ies).`n" -ForegroundColor Green

    $progressCounter = 0
    foreach ($p in $policies) {
        $progressCounter++
        if ($policies.Count -gt 0) {
            Write-Progress -Activity "Processing Policies" -Status "Policy $progressCounter of $($policies.Count)" -PercentComplete (($progressCounter / $policies.Count) * 100)
        }

        $state = [string](Get-M365PropValue $p 'State')
        if ($EnabledOnly -and $state -ne 'Active') { continue }

        # Learn (New-/Get-InformationBarrierPolicy): AssignedSegment, SegmentsBlocked, SegmentsAllowed.
        $blocked = @(Get-M365PropValue $p 'SegmentsBlocked' | Where-Object { $_ })
        $allowed = @(Get-M365PropValue $p 'SegmentsAllowed' | Where-Object { $_ })

        $script:Results += [PSCustomObject]@{
            PolicyName = Get-M365PropValue $p 'Name'
            State = $state
            AssignedSegment = (@(Get-M365PropValue $p 'AssignedSegment') -join '; ')
            SegmentsBlocked = $blocked -join '; '
            SegmentsAllowed = $allowed -join '; '
            Comment = Get-M365PropValue $p 'Comment'
            CreatedBy = Get-M365PropValue $p 'CreatedBy'
            WhenCreated = Get-M365PropValue $p 'WhenCreated'
            PolicyId = Get-M365PropValue $p 'Guid'
        }
    }

    Write-Progress -Activity "Processing Policies" -Completed
}
catch {
    Write-Host "Error retrieving policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $activeCount = @($script:Results | Where-Object { $_.State -eq 'Active' }).Count
    $inactiveCount = @($script:Results | Where-Object { $_.State -eq 'Inactive' }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Information Barriers Summary:" -ForegroundColor Green
    Write-Host "  Total Policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor Green
    Write-Host "  Inactive: $inactiveCount" -ForegroundColor Yellow

    $ibCols = @(
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='State'; Label='Durum' },
        @{ Name='AssignedSegment'; Label='Atanan segment' },
        @{ Name='SegmentsBlocked'; Label='Engellenen segmentler' },
        @{ Name='SegmentsAllowed'; Label='İzin verilen segmentler' },
        @{ Name='Comment'; Label='Açıklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='WhenCreated'; Label='Oluşturulma' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $ibSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeCount; Tone='ok' },
        @{ Label='Etkin değil'; Value=$inactiveCount; Tone=$(if ($inactiveCount -gt 0) { 'warn' } else { 'ok' }) }
    )
    $ibNotes = @(
        'Bilgi engelleri, segmentler arası iletişimi kısıtlar; ilkelerin etkin (Active) olduğundan emin olun.',
        'Segment üyeliklerini HR/CRM verileriyle güncel tutun; ilke değişikliklerini düzenli gözden geçirin.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Bilgi Engelleri (Information Barriers) Raporu' `
        -Subtitle 'Segmentler arası iletişim ilkeleri ve durumları' `
        -BaseName 'Bilgi_Engelleri' `
        -Columns $ibCols -Summary $ibSummary -Notes $ibNotes `
        -BadgeRules @{ State = @{ 'Active' = 'ok'; 'Inactive' = 'warn'; 'Removing' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No information barrier policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
