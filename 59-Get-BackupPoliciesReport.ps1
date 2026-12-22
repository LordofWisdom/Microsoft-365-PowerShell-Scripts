<#
====================================================================================
Script Name: 59-Get-BackupPoliciesReport.ps1
Description: Microsoft 365 Backup koruma ilkeleri (Exchange, SharePoint, OneDrive)
Status : Pre-release (v0.x) - not yet validated against a live tenant; see README "Bilinen sorunlar"
Last Updated: 2026-07-15
====================================================================================

REQUIREMENTS:
• PowerShell 5.1 or higher
• Microsoft.Graph.Authentication modülü
• Graph izni: BackupRestore-Configuration.Read.All (v1.0 solutions/backupRestore/protectionPolicies)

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
Write-Host "Microsoft 365 Backup Policies Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('BackupRestore-Configuration.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Retrieving backup protection policies..." -ForegroundColor Cyan
$script:Results = @()

# v1.0: tum ilkeler tek koleksiyonda; is yuku @odata.type ile ayrilir (Learn: backuprestoreroot-list-protectionpolicies).
$workloadByType = @{
    '#microsoft.graph.exchangeProtectionPolicy' = 'Exchange Online'
    '#microsoft.graph.sharePointProtectionPolicy' = 'SharePoint Online'
    '#microsoft.graph.oneDriveForBusinessProtectionPolicy' = 'OneDrive for Business'
}

try {
    $policies = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/solutions/backupRestore/protectionPolicies')

    foreach ($p in $policies) {
        $odataType = [string](Get-M365PropValue $p '@odata.type')
        $workload = if ($workloadByType.ContainsKey($odataType)) { $workloadByType[$odataType] } elseif ($odataType) { $odataType -replace '^#microsoft\.graph\.', '' } else { 'Bilinmiyor' }

        # protectionPolicyStatus: inactive, activeWithErrors, updating, active
        $status = [string](Get-M365PropValue $p 'status')
        if ($EnabledOnly -and $status -notin @('active','activeWithErrors')) { continue }

        # retentionSettings: { interval (ISO 8601 yineleme), period (ISO 8601 sure) } koleksiyonu
        $retention = @(Get-M365PropValue $p 'retentionSettings' | Where-Object { $null -ne $_ } | ForEach-Object {
            $interval = [string](Get-M365PropValue $_ 'interval')
            $period = [string](Get-M365PropValue $_ 'period')
            if ($interval) { "$interval -> $period" } else { $period }
        }) -join '; '

        $createdBy = [string](Get-M365PropPath $p 'createdBy.user.displayName')
        if (-not $createdBy) { $createdBy = [string](Get-M365PropPath $p 'createdBy.application.displayName') }
        $modifiedBy = [string](Get-M365PropPath $p 'lastModifiedBy.user.displayName')
        if (-not $modifiedBy) { $modifiedBy = [string](Get-M365PropPath $p 'lastModifiedBy.application.displayName') }

        $script:Results += [PSCustomObject]@{
            Workload = $workload
            PolicyName = Get-M365PropValue $p 'displayName'
            Status = $status
            CreatedBy = $createdBy
            CreatedDateTime = Get-M365PropValue $p 'createdDateTime'
            LastModifiedBy = $modifiedBy
            LastModifiedDateTime = Get-M365PropValue $p 'lastModifiedDateTime'
            PolicyId = Get-M365PropValue $p 'id'
            RetentionDescription = $retention
        }
    }

    foreach ($wl in @('Exchange Online','SharePoint Online','OneDrive for Business')) {
        $n = @($script:Results | Where-Object { $_.Workload -eq $wl }).Count
        Write-Host "  ${wl}: $n policy(ies)" -ForegroundColor White
    }
    Write-Host ""
}
catch {
    Write-Host "Error retrieving backup policies: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving backup policies: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    # activeWithErrors: bazi birimler korunuyor, bazilari korunmuyor (Learn: protectionPolicyStatus)
    $activeCount = @($script:Results | Where-Object { $_.Status -in @('active','activeWithErrors') }).Count
    $withErrors = @($script:Results | Where-Object { $_.Status -eq 'activeWithErrors' }).Count
    $inactiveCount = $script:Results.Count - $activeCount
    $workloadCount = @($script:Results | Select-Object -ExpandProperty Workload -Unique).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Backup Policies Summary:" -ForegroundColor Green
    Write-Host "  Total policies: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor Green
    Write-Host "  Inactive: $inactiveCount" -ForegroundColor Yellow
    Write-Host "  Workloads covered: $workloadCount" -ForegroundColor White

    $bpCols = @(
        @{ Name='Workload'; Label='İş yükü' },
        @{ Name='PolicyName'; Label='İlke adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='RetentionDescription'; Label='Saklama' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedBy'; Label='Son değiştiren' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='PolicyId'; Label='İlke kimliği' }
    )
    $bpSummary = @(
        @{ Label='İlke'; Value=$script:Results.Count },
        @{ Label='Etkin'; Value=$activeCount; Tone='ok' },
        @{ Label='Hatalı etkin'; Value=$withErrors; Tone=$(if ($withErrors -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='İş yükü'; Value=$workloadCount; Tone='info' }
    )
    $bpNotes = @(
        'Microsoft 365 Backup ilkeleri Exchange/SharePoint/OneDrive verilerini korur; etkin olmayan ilkeleri kontrol edin.',
        '"activeWithErrors": ilkedeki birimlerin bir kısmı korunmuyor. "Saklama" sütunu yedekleme sıklığı -> saklama süresi (ISO 8601) biçimindedir.',
        'Kritik iş yüklerinin ilke kapsamına alındığını ve saklama sürelerinin uyumluluk gereksinimlerine uyduğunu doğrulayın.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Yedekleme İlkeleri Raporu' `
        -Subtitle 'Exchange, SharePoint ve OneDrive koruma ilkeleri' `
        -BaseName 'M365_Yedekleme_Ilkeleri' `
        -Columns $bpCols -Summary $bpSummary -Notes $bpNotes `
        -BadgeRules @{ Status = @{ 'active' = 'ok'; 'activeWithErrors' = 'warn'; 'updating' = 'info'; 'inactive' = 'warn' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No backup policies found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
