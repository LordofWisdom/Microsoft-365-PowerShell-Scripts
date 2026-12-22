<#
====================================================================================
Script Name: 36-Get-M365eDiscoveryCasesReport.ps1
Description: eDiscovery cases, members, searches, and holds report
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
    [ValidateSet("Active","Closed","All")]
    [string]$CaseStatus = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeHolds,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda oturumları kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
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
Write-Host "M365 eDiscovery Cases Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Security & Compliance..." -ForegroundColor Cyan
try {
    Connect-M365Compliance
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$activeCount = 0
$closedCount = 0
$caseTotal = 0
$premiumFailed = $false

try {
    # Learn: -CaseType verilmezse yalnizca eDiscovery (Standard) davalari doner; Premium ayri okunur.
    $cases = @(Get-ComplianceCase -ErrorAction Stop)
    $cases += @(Invoke-M365Read -Source 'eDiscovery Premium davaları (Get-ComplianceCase -CaseType AdvancedEdiscovery)' -Failed ([ref]$premiumFailed) -ScriptBlock { Get-ComplianceCase -CaseType AdvancedEdiscovery } | Where-Object { $null -ne $_ })
    $caseTotal = $cases.Count

    Write-Host "Found $caseTotal case(s).`n" -ForegroundColor Green

    foreach ($case in $cases) {
        $status = [string](Get-M365PropValue $case 'Status')

        if ($status -eq "Active") { $activeCount++ } else { $closedCount++ }

        if ($CaseStatus -ne "All" -and $status -ne $CaseStatus) { continue }

        $caseName = [string](Get-M365PropValue $case 'Name')
        $membersFailed = $searchesFailed = $holdsFailed = $false
        $members = @(Invoke-M365Read -Source 'eDiscovery dava üyeleri (Get-ComplianceCaseMember)' -Failed ([ref]$membersFailed) -ScriptBlock { Get-ComplianceCaseMember -Case $caseName })
        # Learn: Get-ComplianceSearch -Case yalnizca Standard davalar icindir; Premium icin sayi bos kalir.
        $isPremium = [string](Get-M365PropValue $case 'CaseType') -eq 'AdvancedEdiscovery'
        $searches = if ($isPremium) { @() } else { @(Invoke-M365Read -Source 'eDiscovery aramaları (Get-ComplianceSearch)' -Failed ([ref]$searchesFailed) -ScriptBlock { Get-ComplianceSearch -Case $caseName }) }

        $holds = "Not Retrieved"
        $holdCount = $null

        if ($IncludeHolds) {
            $caseHolds = @(Invoke-M365Read -Source 'eDiscovery saklama tutmaları (Get-CaseHoldPolicy)' -Failed ([ref]$holdsFailed) -ScriptBlock { Get-CaseHoldPolicy -Case $caseName })
            $holdCount = if ($holdsFailed) { $null } else { $caseHolds.Count }
            $holds = if ($holdsFailed) { 'Okunamadı' } elseif ($holdCount -gt 0) { (@($caseHolds | ForEach-Object { Get-M365PropValue $_ 'Name' }) | Where-Object { $_ }) -join "; " } else { "None" }
        }

        $script:Results += [PSCustomObject]@{
            CaseName = $caseName
            Status = $status
            CaseType = Get-M365PropValue $case 'CaseType'
            CreatedDateTime = Get-M365PropValue $case 'CreatedDateTime'
            ClosedDateTime = Get-M365PropValue $case 'ClosedDateTime'
            CreatedBy = Get-M365PropValue $case 'CreatedBy'
            MemberCount = if ($membersFailed) { $null } else { $members.Count }
            SearchCount = if ($searchesFailed -or $isPremium) { $null } else { @($searches).Count }
            HoldCount = $holdCount
            Holds = $holds
            Description = Get-M365PropValue $case 'Description'
            CaseId = Get-M365PropValue $case 'Identity'
        }
    }
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "eDiscovery Summary:" -ForegroundColor Green
    Write-Host "  Total Cases: $caseTotal" -ForegroundColor White
    Write-Host "  Active: $activeCount" -ForegroundColor Green
    Write-Host "  Closed: $closedCount" -ForegroundColor Yellow
    Write-Host "  Total Searches: $(($script:Results | Measure-Object -Property SearchCount -Sum).Sum)" -ForegroundColor White

    if ($IncludeHolds) {
        Write-Host "  Total Holds: $(($script:Results | Measure-Object -Property HoldCount -Sum).Sum)" -ForegroundColor Cyan
    }

    $edCols = @(
        @{ Name='CaseName'; Label='Dava adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='CaseType'; Label='Dava türü' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='ClosedDateTime'; Label='Kapanma' },
        @{ Name='CreatedBy'; Label='Oluşturan' },
        @{ Name='MemberCount'; Label='Üye sayısı' },
        @{ Name='SearchCount'; Label='Arama sayısı' },
        @{ Name='HoldCount'; Label='Bekletme sayısı' },
        @{ Name='Holds'; Label='Bekletmeler' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='CaseId'; Label='Dava kimliği' }
    )
    $edSummary = @(
        @{ Label='Dava'; Value=$script:Results.Count },
        @{ Label='Aktif'; Value=$activeCount; Tone=$(if ($activeCount -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Kapalı'; Value=$closedCount; Tone='info' },
        @{ Label='Arama'; Value=($script:Results | Measure-Object -Property SearchCount -Sum).Sum; Tone='info' }
    )
    $edNotes = @(
        'eDiscovery davaları, bekletmeleri ve aramaları yasal/uyumluluk süreçleri için kritiktir; erişimi sınırlı tutun.',
        'Aktif bekletmeler saklama süresini uzatabilir; kapatılan davalarda gereksiz bekletmeleri kaldırın.',
        'Rapor eDiscovery Standard ve Premium davalarını kapsar. Arama sayısı yalnızca Standard davalarda okunabilir; Premium davalarda boş kalır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 eDiscovery Davaları Raporu' `
        -Subtitle 'Davalar, üyeler, aramalar ve isteğe bağlı bekletmeler' `
        -BaseName 'M365_eDiscovery_Davalari' `
        -Columns $edCols -Summary $edSummary -Notes $edNotes `
        -BadgeRules @{ Status = @{ 'Active' = 'warn'; 'Closed' = 'info' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No cases found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
