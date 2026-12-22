<#
====================================================================================
Script Name: 50-Get-MicrosoftSecureScoreReport.ps1
Description: Microsoft Secure Score and security control recommendations report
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
Write-Host "Microsoft Secure Score Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('SecurityEvents.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()
$currentScore = $null
$maxScore = $null
$percentage = $null

Write-Host "Retrieving Microsoft Secure Score..." -ForegroundColor Cyan

try {
    $scores = @(Get-M365GraphAll -Uri 'https://graph.microsoft.com/v1.0/security/secureScores')
    if ($scores.Count -eq 0) {
        throw "Secure Score verisi bulunamadı."
    }

    # Latest score entry
    $latest = $scores[0]
    $currentScore = Get-M365PropValue $latest 'currentScore'
    $maxScore = Get-M365PropValue $latest 'maxScore'

    if ($null -ne $currentScore -and $null -ne $maxScore -and [double]$maxScore -gt 0) {
        $percentage = [math]::Round((([double]$currentScore / [double]$maxScore) * 100), 1)
    }

    Write-Host "Current Secure Score: $currentScore / $maxScore" -ForegroundColor Green

    $controlScores = @(Get-M365PropValue $latest 'controlScores' | Where-Object { $null -ne $_ })

    if ($controlScores.Count -gt 0) {
        Write-Host "Found $($controlScores.Count) control score(s). Processing...`n" -ForegroundColor Green

        foreach ($control in $controlScores) {
            $controlScore = Get-M365PropValue $control 'score'
            $controlMax = Get-M365PropValue $control 'maxScore'
            $controlPercent = if ($null -ne $controlScore -and $null -ne $controlMax -and [double]$controlMax -gt 0) {
                [math]::Round((([double]$controlScore / [double]$controlMax) * 100), 1)
            } else { $null }

            $script:Results += [PSCustomObject]@{
                ControlName = Get-M365PropValue $control 'controlName'
                ControlCategory = Get-M365PropValue $control 'controlCategory'
                Score = $controlScore
                MaxScore = $controlMax
                Percentage = if ($null -ne $controlPercent) { "$controlPercent%" } else { "N/A" }
                Description = Get-M365PropValue $control 'description'
                ScoreDate = Get-M365PropValue $latest 'createdDateTime'
                ActiveUserCount = Get-M365PropValue $latest 'activeUserCount'
                LicensedUserCount = Get-M365PropValue $latest 'licensedUserCount'
            }
        }
    }
    else {
        $script:Results += [PSCustomObject]@{
            ControlName = "Genel Secure Score"
            ControlCategory = "Overall"
            Score = $currentScore
            MaxScore = $maxScore
            Percentage = if ($null -ne $percentage) { "$percentage%" } else { "N/A" }
            Description = "Kontrol bazında puan verisi dönmedi."
            ScoreDate = Get-M365PropValue $latest 'createdDateTime'
            ActiveUserCount = Get-M365PropValue $latest 'activeUserCount'
            LicensedUserCount = Get-M365PropValue $latest 'licensedUserCount'
        }
    }
}
catch {
    Write-Host "Error retrieving Secure Score: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Note: SecurityEvents.Read.All izni ve uygun lisans gerekir.`n" -ForegroundColor Yellow
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving Secure Score: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Secure Score Summary:" -ForegroundColor Green
    Write-Host "  Current Score: $currentScore" -ForegroundColor White
    Write-Host "  Maximum Score: $maxScore" -ForegroundColor White
    if ($null -ne $percentage) {
        Write-Host "  Percentage: $percentage%" -ForegroundColor $(if ($percentage -ge 70) { "Green" } elseif ($percentage -ge 40) { "Yellow" } else { "Red" })
    }
    Write-Host "  Controls: $($script:Results.Count)" -ForegroundColor White

    $ssCols = @(
        @{ Name='ControlName'; Label='Kontrol' },
        @{ Name='ControlCategory'; Label='Kategori' },
        @{ Name='Score'; Label='Puan' },
        @{ Name='MaxScore'; Label='Maksimum' },
        @{ Name='Percentage'; Label='Yüzde' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='ScoreDate'; Label='Puan tarihi' },
        @{ Name='ActiveUserCount'; Label='Etkin kullanıcı' },
        @{ Name='LicensedUserCount'; Label='Lisanslı kullanıcı' }
    )
    $ssSummary = @(
        @{ Label='Güncel puan'; Value=$currentScore; Tone=$(if ($null -ne $percentage -and $percentage -ge 70) { 'ok' } elseif ($null -ne $percentage -and $percentage -ge 40) { 'warn' } else { 'bad' }) },
        @{ Label='Maksimum'; Value=$maxScore; Tone='info' },
        @{ Label='Yüzde'; Value=$(if ($null -ne $percentage) { "$percentage%" } else { 'N/A' }); Tone='info' },
        @{ Label='Kontrol'; Value=$script:Results.Count; Tone='info' }
    )
    $ssNotes = @(
        'Secure Score, güvenlik duruşunuzu ölçer; düşük puanlı kontrolleri önceliklendirerek iyileştirin.',
        'Kontrol puanları Microsoft tarafından günlük olarak yeniden hesaplanır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft Secure Score Raporu' `
        -Subtitle 'Güvenlik puanı ve kontrol bazında puan dağılımı' `
        -BaseName 'Microsoft_Secure_Score' `
        -Columns $ssCols -Summary $ssSummary -Notes $ssNotes `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No Secure Score data found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
