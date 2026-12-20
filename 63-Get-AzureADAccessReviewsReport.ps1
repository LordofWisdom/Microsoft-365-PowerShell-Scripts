<#
====================================================================================
Script Name: 63-Get-AzureADAccessReviewsReport.ps1
Description: Entra ID access review definitions report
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
    [ValidateSet("NotStarted","InProgress","Completed","Applied","All")]
    [string]$Status = "All",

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
Write-Host "Entra ID Access Reviews Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('AccessReview.Read.All','Directory.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

$script:Results = @()

Write-Host "Retrieving access review definitions..." -ForegroundColor Cyan

try {
    $uri = 'https://graph.microsoft.com/v1.0/identityGovernance/accessReviews/definitions'
    $definitions = @(Get-M365GraphAll -Uri $uri)
    $total = $definitions.Count
    Write-Host "Found $total access review definition(s).`n" -ForegroundColor Green

    foreach ($def in $definitions) {
        $defStatus = [string](Get-M365PropValue $def 'status')
        if ($Status -ne "All" -and $defStatus -ne $Status) { continue }

        $reviewers = @(Get-M365PropValue $def 'reviewers' | Where-Object { $null -ne $_ })

        # Liste yaniti 'instances' iliskisini icermez (Learn: accessReviewScheduleDefinition, List);
        # bu yuzden ornek sayisi raporlanmaz. v1.0'da 'description' yok: descriptionForAdmins.
        $script:Results += [PSCustomObject]@{
            ReviewName = Get-M365PropValue $def 'displayName'
            Status = $defStatus
            ScopeQuery = Get-M365PropPath $def 'scope.query'
            ReviewerCount = $reviewers.Count
            CreatedDateTime = Get-M365PropValue $def 'createdDateTime'
            LastModifiedDateTime = Get-M365PropValue $def 'lastModifiedDateTime'
            Description = Get-M365PropValue $def 'descriptionForAdmins'
            ReviewId = Get-M365PropValue $def 'id'
        }
    }

    Write-Host "Retrieved $($script:Results.Count) record(s) after filtering.`n" -ForegroundColor Green
}
catch {
    Write-Host "Error retrieving access reviews: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving access reviews: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

if ($script:Results.Count -gt 0) {
    $inProgress = @($script:Results | Where-Object { $_.Status -eq 'InProgress' }).Count
    $completed = @($script:Results | Where-Object { $_.Status -in @('Completed','Applied') }).Count

    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Access Reviews Summary:" -ForegroundColor Green
    Write-Host "  Total Reviews: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  In Progress: $inProgress" -ForegroundColor Yellow
    Write-Host "  Completed: $completed" -ForegroundColor Green

    $arCols = @(
        @{ Name='ReviewName'; Label='İnceleme adı' },
        @{ Name='Status'; Label='Durum' },
        @{ Name='ScopeQuery'; Label='Kapsam sorgusu' },
        @{ Name='ReviewerCount'; Label='İnceleyici sayısı' },
        @{ Name='CreatedDateTime'; Label='Oluşturulma' },
        @{ Name='LastModifiedDateTime'; Label='Son değişiklik' },
        @{ Name='Description'; Label='Açıklama' },
        @{ Name='ReviewId'; Label='İnceleme kimliği' }
    )
    $arSummary = @(
        @{ Label='İnceleme'; Value=$script:Results.Count },
        @{ Label='Devam eden'; Value=$inProgress; Tone=$(if ($inProgress -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Tamamlanan'; Value=$completed; Tone='ok' }
    )
    $arNotes = @(
        'Erişim gözden geçirmeleri, misafir/ayrıcalıklı erişimlerin düzenli olarak onaylanmasını sağlar.',
        'Süresi geçmiş veya tekrarlamayan incelemeleri yeniden planlayın; sonuçları uygulayın.',
        'Veri Graph v1.0 accessReviews/definitions kaynağındandır. Liste yanıtı inceleme örneklerini (instances) içermediği için örnek sayısı raporlanmaz; "Açıklama" yöneticiler için açıklamadır (descriptionForAdmins).'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Entra ID Erişim Gözden Geçirmeleri Raporu' `
        -Subtitle 'Erişim incelemesi tanımları, durumları ve kapsamları' `
        -BaseName 'Entra_Erisim_Gozden_Gecirmeleri' `
        -Columns $arCols -Summary $arSummary -Notes $arNotes `
        -BadgeRules @{ Status = @{ 'NotStarted' = 'info'; 'InProgress' = 'warn'; 'Completed' = 'ok'; 'Applied' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No access reviews found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect
Write-Host "Completed.`n" -ForegroundColor Green
