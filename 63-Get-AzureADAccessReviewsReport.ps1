<#
.SYNOPSIS
    Entra ID erişim gözden geçirmelerini listeler.

.DESCRIPTION
    Gözden geçirme tanımlarını durumlarıyla yazar. Kişi bazında verilen kararları okumaz.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Status
    Yalnızca bu durumdaki gözden geçirmeler. Varsayılan: All.

.PARAMETER OutputDirectory
    Raporun kaydedileceği klasör. Verilmezse M365_REPORT_DIR ortam değişkeni kullanılır; o da yoksa
    klasör ekranda sorulur. Klasöre yazılamazsa rapor Masaüstüne kaydedilir.

.PARAMETER NoPrompt
    Klasör sormaz ve bitince raporu açmaz. -OutputDirectory ve M365_REPORT_DIR boşsa rapor
    Masaüstüne kaydedilir.

.PARAMETER Disconnect
    Script bitince açık Microsoft 365 oturumlarını kapatır. Verilmezse oturum sonraki raporlar için
    açık kalır.

.EXAMPLE
    .\63-Get-AzureADAccessReviewsReport.ps1 -Status InProgress

    Süren gözden geçirmeleri listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: AccessReview.Read.All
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
    $null = Connect-M365GraphService -Scopes @('AccessReview.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365AccessReview -Status $Status
}
catch {
    Write-Host "Error retrieving access reviews: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving access reviews: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$inProgress = $report.Summary.InProgress
$completed = $report.Summary.Completed

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Access Reviews Summary:" -ForegroundColor Green
    Write-Host "  Total Reviews: $($report.Rows.Count)" -ForegroundColor White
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
        @{ Label='İnceleme'; Value=$report.Rows.Count },
        @{ Label='Devam eden'; Value=$inProgress; Tone=$(if ($inProgress -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Tamamlanan'; Value=$completed; Tone='ok' }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Entra ID Erişim Gözden Geçirmeleri Raporu' `
        -Subtitle 'Erişim incelemesi tanımları, durumları ve kapsamları' `
        -BaseName 'Entra_Erisim_Gozden_Gecirmeleri' `
        -Columns $arCols -Summary $arSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ Status = @{ 'NotStarted' = 'info'; 'InProgress' = 'warn'; 'Completed' = 'ok'; 'Applied' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No access reviews found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
