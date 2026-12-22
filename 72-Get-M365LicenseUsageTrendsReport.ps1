<#
.SYNOPSIS
    Lisansların kullanım oranını listeler.

.DESCRIPTION
    Her SKU için toplam, atanmış ve boştaki lisans sayısını yazar.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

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
    .\72-Get-M365LicenseUsageTrendsReport.ps1

    Lisans kullanımını raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Identity.DirectoryManagement
    Graph izinleri: LicenseAssignment.Read.All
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
Write-Host "Microsoft 365 License Usage Report" -ForegroundColor Green
Write-Host "====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Identity.DirectoryManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('LicenseAssignment.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}

try {
    $report = Get-M365LicenseUsage
}
catch {
    Write-Host "Error retrieving SKUs: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving SKUs: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}

$totalAssigned = $report.Summary.TotalAssigned
$totalSeats = $report.Summary.TotalSeats
$overallUtilization = $report.Summary.OverallUtilization
$freeSeats = $report.Summary.FreeSeats

if ($report.Rows.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "License Usage Summary:" -ForegroundColor Green
    Write-Host "  SKUs: $($report.Rows.Count)" -ForegroundColor White
    Write-Host "  Assigned: $totalAssigned / $totalSeats" -ForegroundColor White
    Write-Host "  Free Seats: $freeSeats" -ForegroundColor Yellow
    Write-Host "  Overall Utilization: $overallUtilization%" -ForegroundColor Green

    $licCols = @(
        @{ Name='FriendlyName'; Label='Lisans' },
        @{ Name='SkuPartNumber'; Label='SKU kodu' },
        @{ Name='Assigned'; Label='Atanan' },
        @{ Name='EnabledSeats'; Label='Toplam koltuk' },
        @{ Name='AvailableSeats'; Label='Boş koltuk' },
        @{ Name='Utilization'; Label='Doluluk' },
        @{ Name='ServicePlanCount'; Label='Hizmet planı sayısı' },
        @{ Name='Suspended'; Label='Askıda' },
        @{ Name='Warning'; Label='Uyarı' },
        @{ Name='SkuId'; Label='SKU kimliği' }
    )
    $licSummary = @(
        @{ Label='SKU'; Value=$report.Rows.Count },
        @{ Label='Atanan koltuk'; Value=$totalAssigned; Tone='ok' },
        @{ Label='Boş koltuk'; Value=$freeSeats; Tone=$(if ($freeSeats -gt 0) { 'warn' } else { 'ok' }) },
        @{ Label='Doluluk'; Value="$overallUtilization%"; Tone='info' }
    )

    $null = Export-M365Report -Data $report.Rows `
        -Title 'Microsoft 365 Lisans Kullanım Raporu' `
        -Subtitle 'SKU bazında atanan, boş ve toplam koltuklar' `
        -BaseName 'M365_Lisans_Kullanim' `
        -Columns $licCols -Summary $licSummary -Notes $report.Notes -ReadErrors $report.ReadErrors `
        -BadgeRules @{ AvailableSeats = @{ '0' = 'ok' } } `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No license SKUs found." -ForegroundColor Yellow
}

# Cleanup (varsayilan: bagli birak; -Disconnect verilirse kapat)
Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
