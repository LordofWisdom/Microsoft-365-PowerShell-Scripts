<#
.SYNOPSIS
    Hizmetlere göre etkin kullanıcı sayılarını listeler.

.DESCRIPTION
    Exchange, Teams, SharePoint, OneDrive ve Yammer için etkin kullanıcı sayılarını yazar. Kullanıcı
    adı içermez.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER Period
    Rapor dönemi (gün). Varsayılan: 30.

.PARAMETER IncludeStorageMetrics
    OneDrive depolama kullanımını da okur.

.PARAMETER IncludeTrendAnalysis
    Dönemin ilk ve son kaydı arasındaki değişim yüzdesini hesaplar.

.PARAMETER DetailedBreakdown
    Etkisiz: ek kırılım üretilmez. Eski komutlar bozulmasın diye kabul edilir.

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
    .\57-Get-M365UsageAnalyticsReport.ps1 -Period 90 -IncludeTrendAnalysis

    Son 90 günü değişim yüzdesiyle raporlar.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: Microsoft.Graph.Authentication
    Graph izinleri: Reports.Read.All
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("7","30","90","180")]
    [string]$Period = "30",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeStorageMetrics,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeTrendAnalysis,

    [Parameter(Mandatory=$false, HelpMessage="ETKİSİZ: ek kırılım üretilmez (geriye uyumluluk için kabul edilir)")]
    [switch]$DetailedBreakdown,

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

Register-M365IgnoredParameter -BoundParameters $PSBoundParameters -Parameters ([ordered]@{
    DetailedBreakdown = 'Ek kırılım üretilmez; rapor her zaman hizmet bazında kullanıcı sayılarını içerir.'
})

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Microsoft 365 Usage Analytics Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("Microsoft.Graph.Authentication")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
try {
    $null = Connect-M365GraphService -Scopes @('Reports.Read.All')
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365UsageAnalytics -Period $Period -IncludeStorageMetrics:$IncludeStorageMetrics `
        -IncludeTrendAnalysis:$IncludeTrendAnalysis
}
catch {
    Write-Host "Error retrieving usage data: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error retrieving usage data: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$totalActiveUsers = $report.Summary.TotalActiveUsers
$exchangeUsers = $report.Summary.ExchangeUsers
$teamsUsers = $report.Summary.TeamsUsers
$sharePointUsers = $report.Summary.SharePointUsers
$oneDriveUsers = $report.Summary.OneDriveUsers
$growthRate = $report.Summary.GrowthRate
$storageGB = $report.Summary.StorageGB

if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "M365 Usage Analytics Summary:" -ForegroundColor Green
    Write-Host "  Report Period: Last $Period days" -ForegroundColor White
    Write-Host "  Total Active Users: $totalActiveUsers" -ForegroundColor Green
    Write-Host "`n  Service Breakdown:" -ForegroundColor Cyan
    Write-Host "    Exchange Active Users: $exchangeUsers" -ForegroundColor White
    Write-Host "    Teams Active Users: $teamsUsers" -ForegroundColor White
    Write-Host "    SharePoint Active Users: $sharePointUsers" -ForegroundColor White
    Write-Host "    OneDrive Active Users: $oneDriveUsers" -ForegroundColor White

    $usageCols = @(
        @{ Name='ReportDate'; Label='Rapor tarihi' },
        @{ Name='ReportPeriod'; Label='Dönem' },
        @{ Name='Office365Active'; Label='Office 365 etkin' },
        @{ Name='ExchangeActive'; Label='Exchange etkin' },
        @{ Name='ExchangeAdoption'; Label='Exchange benimseme' },
        @{ Name='TeamsActive'; Label='Teams etkin' },
        @{ Name='TeamsAdoption'; Label='Teams benimseme' },
        @{ Name='SharePointActive'; Label='SharePoint etkin' },
        @{ Name='SharePointAdoption'; Label='SharePoint benimseme' },
        @{ Name='OneDriveActive'; Label='OneDrive etkin' },
        @{ Name='OneDriveAdoption'; Label='OneDrive benimseme' },
        @{ Name='YammerActive'; Label='Yammer etkin' }
    )
    $usageSummary = @(
        @{ Label='Dönem'; Value="Son $Period gün"; Tone='info' },
        @{ Label='Etkin kullanıcı'; Value=$totalActiveUsers; Tone='ok' },
        @{ Label='Exchange'; Value=$exchangeUsers; Tone='info' },
        @{ Label='Teams'; Value=$teamsUsers; Tone='info' },
        @{ Label='SharePoint'; Value=$sharePointUsers; Tone='info' },
        @{ Label='OneDrive'; Value=$oneDriveUsers; Tone='info' }
    )
    if ($null -ne $growthRate) {
        $usageSummary += @{ Label='Büyüme'; Value="$growthRate%"; Tone=$(if ($growthRate -ge 0) { 'ok' } else { 'warn' }) }
    }
    if ($null -ne $storageGB) {
        $usageSummary += @{ Label='OneDrive depolama (GB)'; Value=$storageGB; Tone='info' }
    }
    $usageNotes = @(
        'Etkin kullanıcı sayıları Microsoft 365 kullanım raporlarından alınır; veriler 24-48 saat gecikmeli olabilir.',
        'Benimseme oranları, ilgili hizmetin etkin kullanıcı sayısının Office 365 etkin kullanıcı sayısına oranıdır.'
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Kullanım Analitiği Raporu' `
        -Subtitle "Hizmet bazında etkin kullanıcılar ve benimseme — son $Period gün" `
        -BaseName 'M365_Kullanim_Analitigi' `
        -Columns $usageCols -Summary $usageSummary -Notes $usageNotes `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No usage data found for the specified period." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Script completed successfully.`n" -ForegroundColor Green
