<#
.SYNOPSIS
    Power BI çalışma alanlarını listeler.

.DESCRIPTION
    Kurumdaki bütün çalışma alanlarını okur; bunun için Power BI yöneticisi olmak gerekir.
    Yöneticisi olmayan alanları işaretler.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER WorkspaceType
    Yalnızca bu türdeki çalışma alanları. Varsayılan: All.

.PARAMETER IncludeDatasets
    Çalışma alanlarındaki veri kümelerini de okur.

.PARAMETER IncludeReports
    Çalışma alanlarındaki raporları da okur.

.PARAMETER OrphanedOnly
    Yalnızca yöneticisi olmayan çalışma alanlarını listeler.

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
    .\31-Get-PowerBIWorkspaceReport.ps1 -OrphanedOnly

    Yöneticisi olmayan çalışma alanlarını listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7
    Modüller: MicrosoftPowerBIMgmt
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("Workspace","Group","PersonalGroup","All")]
    [string]$WorkspaceType = "All",

    [Parameter(Mandatory=$false)]
    [switch]$IncludeDatasets,

    [Parameter(Mandatory=$false)]
    [switch]$IncludeReports,

    [Parameter(Mandatory=$false)]
    [switch]$OrphanedOnly,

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

# Module validation
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Power BI Workspace and Dataset Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

try {
    Assert-M365Modules -Modules @("MicrosoftPowerBIMgmt")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Connect (mevcut oturum varsa yeniden kullanilir)
Write-Host "Connecting to Power BI..." -ForegroundColor Cyan
try {
    Connect-M365PowerBI
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed to connect: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365PowerBIWorkspace -WorkspaceType $WorkspaceType -IncludeDatasets:$IncludeDatasets `
        -IncludeReports:$IncludeReports -OrphanedOnly:$OrphanedOnly
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Close-M365Session -Disconnect:$Disconnect
    Stop-M365Script -Message "Error: $($_.Exception.Message)" -Quiet -ErrorRecord $_
}
$script:Results = $report.Rows
$orphanedCount = $report.Summary.OrphanedCount
$premiumCount = $report.Summary.PremiumCount

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Power BI Workspace Summary:" -ForegroundColor Green
    Write-Host "  Total Workspaces: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Orphaned Workspaces: $orphanedCount" -ForegroundColor Red
    Write-Host "  Premium Workspaces: $premiumCount" -ForegroundColor Cyan

    if ($IncludeDatasets) {
        Write-Host "  Total Datasets: $(($script:Results | Measure-Object -Property DatasetCount -Sum).Sum)" -ForegroundColor White
    }
    if ($IncludeReports) {
        Write-Host "  Total Reports: $(($script:Results | Measure-Object -Property ReportCount -Sum).Sum)" -ForegroundColor White
    }

    if ($orphanedCount -gt 0) {
        Write-Host "WARNING: $orphanedCount orphaned workspace(s) without admins!" -ForegroundColor Red
    }

    $pbiCols = @(
        @{ Name='WorkspaceName'; Label='Çalışma alanı' },
        @{ Name='WorkspaceId'; Label='Kimlik' },
        @{ Name='Type'; Label='Tür' },
        @{ Name='State'; Label='Durum' },
        @{ Name='IsOrphaned'; Label='Yöneticisiz' },
        @{ Name='AdminCount'; Label='Yönetici sayısı' },
        @{ Name='Admins'; Label='Yöneticiler' },
        @{ Name='TotalMembers'; Label='Toplam üye' },
        @{ Name='DatasetCount'; Label='Veri kümesi sayısı' },
        @{ Name='Datasets'; Label='Veri kümeleri' },
        @{ Name='ReportCount'; Label='Rapor sayısı' },
        @{ Name='Reports'; Label='Raporlar' },
        @{ Name='IsPremium'; Label='Premium kapasite' },
        @{ Name='CapacityId'; Label='Kapasite kimliği' },
        @{ Name='Description'; Label='Açıklama' }
    )
    $pbiSummary = @(
        @{ Label='Çalışma alanı'; Value=$script:Results.Count },
        @{ Label='Yöneticisiz'; Value=$orphanedCount; Tone=$(if ($orphanedCount -gt 0) { 'bad' } else { 'ok' }) },
        @{ Label='Premium'; Value=$premiumCount; Tone='info' }
    )
    $pbiNotes = @('Yöneticisi olmayan çalışma alanlarına derhal bir yönetici atayın; sahipsiz içerik güvenlik ve erişim riski taşır.')

    $null = Export-M365Report -Data $script:Results `
        -Title 'Power BI Çalışma Alanı Raporu' `
        -Subtitle 'Çalışma alanları, veri kümeleri ve rapor envanteri' `
        -BaseName 'PowerBI_Calisma_Alanlari' `
        -Columns $pbiCols -Summary $pbiSummary -Notes $pbiNotes `
        -BadgeRules @{ IsOrphaned = @{ 'True' = 'bad'; 'False' = 'ok' }; IsPremium = @{ 'True' = 'info'; 'False' = '' }; Type = @{ 'Workspace' = 'info'; 'Group' = 'info'; 'PersonalGroup' = 'warn' } } `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No workspaces found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread
Write-Host "Completed.`n" -ForegroundColor Green
