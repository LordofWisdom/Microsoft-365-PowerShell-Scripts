<#
.SYNOPSIS
    SharePoint ve OneDrive dosya silme kayıtlarını listeler.

.DESCRIPTION
    Dosya silme ve geri dönüşüm kutusu işlemlerini denetim günlüğünden okur.
    Rapor HTML ve Excel (XLSX) olarak kaydedilir. Script yalnızca okur; kiracıda değişiklik yapmaz.

.PARAMETER StartDate
    Aralığın başlangıcı. Varsayılan: 7 gün önce. Audit (Standard) kayıtları 180 gün saklar; daha
    eski bir başlangıçta konsolda uyarı, raporda not yer alır.

.PARAMETER EndDate
    Aralığın sonu. Varsayılan: şu an.

.PARAMETER UserPrincipalName
    Yalnızca bu kullanıcının sildikleri.

.PARAMETER SiteUrl
    Yalnızca bu sitedeki dosyalar (sitenin tam adresi).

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
    .\24-Audit-M365FileDeletionReport.ps1 -UserPrincipalName ad.soyad@contoso.com

    Bir kullanıcının son 7 günde sildiği dosyaları listeler.

.EXAMPLE
    .\24-Audit-M365FileDeletionReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finans

    Tek sitedeki silme kayıtlarını listeler.

.NOTES
    Durum: Pre-release (v0.x). Gerçek bir kiracıda denenmedi; README "Bilinen Sorunlar" bölümüne bakın.
    PowerShell: Windows PowerShell 5.1 veya PowerShell 7.6+
    Modüller: ExchangeOnlineManagement
    Graph izinleri: kullanılmaz
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory=$false)]
    [datetime]$StartDate = (Get-Date).AddDays(-7),
    
    [Parameter(Mandatory=$false)]
    [datetime]$EndDate = (Get-Date),
    
    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,
    
    [Parameter(Mandatory=$false)]
    [string]$SiteUrl,

    [Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect
)

# Initialize comprehensive error handling
Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$script:StartTime = Get-Date

# Display script information
Write-Host "Script: $($MyInvocation.MyCommand.Name)" -ForegroundColor Cyan
Write-Host "Started: $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")" -ForegroundColor Cyan
Write-Host "" -ForegroundColor Cyan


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
Write-Host "Microsoft 365 File Deletion Audit Report" -ForegroundColor Green
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan

# Module validation (eksikse otomatik kurulur)
try {
    Assert-M365Modules -Modules @("ExchangeOnlineManagement")
}
catch {
    Stop-M365Script -Message "ERROR: $($_.Exception.Message)" -ErrorRecord $_
}

# Validate dates
if ($StartDate -gt $EndDate) {
    Stop-M365Script -Message "ERROR: Start date after end date."
}

$retentionNote = New-M365AuditRetentionNote -StartDate $StartDate

Write-Host "Range: $($StartDate.ToString('yyyy-MM-dd')) to $($EndDate.ToString('yyyy-MM-dd'))`n" -ForegroundColor Cyan

# Connect
Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
try {
    Connect-M365ExchangeOnline
    Write-Host ""
}
catch {
    Stop-M365Script -Message "Failed: $($_.Exception.Message)" -ErrorRecord $_
}


try {
    $report = Get-M365FileDeletion -StartDate $StartDate -EndDate $EndDate -UserPrincipalName $UserPrincipalName `
        -SiteUrl $SiteUrl
}
catch {
    Stop-M365Script -Message "Search error: $_" -ErrorRecord $_
}
$script:Results = $report.Rows

# Export
if ($script:Results.Count -gt 0) {
    Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
    Write-Host "Deletion Audit Summary:" -ForegroundColor Green
    Write-Host "  Total Deletions: $($script:Results.Count)" -ForegroundColor White
    Write-Host "  Unique Users: $(@($script:Results | Select-Object -Unique User).Count)" -ForegroundColor White
    Write-Host "  Unique Sites: $(@($script:Results | Select-Object -Unique SiteUrl).Count)" -ForegroundColor White
    
    Write-Host "`n  Top Deleters:" -ForegroundColor Cyan
    $script:Results | Group-Object User | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        Write-Host "    $($_.Name): $($_.Count) files" -ForegroundColor White
    }
    
    $delCols = @(
        @{ Name='TimeStamp'; Label='Zaman' },
        @{ Name='User'; Label='Kullanıcı' },
        @{ Name='Operation'; Label='İşlem' },
        @{ Name='FileName'; Label='Dosya' },
        @{ Name='FileExtension'; Label='Uzantı' },
        @{ Name='SiteUrl'; Label='Site URL' },
        @{ Name='SourceRelativeUrl'; Label='Göreli yol' },
        @{ Name='ItemType'; Label='Öğe türü' },
        @{ Name='ClientIP'; Label='İstemci IP' },
        @{ Name='UserAgent'; Label='Tarayıcı/istemci' },
        @{ Name='Workload'; Label='İş yükü' }
    )
    $delSummary = @(
        @{ Label='Toplam silme'; Value=$script:Results.Count },
        @{ Label='Farklı kullanıcı'; Value=@($script:Results | Select-Object -Unique User).Count; Tone='info' },
        @{ Label='Farklı site'; Value=@($script:Results | Select-Object -Unique SiteUrl).Count; Tone='info' }
    )

    $null = Export-M365Report -Data $script:Results `
        -Title 'Microsoft 365 Dosya Silme Denetim Raporu' `
        -Subtitle "Dosya silme/geri dönüşüm olayları — $($StartDate.ToString('yyyy-MM-dd')) – $($EndDate.ToString('yyyy-MM-dd'))" `
        -BaseName 'M365_Dosya_Silme_Denetimi' `
        -Columns $delCols -Summary $delSummary -Notes @($retentionNote | Where-Object { $_ }) `
        -ReadErrors $report.ReadErrors `
        -OutputDirectory $OutputDirectory -NoPrompt:$NoPrompt
}
else {
    Write-Host "No file deletions found." -ForegroundColor Yellow
}

Close-M365Session -Disconnect:$Disconnect -FailIfUnread

# Comprehensive cleanup and summary
$script:EndTime = Get-Date
$script:Duration = $script:EndTime - $script:StartTime

Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Execution Summary:" -ForegroundColor Green
Write-Host "  Duration: $($script:Duration.TotalSeconds) seconds" -ForegroundColor White
Write-Host "  Results: $($script:Results.Count) items" -ForegroundColor White
Write-Host "  Errors: $(@(Get-M365ReadError).Count)" -ForegroundColor White
Write-Host "`n====================================================================================`n" -ForegroundColor Cyan
Write-Host "Completed.`n" -ForegroundColor Green
